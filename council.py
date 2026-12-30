#!/usr/bin/env python3
"""Local interactive AI Council orchestrator for Windows/macOS/Linux.

Workflow:
  1. Round 1 (parallel, read-only): Antigravity (agy) & Codex propose independently.
  2. Live visibility: Each side's full response prints as soon as it finishes and is
     saved continuously to `<run_dir>/live_transcript.md`.
  3. Open-ended rounds: After EVERY round, YOU decide:
       [c / Enter] Continue to another peer-critique round
       [i]         Add your own question/steering note, then continue
       [s]         Stop discussing now and hand the transcript to Antigravity Claude Opus
       [q]         Quit without Opus review (all round files remain saved)
  4. Final Review (read-only): Antigravity Claude Opus evaluates consensus, blind spots,
     unresolved disagreements, and objective task-split suggestions.
  5. Human Decision Gate: Stops completely and asks YOU who executes. Never auto-runs
     YOLO/dangerous modes or silently modifies files during discussion.

Zero mandatory third-party dependencies (Python 3.10+ stdlib).
If `pywinpty` is installed on Windows, it is used automatically as a ConPTY fallback
whenever `agy -p` exits 0 with empty stdout under a normal pipe.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
import glob
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import threading
import time
from typing import Optional

ANSI_ESCAPE_RE = re.compile(r"\x1b\[[0-?]*[ -/]*[@-~]|\x1b\][^\x07]*\x07|\r")
OPUS_MODEL_RE = re.compile(r"\b(claude-opus[-a-z0-9._]*)\b", re.IGNORECASE)

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import doc_extract  # noqa: E402


class CouncilError(RuntimeError):
    """Raised when a CLI dependency or model invocation fails."""


class CouncilCancelled(CouncilError):
    """Raised when a running agent invocation is cancelled by the user."""


_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0


def _terminate_proc(proc: subprocess.Popen) -> None:
    if proc.poll() is not None:
        return
    try:
        if os.name == "nt":
            try:
                subprocess.run(
                    ["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                    capture_output=True,
                    timeout=1.5,
                    creationflags=_NO_WINDOW,
                )
            except Exception:
                pass
            if proc.poll() is None:
                proc.kill()
        else:
            proc.terminate()
            try:
                proc.wait(timeout=1.5)
            except subprocess.TimeoutExpired:
                proc.kill()
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


class CancelToken:
    """Thread-safe cancellation token managing active subprocess handles."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._cancelled = False
        self._procs: list[subprocess.Popen] = []

    def is_cancelled(self) -> bool:
        with self._lock:
            return self._cancelled

    def register(self, proc: subprocess.Popen) -> None:
        with self._lock:
            self._procs.append(proc)
            should_kill = self._cancelled
        if should_kill:
            _terminate_proc(proc)

    def unregister(self, proc: subprocess.Popen) -> None:
        with self._lock:
            if proc in self._procs:
                self._procs.remove(proc)

    def cancel(self) -> None:
        with self._lock:
            self._cancelled = True
            procs = list(self._procs)
        for p in procs:
            _terminate_proc(p)


def _run_cancellable_popen(
    argv: list[str],
    cwd: Path,
    timeout: int,
    stdin_text: Optional[str] = None,
    shell: bool = False,
    cancel_token: Optional[CancelToken] = None,
) -> tuple[int, str, str]:
    if cancel_token and cancel_token.is_cancelled():
        raise CouncilCancelled("已由用户手动停止。")

    proc = subprocess.Popen(
        argv,
        cwd=str(cwd),
        stdin=subprocess.PIPE if stdin_text is not None else subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        shell=shell,
        creationflags=_NO_WINDOW,
    )
    if cancel_token:
        cancel_token.register(proc)

    out_chunks: list[str] = []
    err_chunks: list[str] = []

    def _drain(stream, bucket: list[str]) -> None:
        try:
            if stream is not None:
                data = stream.read()
                if data:
                    bucket.append(data)
        except Exception:
            pass

    def _feed_stdin() -> None:
        try:
            if proc.stdin is not None and stdin_text is not None:
                proc.stdin.write(stdin_text)
                proc.stdin.flush()
        except Exception:
            pass
        finally:
            try:
                if proc.stdin is not None:
                    proc.stdin.close()
            except Exception:
                pass

    t_out = threading.Thread(target=_drain, args=(proc.stdout, out_chunks), daemon=True)
    t_err = threading.Thread(target=_drain, args=(proc.stderr, err_chunks), daemon=True)
    t_out.start()
    t_err.start()
    t_in: Optional[threading.Thread] = None
    if stdin_text is not None:
        t_in = threading.Thread(target=_feed_stdin, daemon=True)
        t_in.start()

    deadline = time.monotonic() + timeout
    try:
        while proc.poll() is None:
            if cancel_token and cancel_token.is_cancelled():
                _terminate_proc(proc)
                raise CouncilCancelled("已由用户手动停止。")
            if time.monotonic() > deadline:
                _terminate_proc(proc)
                raise CouncilError(f"调用超时（超过 {timeout} 秒）")
            time.sleep(0.15)
        if cancel_token and cancel_token.is_cancelled():
            raise CouncilCancelled("已由用户手动停止。")
    finally:
        if cancel_token:
            cancel_token.unregister(proc)
        join_wait = 0.5 if (cancel_token and cancel_token.is_cancelled()) else 3.0
        t_out.join(timeout=join_wait)
        t_err.join(timeout=join_wait)
        if t_in:
            t_in.join(timeout=0.5)

    return proc.returncode or 0, "".join(out_chunks), "".join(err_chunks)


@dataclass
class AgentResult:
    agent: str
    output: str
    stderr: str
    returncode: int
    used_conpty: bool = False


@dataclass
class RoundRecord:
    round_num: int
    agy_text: str
    codex_text: str
    user_note_before: Optional[str] = None


def strip_ansi(text: str) -> str:
    return ANSI_ESCAPE_RE.sub("", text).strip()


def probe_binary(path: str, version_args: tuple[str, ...] = ("--version",)) -> Optional[str]:
    """Return version string if executable runs cleanly, else None."""
    try:
        proc = subprocess.run(
            [path, *version_args],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
            shell=path.lower().endswith((".cmd", ".bat")),
            creationflags=_NO_WINDOW,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    if proc.returncode != 0:
        return None
    out = (proc.stdout or proc.stderr or "").strip()
    return out.splitlines()[0] if out else "ok"


def find_agy(explicit: Optional[str] = None) -> Optional[str]:
    candidates: list[str] = []
    if explicit:
        candidates.append(explicit)
    if os.environ.get("AGY_BIN"):
        candidates.append(os.environ["AGY_BIN"])

    on_path = shutil.which("agy")
    if on_path:
        candidates.append(on_path)

    home = Path.home()
    local_app_data = Path(os.environ.get("LOCALAPPDATA", home / "AppData" / "Local"))
    candidates.extend(
        [
            str(local_app_data / "agy" / "bin" / "agy.exe"),
            str(local_app_data / "agy" / "bin" / "agy.cmd"),
            str(home / ".local" / "bin" / "agy.exe"),
            str(home / ".local" / "bin" / "agy"),
        ]
    )

    seen: set[str] = set()
    for cand in candidates:
        if not cand or cand in seen:
            continue
        seen.add(cand)
        if Path(cand).is_file() and probe_binary(cand) is not None:
            return cand
    return None


def find_codex(explicit: Optional[str] = None) -> Optional[str]:
    candidates: list[str] = []
    if explicit:
        candidates.append(explicit)
    if os.environ.get("CODEX_BIN"):
        candidates.append(os.environ["CODEX_BIN"])

    on_path = shutil.which("codex")
    if on_path:
        candidates.append(on_path)

    # Official Codex Desktop MSIX bundle (prefer newest version folder).
    if os.name == "nt":
        pattern = r"C:\Program Files\WindowsApps\OpenAI.Codex_*\app\resources\codex.exe"
        candidates.extend(sorted(glob.glob(pattern), reverse=True))

    # Fallback: Codex Desktop sandbox runtime copy (usually readable & executable).
    home = Path.home()
    candidates.append(str(home / ".codex" / ".sandbox-bin" / "codex.exe"))

    seen: set[str] = set()
    for cand in candidates:
        if not cand or cand in seen:
            continue
        seen.add(cand)
        if Path(cand).is_file() and probe_binary(cand) is not None:
            return cand
    return None


def has_pywinpty() -> bool:
    try:
        import winpty  # noqa: F401

        return True
    except ImportError:
        return False


def run_with_conpty(
    argv: list[str],
    cwd: Path,
    timeout: int,
    cancel_token: Optional[CancelToken] = None,
) -> tuple[str, int]:
    """Run a CLI command inside a Windows ConPTY via pywinpty to avoid empty stdout."""
    from winpty import PtyProcess

    cmd = subprocess.list2cmdline(argv)
    proc = PtyProcess.spawn(cmd, cwd=str(cwd), dimensions=(40, 160))
    chunks: list[str] = []
    deadline = time.monotonic() + timeout
    while True:
        if cancel_token and cancel_token.is_cancelled():
            try:
                proc.terminate(force=True)
            except Exception:
                pass
            raise CouncilCancelled("已由用户手动停止。")
        if time.monotonic() > deadline:
            try:
                proc.terminate(force=True)
            except Exception:
                pass
            raise TimeoutError(f"ConPTY command timed out after {timeout}s")
        try:
            data = proc.read(4096)
            if data:
                chunks.append(data)
        except EOFError:
            break
        except Exception:
            if not proc.isalive():
                break
            time.sleep(0.1)
    exit_code = proc.exitstatus if proc.exitstatus is not None else 0
    return strip_ansi("".join(chunks)), int(exit_code)


def list_agy_models(agy_bin: str, cwd: Path, timeout: int = 30) -> list[str]:
    argv = [agy_bin, "models"]
    use_shell = agy_bin.lower().endswith((".cmd", ".bat"))
    proc = subprocess.run(
        argv,
        cwd=str(cwd),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        shell=use_shell,
        creationflags=_NO_WINDOW,
    )
    raw = (proc.stdout or "") + "\n" + (proc.stderr or "")
    if not raw.strip() and proc.returncode == 0 and os.name == "nt" and has_pywinpty():
        raw, _ = run_with_conpty(argv, cwd, timeout)
    return [line.strip() for line in strip_ansi(raw).splitlines() if line.strip()]


def pick_opus_model(models_output: list[str]) -> Optional[str]:
    """Pick the default Claude final-review model (prefers Sonnet high > medium > low)."""
    sonnet_re = re.compile(r"\b(claude-sonnet[-a-z0-9._]*)\b", re.IGNORECASE)
    found: list[str] = []
    for regex in (sonnet_re, OPUS_MODEL_RE):
        for line in models_output:
            for match in regex.findall(line):
                model_id = match.lower()
                if model_id not in found:
                    found.append(model_id)
        if found:
            break
    if not found:
        return None

    def score(name: str) -> tuple:
        nums = tuple(int(x) for x in re.findall(r"\d+", name))
        tier = 0
        if "high" in name:
            tier = 3
        elif "medium" in name:
            tier = 2
        elif "low" in name:
            tier = 1
        return (nums, tier, name)

    found.sort(key=score, reverse=True)
    return found[0]


def invoke_codex(
    codex_bin: str,
    prompt: str,
    workspace: Path,
    out_file: Path,
    timeout: int,
    model: Optional[str] = None,
    keep_session: bool = False,
    cancel_token: Optional[CancelToken] = None,
    effort: Optional[str] = None,
) -> AgentResult:
    out_file.parent.mkdir(parents=True, exist_ok=True)
    if out_file.exists():
        out_file.unlink()

    argv = [
        codex_bin,
        "exec",
        "--sandbox",
        "read-only",
        "--skip-git-repo-check",
        "-C",
        str(workspace),
        "-o",
        str(out_file),
    ]
    if os.name == "nt":
        # Avoid elevated Windows sandbox setup failure when running from .sandbox-bin / non-admin shells.
        argv.extend(["-c", 'windows.sandbox="unelevated"'])
    if effort and effort.lower() not in ("default", "none"):
        argv.extend(["-c", f'model_reasoning_effort="{effort}"'])
    if not keep_session:
        argv.append("--ephemeral")
    if model:
        argv.extend(["-m", model])
    argv.append("-")

    rc, stdout_raw, stderr_raw = _run_cancellable_popen(
        argv,
        cwd=workspace,
        timeout=timeout,
        stdin_text=prompt,
        shell=False,
        cancel_token=cancel_token,
    )

    output = ""
    if out_file.is_file():
        output = out_file.read_text(encoding="utf-8", errors="replace").strip()
    if not output:
        output = strip_ansi(stdout_raw)

    if rc != 0 and not output:
        raise CouncilError(f"Codex failed (exit {rc}): {stderr_raw.strip()[:800]}")
    if not output:
        raise CouncilError(f"Codex returned empty output (exit {rc}). stderr: {stderr_raw[:500]}")
    return AgentResult(
        agent="codex",
        output=output,
        stderr=stderr_raw.strip(),
        returncode=rc,
    )


def invoke_agy(
    agy_bin: str,
    prompt_file: Path,
    workspace: Path,
    out_file: Path,
    timeout: int,
    model: Optional[str] = None,
    effort: Optional[str] = None,
    cancel_token: Optional[CancelToken] = None,
) -> AgentResult:
    """Invoke `agy -p` pointing at prompt_file to avoid Windows cmd-line length limits."""
    out_file.parent.mkdir(parents=True, exist_ok=True)
    short_prompt = (
        f"请仅读取文件 `{prompt_file}` 并严格遵循其中的全部要求。"
        "本阶段为只读讨论/评审：禁止创建、修改或删除任何文件，禁止执行有副作用的命令。"
        "除非该文件内明确标注某份纯文本摘要被截断（且仅限读取对应的提取 `.txt` 文件），"
        "否则不要再读取其它任何工作区文件，尤其严禁直接用 `read_file` 读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始文件。"
        "请直接输出完整的 Markdown 回答。"
    )

    argv = [agy_bin]
    if model:
        argv.extend(["--model", model])
    model_has_tier = bool(model and re.search(r"-(low|medium|high|xhigh|max)$", model, re.IGNORECASE))
    if effort and effort.lower() != "none" and not model_has_tier:
        argv.extend(["--effort", effort])
    argv.extend(["--disable-slash-commands", "-p", short_prompt])

    use_shell = agy_bin.lower().endswith((".cmd", ".bat"))
    proc_rc, stdout_raw, stderr_raw = _run_cancellable_popen(
        argv,
        cwd=workspace,
        timeout=timeout,
        stdin_text=None,
        shell=use_shell,
        cancel_token=cancel_token,
    )
    output = strip_ansi(stdout_raw)
    used_conpty = False

    if not output and proc_rc == 0 and os.name == "nt" and has_pywinpty():
        # Known Windows issue: `agy -p` under non-interactive pipes may exit 0 with empty stdout.
        output, rc = run_with_conpty(argv, workspace, timeout, cancel_token=cancel_token)
        proc_rc = rc
        used_conpty = True

    if not output:
        err_text = stderr_raw.strip()
        if "content safety filters" in err_text.lower():
            raise CouncilError(
                "本轮输出被模型的内容安全过滤误拦（常见于超长文本，或肿瘤/药物/杀伤等医学词汇密集重复）。"
                "建议在底部切换另一档模型（如 Sonnet 5.5 高 / 中）后重试终审。"
            )
        hint = ""
        if proc_rc == 0 and os.name == "nt" and not has_pywinpty():
            hint = (
                "\n提示：Windows 下 `agy -p` 在普通管道中可能出现退出正常但 stdout 为空的问题。"
                "可安装 `pip install pywinpty` 启用脚本内置的 ConPTY 自动回退。"
            )
        raise CouncilError(
            f"Antigravity (`agy`) returned empty output (exit {proc_rc}). "
            f"stderr: {err_text[:600]}{hint}"
        )

    out_file.write_text(output + "\n", encoding="utf-8")
    return AgentResult(
        agent="agy",
        output=output,
        stderr=stderr_raw.strip(),
        returncode=proc_rc,
        used_conpty=used_conpty,
    )


def build_round1_prompt(
    task: str,
    role_label: str,
    workspace: Path,
    context_section: str = "",
) -> str:
    extra = f"\n{context_section.strip()}\n" if context_section.strip() else ""
    return f"""# 第 1 轮：独立提案（只读讨论）

你的身份：{role_label}
当前工作目录：`{workspace}`

## 硬性约束
- **只读模式**：禁止创建、修改、删除任何文件，也不要运行会改变本地状态的命令。
- 本轮是**独立提案**，你看不到另一位 AI 的方案，请给出你最真实、最有判断力的方案，不要写面面俱到的套话。
- 引用文档或数据时写清文件名；下方若附了自动提取文本，可直接据此分析；仅当文内明确标注被截断时，才只读查看对应的提取 `.txt` 文件。**严禁**直接读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始二进制文件，也不要自行读取未被列在文件清单里的其它工作区文件。没有看到的事实不要编造。

## 任务
{task.strip()}
{extra}
## 请按以下结构输出（Markdown）
1. **核心判断**（一句话说清你的主张）
2. **推荐方案**（按步骤写具体做法，避免空话）
3. **关键假设与缺失信息**（哪些前提还没验证）
4. **主要风险与反例**（这套方案最容易翻车在哪）
5. **需要用户拍板的问题**（如果有）
"""


def _excerpt_text(text: str, max_chars: int) -> str:
    clean = (text or "").strip()
    if len(clean) <= max_chars:
        return clean
    return clean[:max_chars].rstrip() + "……（已节选）"


def _format_earlier_history(
    history: Optional[list[RoundRecord]],
    run_dir: Optional[Path] = None,
    per_side_chars: int = 900,
    max_total_chars: int = 9000,
) -> str:
    """Summarize earlier rounds (before round N-1) and preserve EVERY user interjection."""
    if not history:
        return ""

    note_lines: list[str] = []
    recap_blocks: list[str] = []
    used = 0

    for rec in history:
        if rec.user_note_before:
            note_lines.append(f"- **第 {rec.round_num} 轮前**：{rec.user_note_before.strip()}")

        if used >= max_total_chars:
            recap_blocks.append(f"- 第 {rec.round_num} 轮内容已省略（原文见记录目录）。")
            continue

        agy_clip = rec.agy_text.strip()
        codex_clip = rec.codex_text.strip()
        if len(agy_clip) > per_side_chars:
            agy_clip = agy_clip[:per_side_chars].rstrip() + "……（已截断）"
        if len(codex_clip) > per_side_chars:
            codex_clip = codex_clip[:per_side_chars].rstrip() + "……（已截断）"

        block = (
            f"### 第 {rec.round_num} 轮要点回顾\n"
            f"- **Antigravity**：{agy_clip}\n"
            f"- **Codex**：{codex_clip}"
        )
        recap_blocks.append(block)
        used += len(block)

    parts: list[str] = []
    if note_lines:
        parts.append("## 此前主持人（用户）已提出的历史追问与边界（请持续遵守）\n" + "\n".join(note_lines))
    if recap_blocks:
        dir_hint = f"\n（如需核查完整原文，可只读查看 `{run_dir}` 下的 `round*_*.md`。）" if run_dir else ""
        parts.append("## 更早轮次脉络回顾（防跨轮失忆）\n" + "\n\n".join(recap_blocks) + dir_hint)
    return ("\n\n" + "\n\n".join(parts) + "\n") if parts else ""


def build_critique_prompt(
    task: str,
    round_num: int,
    role_label: str,
    peer_label: str,
    own_prev: str,
    peer_prev: str,
    workspace: Path,
    user_note: Optional[str] = None,
    context_dir: Optional[Path] = None,
    history: Optional[list[RoundRecord]] = None,
    run_dir: Optional[Path] = None,
) -> str:
    moderator_section = ""
    if user_note:
        moderator_section = (
            f"\n## 主持人（用户）本轮补充意见 / 追问\n"
            f"{user_note.strip()}\n"
            "请务必直接回应上面的补充意见或追问。\n"
        )
    ctx_hint = (
        f"\n## 可只读查阅的文档纯文本目录\n"
        f"`{context_dir}`（已把工作区 `.docx`/`.pptx`/`.xlsx`/`.pdf`/`.md` 提取为 UTF-8 `.txt`，需要核对细节时直接只读查看）\n"
        if context_dir
        else ""
    )
    earlier_section = _format_earlier_history(history, run_dir=run_dir)
    return f"""# 第 {round_num} 轮：平等互评与修正（只读讨论）

你的身份：{role_label}
对方身份：{peer_label}
当前工作目录：`{workspace}`

## 硬性约束
- **只读模式**：禁止创建、修改、删除任何文件，禁止运行会改变本地状态的命令。
- 如需核对材料细节，仅限只读查看上方给出的纯文本 `.txt` 提取目录；**严禁**直接读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始二进制文件或未勾选的其它工作区文件。
- 你和对方是**平等的评审伙伴**：既不要为了礼貌全盘附和，也不要为了反对而反对。只看事实、可行性和风险。
- **防无限套娃收敛准则**：只质疑会导致逻辑错误、数据泄漏或方案根本跑不通的**硬伤**；禁止靠微调阈值、命名或假设性边角情况凑新问题。若剩余分歧只能靠跑代码、查真实数据、做预实验或由人拍板才能回答，直接明确标出**「建议收敛停止，转入实测 / 拍板」**并列出待验清单，不再新抛纸面问题。

## 原始任务
{task.strip()}
{moderator_section}{ctx_hint}{earlier_section}
## 你上一轮（第 {round_num - 1} 轮）的观点
{own_prev.strip()}

## {peer_label} 上一轮（第 {round_num - 1} 轮）的观点
{peer_prev.strip()}

## 请按以下结构输出（Markdown）
1. **接受对方的点**（具体说明为什么对方是对的）
2. **质疑或反驳对方的点**（指出逻辑漏洞、过度设计、遗漏风险或未验证假设）
3. **坚持己见的点与理由**（如果双方冲突，说清成立条件）
4. **修正后的精简方案**（合并有用意见后的最新版本，控制在可执行的粒度）
"""


def build_dialog_opening_prompt(
    task: str,
    role_label: str,
    peer_label: str,
    workspace: Path,
    context_section: str = "",
) -> str:
    extra = f"\n{context_section.strip()}\n" if context_section.strip() else ""
    return f"""# 沟通模式：开场发言（只读讨论）

你的身份：{role_label}
对话对象：{peer_label}（你发言完后，对方会立刻读到你的全部内容并直接回应你）
当前工作目录：`{workspace}`

## 硬性约束
- **只读模式**：禁止创建、修改、删除任何文件，禁止运行会改变本地状态的命令。
- 引用文档或数据时写清文件名；下方若附了自动提取文本，直接据此分析；仅当文内明确标注被截断时，才只读查看对应的提取 `.txt` 文件。**严禁**直接读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始二进制文件或未勾选的其它工作区文件。没有看到的事实不要编造。

## 原始任务
{task.strip()}
{extra}
## 发言要求（像真人专家面对面沟通）
- 直接讲你的核心判断和具体方案，控制精炼（约 600–1200 字），不要写成冗长的大报告或套话堆砌。
- 结尾明确抛出 **1–2 个你最想让 {peer_label} 挑战或敲定的具体问题**，方便对方直接接话。
"""


def build_dialog_reply_prompt(
    task: str,
    role_label: str,
    peer_label: str,
    workspace: Path,
    transcript_messages: list[tuple[str, str]],
    user_note: Optional[str] = None,
    context_dir: Optional[Path] = None,
    context_section: str = "",
) -> str:
    blocks = []
    for idx, (speaker, content) in enumerate(transcript_messages, start=1):
        blocks.append(f"### [{idx}] {speaker}\n{content.strip()}")
    convo = "\n\n---\n\n".join(blocks) if blocks else "（暂无历史发言）"
    ctx_hint = ""
    if context_section.strip():
        ctx_hint = f"\n{context_section.strip()}\n"
    elif context_dir:
        ctx_hint = (
            f"\n## 可只读查阅的文档纯文本目录\n"
            f"`{context_dir}`（已提取为 UTF-8 `.txt`；**严禁**直接读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始二进制文件或未勾选的其它工作区文件）\n"
        )
    user_hint = ""
    if user_note:
        user_hint = (
            f"\n## 主持人（用户）最新插话\n{user_note.strip()}\n"
            "请务必直接回应主持人上面这一点。\n"
        )
    return f"""# 沟通模式：轮流回应（只读讨论）

你的身份：{role_label}
对话对象：{peer_label}
当前工作目录：`{workspace}`

## 硬性约束
- **只读模式**：禁止创建、修改、删除任何文件，禁止运行会改变本地状态的命令。
- 严禁直接读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始二进制文件或未勾选的其它工作区文件；没有看到的事实不要编造。
- **像真实技术同行面对面辩论**：直接接 {peer_label} 刚才说的话，不要复读背景，不要为了礼貌全盘附和。

## 原始任务
{task.strip()}
{ctx_hint}{user_hint}
## 截至目前的完整对话记录（按发言顺序）
{convo}

## 本轮发言要求
- 篇幅精炼自然（约 400–900 字），直接用对话体分段即可，不必硬套固定大报告模板。
- 先点明：**你认同对方哪一点、具体反对/担心对方哪一点**（只盯逻辑漏洞、数据泄漏或跑不通的硬伤）。
- **防无限套娃收敛准则（重要）**：禁止为了继续接话而新造阈值微调、术语润色或假想的边缘兜底条件。凡是**必须靠跑代码、看真实数据、做预实验或由人拍板才能回答的问题**，直接归入“待实测/拍板清单”，不要继续在纸面上争辩。
- 若已无纸面硬伤，结尾**必须直接写出 `【建议收敛停止】`**，列出 1–3 项立刻该去做的验证或拍板动作，**不要再向 {peer_label} 抛出新的边缘追问**；只有确实还存在纸面逻辑硬伤时，才把 **1 个最关键的问题** 抛回给 {peer_label}。
"""


def build_opus_review_prompt(
    task: str,
    transcripts: list[RoundRecord],
    workspace: Path,
    max_total_chars: int = 60000,
    full_tail_budget_chars: int = 38000,
    keep_full_tail: int = 2,
) -> str:
    parts = [
        "# 终审收尾（Claude 独立裁判）",
        "",
        f"当前工作目录：`{workspace}`",
        "",
        "## 你的角色与硬性约束",
        "- 你是独立终审裁判，**不代表任何一方立场**（即使前几轮有一方同样运行在 Antigravity 里，也要一视同仁挑毛病）。",
        "- **严格只读**：禁止创建、修改、删除任何文件，禁止执行会改变状态的命令，也不要替用户启动执行；严禁直接读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始二进制文件。",
        "",
        "## 原始任务",
        task.strip(),
        "",
        "## 讨论记录",
    ]
    raw_total = sum(len(r.agy_text or "") + len(r.codex_text or "") + len(r.user_note_before or "") for r in transcripts)
    compress_earlier = raw_total > max_total_chars and len(transcripts) > keep_full_tail
    cutoff = 0
    if compress_earlier:
        # Walk backwards from the final round so the latest complete plan AND
        # all trailing sign-off/amendment rounds stay 100% verbatim.
        tail_used = 0
        kept = 0
        cutoff = len(transcripts)
        for idx in range(len(transcripts) - 1, -1, -1):
            r = transcripts[idx]
            r_len = len(r.agy_text or "") + len(r.codex_text or "") + len(r.user_note_before or "")
            if kept < keep_full_tail or (tail_used + r_len <= full_tail_budget_chars):
                tail_used += r_len
                kept += 1
                cutoff = idx
            else:
                break
        if cutoff > 0:
            parts.extend(
                [
                    f"> 说明：讨论总长约 {raw_total:,} 字。为避免超长触发过滤或截断核心内容，**全部用户插话**及**最后 {len(transcripts) - cutoff} 轮（第 {transcripts[cutoff].round_num}–{transcripts[-1].round_num} 轮，含最终完整方案与所有定稿修正）均已 100% 原文完整保留**；仅更早的过渡草稿（第 1–{transcripts[cutoff - 1].round_num} 轮）做了要点节选。",
                    "",
                ]
            )
    for idx, rec in enumerate(transcripts):
        if rec.user_note_before:
            parts.extend(
                [
                    f"### 主持人（用户）在第 {rec.round_num} 轮前的插话 / 追问",
                    rec.user_note_before.strip(),
                    "",
                ]
            )
        if compress_earlier and idx < cutoff:
            a_txt = _excerpt_text(rec.agy_text.strip(), 850)
            c_txt = _excerpt_text(rec.codex_text.strip(), 850)
            parts.extend(
                [
                    f"### 第 {rec.round_num} 轮（早轮节选）— Antigravity",
                    a_txt,
                    "",
                    f"### 第 {rec.round_num} 轮（早轮节选）— Codex",
                    c_txt,
                    "",
                ]
            )
        else:
            parts.extend(
                [
                    f"### 第 {rec.round_num} 轮 — Antigravity",
                    rec.agy_text.strip(),
                    "",
                    f"### 第 {rec.round_num} 轮 — Codex",
                    rec.codex_text.strip(),
                    "",
                ]
            )

    round_cnt = len(transcripts)
    fatigue_note = (
        f"\n> **收敛提醒**：本讨论已进行 {round_cnt} 轮。请严格区分“纸面真硬伤”与“只有跑数据/做实验/人拍板才能定下的问题”。"
        "严禁为了显得全面而继续捏造新的边缘细节或微调建议。\n"
        if round_cnt >= 5
        else ""
    )
    parts.extend(
        [
            "## 请按以下结构给出终审报告（Markdown，直白克制，少说空话）",
            fatigue_note.rstrip(),
            "1. **总体结论（先回答：停不停？）**：开头明确三选一——**`建议立刻停止讨论，进入执行 / 预验证`** | **`仅修补下列阻断硬伤后再开工`** | **`架构存在根本缺陷，需重议`**。",
            "2. **阻断性硬伤（最多 3 条；没有就直接写「无阻断性硬伤」）**：只允许写“不改就会逻辑算错、数据泄漏或结论造假”的**纸面真硬伤**。严禁拿阈值微调、命名、或“万一将来数据不够”充数。",
            "3. **只能靠实测 / 查数据 / 人工拍板解决的事项（禁止继续纯讨论）**：把需要跑脚本、查库、做预实验或问业务方/临床才能确认的问题单独放进这一栏，直接写成可勾销的下一步待办清单。",
            "4. **已达成共识**（可以直接照做的部分）。",
            "5. **未解决但非阻断的分歧**（标明各自适用条件；允许直接写「无」）。",
        ]
    )
    return "\n".join(parts) + "\n"


def init_live_transcript(live_path: Path, task: str, workspace: Path) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    content = (
        "# Roundtable 实时讨论记录\n\n"
        f"- **开始时间**：{now}\n"
        f"- **工作目录**：`{workspace}`\n"
        "- **状态**：讨论进行中（只读，未修改任何业务文件）\n\n"
        "## 原始任务\n\n"
        f"{task.strip()}\n"
    )
    live_path.write_text(content, encoding="utf-8")


def append_live_transcript(live_path: Path, heading: str, body: str) -> None:
    with live_path.open("a", encoding="utf-8") as fh:
        fh.write(f"\n---\n\n## {heading}\n\n{body.strip()}\n")


def print_agent_block(header: str, text: str) -> None:
    bar = "=" * 68
    print(f"\n{bar}")
    print(header)
    print(bar)
    print(text.strip())
    print(bar, flush=True)


def build_merged_plan_prompt(
    task: str,
    transcripts: list[RoundRecord],
    opus_review: str,
    workspace: Path,
    full_tail_budget_chars: int = 12000,
) -> str:
    """Ask the judge model to synthesize one clean, standalone, contradiction-free final plan."""
    # Keep all user notes + latest final rounds + most recent substantial plan section verbatim.
    base_idx: Optional[int] = None
    if len(transcripts) > 1:
        last_len = len((transcripts[-1].agy_text or "").strip()) + len((transcripts[-1].codex_text or "").strip())
        if last_len < 6000:
            for idx in range(len(transcripts) - 2, -1, -1):
                plen = len((transcripts[idx].agy_text or "").strip()) + len((transcripts[idx].codex_text or "").strip())
                if plen >= 6000:
                    base_idx = idx
                    break

    selected_indices: set[int] = set()
    tail_used = 0
    for idx in range(len(transcripts) - 1, -1, -1):
        r = transcripts[idx]
        r_len = len(r.agy_text or "") + len(r.codex_text or "")
        if len(selected_indices) < 2 or (tail_used + r_len <= full_tail_budget_chars):
            selected_indices.add(idx)
            tail_used += r_len
        else:
            break
    if base_idx is not None:
        selected_indices.add(base_idx)

    parts = [
        "# 整合生成最终统一研究/执行方案（只读整合）",
        "",
        f"当前工作目录：`{workspace}`",
        "",
        "## 硬性要求",
        "- **只读模式**：禁止创建、修改、删除任何文件，禁止执行命令，严禁读取 `.docx`/`.pptx`/`.xlsx`/`.pdf` 原始文件。",
        "- **说人话、面向真人读者（最重要）**：这份文档是拿给课题组负责人、合作医生/业务方和工程师直接阅读的执行方案，不是给参与辩论的 AI 看的密码电报。"
        "每一节、每一个步骤都必须**先用直白通顺的中文讲清楚“这一步在做什么、为什么要这么做、防什么坑”**，再给必要的技术指标或公式。",
        "- **严禁未解释就甩内部代号**：禁止在未定义前直接抛讨论中临时发明的缩写（如 `B1/B2`、`M0b/M1b/M3`、`TE/T0`、`LOPO`、`MDES`、`K_act` 等）。"
        "正文优先使用一目了然的中文名称（例如写“治疗后 7–14 天早期采血”而非单写 `TE`，写“加入药物扰动预测的主模型”而非单写 `M3`）；"
        "代号仅在对照明细表或首次定义后的括号内辅助使用。凡保留的核心数学公式，紧跟一句大白话讲清各符号的实际含义；辩论时用于证伪某方法的玩具数字反例不必塞进正式方案，只写清结论和选择理由。",
        "- **去对话化、去重复**：严禁出现“我认同对方”“Codex 说”“Antigravity 第 4 轮”“本轮补充”等聊天记录语气；"
        "前后轮次有更新或推翻的一律只保留**最新共识与终审裁定版本**，删除淘汰的旧方案，确保全文零矛盾。",
        "- **严格区分“已核查事实”与“待实测/待拍板”**：没有独立验证过的数字和结论如实标明“待脚本复核/待实测”，不伪装成既成事实；"
        "存在非阻断分歧时，用清晰表格列出分支选项与决定条件。",
        "- **Word 高可读排版规范（严禁违反）**："
        "① **严禁画字符画流程图**（禁止使用 `┌─│└` 等 ASCII 框线，在 Word 中必错位）；需要展示总流程时，用 ` ```flowchart ` 代码块按每行 `阶段标题 | 一句话说明`（并行分支用 `左标题 | 说明 || 右标题 | 说明`）书写，导出器会自动渲染成矢量流程卡片；"
        "② **严禁把长段落、多条子列表或复杂公式塞进窄表格单元格**，也不要在表格里堆 `<br>` 标签；表格只做简短对比（每格尽量控制在 35 字以内），详细步骤、排除名单和公式推导一律放在正文小节和列表里；"
        "③ 普通英文缩写、基因名、数据集编号直接正常书写，**不要**到处套反引号 `` `...` ``（仅在真正的代码文件名、参数名或命令行上用反引号）；不要放 `file:///` 链接，不用 `\\boxed`。",
        "",
        "## 原始任务",
        task.strip(),
        "",
        "## Claude 终审意见（必须全面吸收）",
        opus_review.strip(),
        "",
        "## 讨论关键依据（供核对技术细节与最新修正）",
    ]
    for idx, rec in enumerate(transcripts):
        if rec.user_note_before:
            parts.extend([f"### 用户在第 {rec.round_num} 轮前的指示", rec.user_note_before.strip(), ""])
        if idx not in selected_indices:
            continue
        if idx == base_idx and idx < len(transcripts) - 2:
            a_body = _extract_final_plan_section(rec.agy_text)
            c_body = _extract_final_plan_section(rec.codex_text)
            tag = "（完整方案底稿节选）"
        else:
            a_body = (rec.agy_text or "").strip()
            c_body = (rec.codex_text or "").strip()
            tag = ""
        parts.extend(
            [
                f"### 第 {rec.round_num} 轮{tag} — Antigravity",
                a_body,
                "",
                f"### 第 {rec.round_num} 轮{tag} — Codex",
                c_body,
                "",
            ]
        )

    parts.extend(
        [
            "## 输出结构（直接输出正文，不要寒暄；小节内先写直白结论与原理解释，再列简表或公式）",
            "1. **核心结论与当前行动状态**（一句话目标、终审裁定是否停止纯讨论、当前处于放行/降级/暂缓哪个阶段、已核查事实与待验证边界）",
            "2. **目标定位与明确不做的事**（要回答的核心问题、首期研究/工程定位、硬性边界与排除项）",
            "3. **数据/样本与流程方案**（对象范围、时间节点或阶段安排、采集/质控与缺失处理规则、预验证安排）",
            "4. **技术路线总览与分步做法**（先给一个 ` ```flowchart ` 阶段总览卡片，再按“第 0 步、第 1 步……”分小节用人话讲清每步输入、做法、产出与降级开关，不要把长步骤塞进大表格）",
            "5. **核心模型、对照设计与验证标准**（主公式及大白话解释、对照阶梯简表、评价指标、防泄漏与统计校准规则）",
            "6. **正式启动前的预验证清单**（`- [ ]` 可勾销任务清单，标明已知硬障碍与独立复核要求）",
            "7. **放行 / 降级 / 暂缓（Go / Modify / Hold）决策标准**（分档列出触发条件与对应动作，表格保持简短清晰）",
            "8. **待人工拍板事项与保留分支**（需要负责人定夺的取舍清单 + 非阻断分歧对照简表）",
        ]
    )
    return "\n".join(parts) + "\n"


def render_merged_summary(
    task: str,
    workspace: Path,
    run_dir: Path,
    agy_model: Optional[str],
    codex_model: Optional[str],
    opus_model: str,
    total_rounds: int,
    merged_plan: str,
) -> str:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    body = re.sub(r"^\s*#\s+[^\n]+\n+", "", (merged_plan or "").strip(), count=1).strip()
    lines = [
        "# Roundtable 最终统一方案",
        "",
        f"- **生成时间**：{now}",
        f"- **工作目录**：`{workspace}`",
        f"- **整合轮次**：共 {total_rounds} 轮讨论 + 终审整合",
        f"- **参与模型**：Antigravity（`{agy_model or '默认'}`） · Codex（`{codex_model or '默认'}`） · 终审/整合（`{opus_model}`）",
        "- **文档说明**：已融合终审意见与双方最终共识，去掉了过程对话与重复草稿；原始全程记录见同目录 `live_transcript.md`，独立终审原文见 `final_opus_review.md`。",
        "",
        "## 原始任务",
        "",
        task.strip(),
        "",
        "---",
        "",
        body,
        "",
    ]
    return "\n".join(lines).rstrip() + "\n"


def _extract_final_plan_section(text: str) -> str:
    """For structured critique rounds, keep the final plan section (heading 4+) without earlier debate preamble."""
    clean = (text or "").strip()
    m = re.search(r"(?m)^##\s*4\.\s*[^\n]*(?:方案|结论|建议)[^\n]*\n", clean)
    if m:
        return clean[m.start():].strip()
    return clean


def render_summary(
    task: str,
    workspace: Path,
    run_dir: Path,
    agy_model: Optional[str],
    codex_model: Optional[str],
    opus_model: str,
    opus_effort: Optional[str],
    transcripts: list[RoundRecord],
    opus_review: str,
) -> str:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [
        "# Roundtable 汇总报告",
        "",
        f"- **时间**：{now}",
        f"- **工作目录**：`{workspace}`",
        f"- **讨论轮数**：{len(transcripts)} 轮",
        f"- **Antigravity 模型**：`{agy_model or '默认'}`",
        f"- **Codex 模型**：`{codex_model or '默认'}`",
        f"- **Claude 终审模型**：`{opus_model}`（effort: `{opus_effort or 'default'}`）",
        "- **当前状态**：讨论与终审已完成（未修改任何业务文件）。",
        "",
        "## 原始任务",
        "",
        task.strip(),
        "",
        "---",
        "",
        "## Claude 终审意见",
        "",
        opus_review.strip(),
        "",
        "---",
        "",
        "## 最终方案",
        "",
    ]

    if transcripts:
        last_rec = transcripts[-1]
        last_len = len((last_rec.agy_text or "").strip()) + len((last_rec.codex_text or "").strip())
        # If the final round is a brief sign-off/amendment (< 6000 chars), also attach the
        # latest substantial plan section so the summary stays self-contained without dumping old drafts.
        base_rec: Optional[RoundRecord] = None
        if last_len < 6000 and len(transcripts) > 1:
            for prev in reversed(transcripts[:-1]):
                p_len = len((prev.agy_text or "").strip()) + len((prev.codex_text or "").strip())
                if p_len >= 6000:
                    base_rec = prev
                    break

        if base_rec is not None:
            agy_plan = _extract_final_plan_section(base_rec.agy_text)
            codex_plan = _extract_final_plan_section(base_rec.codex_text)
            lines.extend(
                [
                    f"### 最终定稿确认（第 {last_rec.round_num} 轮）",
                    "",
                    "#### Antigravity",
                    "",
                    last_rec.agy_text.strip(),
                    "",
                    "#### Codex",
                    "",
                    last_rec.codex_text.strip(),
                    "",
                    f"### 对应完整方案主体（第 {base_rec.round_num} 轮定稿章节）",
                    "",
                    "#### Antigravity",
                    "",
                    agy_plan,
                    "",
                    "#### Codex",
                    "",
                    codex_plan,
                    "",
                ]
            )
        else:
            lines.extend(
                [
                    f"### 第 {last_rec.round_num} 轮最终方案",
                    "",
                    "#### Antigravity",
                    "",
                    _extract_final_plan_section(last_rec.agy_text),
                    "",
                    "#### Codex",
                    "",
                    _extract_final_plan_section(last_rec.codex_text),
                    "",
                ]
            )

    lines.extend(
        [
            "---",
            "",
            f"> 说明：本报告仅保留终审结论与最终方案；第 1–{len(transcripts)} 轮全部原始发言与过程插话已保存在同目录 `live_transcript.md`。",
            "",
        ]
    )
    return "\n".join(lines).rstrip() + "\n"


def write_handoff(run_dir: Path, summary_path: Path, choice_label: str, user_note: str) -> Path:
    handoff_path = run_dir / "HANDOFF.md"
    content = (
        f"# 执行交接单\n\n"
        f"- **用户指定执行方**：{choice_label}\n"
        f"- **完整讨论与终审报告**：`{summary_path}`\n"
        f"- **用户补充要求**：{user_note or '（无）'}\n\n"
        "请先阅读上述汇总报告（重点看 Claude Opus 终审的「共同盲区」「未解决分歧」和「已达成共识」），"
        "确认后再开始实施；遇到未在报告里敲定的取舍，先停下来问用户。\n"
    )
    handoff_path.write_text(content, encoding="utf-8")
    return handoff_path


def prompt_after_round(round_num: int, live_path: Path) -> tuple[str, Optional[str]]:
    """Ask the user whether to continue, interject & continue, stop for Opus review, or quit."""
    print("\n" + "-" * 68)
    print(f"第 {round_num} 轮已结束，完整记录已实时保存：{live_path}")
    print("接下来怎么办？")
    print("  [回车 / c] 继续下一轮（双方互评）")
    print("  [i]        带入你的追问/意见，再继续下一轮")
    print("  [s]        停止讨论，现在交给 Claude 终审收尾")
    print("  [q]        直接退出，不做终审（已有记录保留）")
    while True:
        raw = input("请选择 [c/i/s/q]（默认 c）：").strip().lower()
        if raw in ("", "c"):
            return "continue", None
        if raw == "s":
            return "stop", None
        if raw == "q":
            return "quit", None
        if raw == "i":
            print("请输入你想插话/追问的内容（可多行，空行或单独输入 END 提交）：")
            lines: list[str] = []
            while True:
                try:
                    line = input()
                except EOFError:
                    break
                if line.strip() == "END" or line == "":
                    break
                lines.append(line)
            note = "\n".join(lines).strip()
            if not note:
                print("补充意见为空，请重新选择。")
                continue
            return "continue", note
        print(f"未识别选项 `{raw}`，请输入 c、i、s 或 q。")


def run_check(args: argparse.Namespace) -> int:
    print("=== Roundtable 环境检查 ===")
    print(f"Python   : {sys.version.split()[0]} ({sys.executable})")
    print(f"pywinpty : {'已安装（可启用 ConPTY 防空输出回退）' if has_pywinpty() else '未安装（Windows 可选：pip install pywinpty）'}")

    codex_bin = find_codex(args.codex_bin)
    if codex_bin:
        print(f"Codex    : OK -> {codex_bin} ({probe_binary(codex_bin)})")
    else:
        print("Codex    : MISSING（未找到 codex CLI）")

    agy_bin = find_agy(args.agy_bin)
    if agy_bin:
        print(f"agy CLI  : OK -> {agy_bin} ({probe_binary(agy_bin)})")
        if args.opus_model == "auto":
            try:
                models = list_agy_models(agy_bin, Path(args.workspace).resolve())
                picked = pick_opus_model(models)
                if picked:
                    print(f"终审模型 : 自动识别 -> {picked}")
                else:
                    print("终审模型 : 未在 `agy models` 中自动匹配到 Claude 模型（可用 --opus-model 手动指定）")
            except Exception as exc:
                print(f"终审模型 : 查询失败 -> {exc}")
        else:
            print(f"终审模型 : 手动指定 -> {args.opus_model}")
    else:
        print("agy CLI  : MISSING（未安装或不在 PATH）")
        if os.name == "nt":
            print("           Windows 官方安装命令（PowerShell）：")
            print("             irm https://antigravity.google/cli/install.ps1 | iex")
            print("           装完重开终端，运行 `agy` 登录一次，再运行 `agy models` 查看可用 Claude 模型名。")

    return 0 if (codex_bin and agy_bin) else 1


def read_task(args: argparse.Namespace) -> str:
    if args.task_file:
        return Path(args.task_file).read_text(encoding="utf-8").strip()
    if args.task:
        return " ".join(args.task).strip()
    if args.dry_run:
        return "（dry-run 示例任务）评估当前项目下一步最合理的执行方案。"
    print("请输入你要让 Antigravity 和 Codex 讨论的任务（单独一行输入 END 结束）：")
    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == "END":
            break
        lines.append(line)
    return "\n".join(lines).strip()


def prompt_human_decision(
    run_dir: Path,
    summary_path: Path,
    workspace: Path,
    agy_bin: str,
    codex_bin: str,
    codex_model: Optional[str],
) -> None:
    print("\n" + "=" * 68)
    print(f"终审报告已生成：{summary_path}")
    print("当前未修改任何业务文件。请选择接下来由谁执行：")
    print("  [1] Antigravity（生成交接单，确认后打开交互式 `agy` 会话）")
    print("  [2] Codex（生成交接单，确认后以 workspace-write 沙盒运行）")
    print("  [3] 拆分给两边（只生成 HANDOFF.md 交接单，由你分别派活）")
    print("  [0] 暂不执行，我先看完报告再决定（默认）")
    choice = input("请输入选项 [0/1/2/3]：").strip() or "0"
    if choice == "0":
        print("已停在决策门。你可以随时打开上面的汇总报告再决定。")
        return

    label_map = {"1": "Antigravity", "2": "Codex", "3": "拆分合作（由用户分别派发）"}
    if choice not in label_map:
        print(f"未识别选项 `{choice}`，已安全退出，不执行任何操作。")
        return

    user_note = input("补充给执行方的要求（可留空回车）：").strip()
    handoff_path = write_handoff(run_dir, summary_path, label_map[choice], user_note)
    print(f"已写入交接单：{handoff_path}")

    if choice == "3":
        print("你可以把 HANDOFF.md 的内容分别发给 Antigravity 和 Codex 的桌面窗口或 CLI。")
        return

    if choice == "1":
        print(f"建议命令：{agy_bin}（打开后让它读取 `{handoff_path}`）")
        confirm = input("现在启动交互式 Antigravity 会话吗？[y/N]：").strip().lower()
        if confirm == "y":
            subprocess.run([agy_bin], cwd=str(workspace), shell=agy_bin.lower().endswith((".cmd", ".bat")))
        return

    if choice == "2":
        cmd = [
            codex_bin,
            "exec",
            "--sandbox",
            "workspace-write",
            "--skip-git-repo-check",
            "-C",
            str(workspace),
        ]
        if os.name == "nt":
            cmd.extend(["-c", 'windows.sandbox="unelevated"'])
        if codex_model:
            cmd.extend(["-m", codex_model])
        exec_prompt = (
            f"请先阅读 `{handoff_path}` 和 `{summary_path}`，然后严格按用户的执行决议完成任务。"
        )
        cmd.append("-")
        print("建议命令：" + subprocess.list2cmdline(cmd))
        confirm = input("现在启动 Codex（workspace-write 沙盒）执行吗？[y/N]：").strip().lower()
        if confirm == "y":
            subprocess.run(
                cmd,
                input=exec_prompt,
                cwd=str(workspace),
                text=True,
                encoding="utf-8",
                errors="replace",
            )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Antigravity + Codex 只读讨论（不限轮数，由你随时喊停）-> Claude 终审整合"
    )
    parser.add_argument("task", nargs="*", help="任务描述（也可使用 --task-file 或交互输入）")
    parser.add_argument("--task-file", help="从 UTF-8 文件读取任务描述")
    parser.add_argument("--workspace", default=os.getcwd(), help="要讨论的项目目录（默认当前目录）")
    parser.add_argument(
        "--rounds",
        type=int,
        default=0,
        help="可选：固定最多讨论 N 轮（默认 0 = 不限轮数，每轮结束后由你决定继续还是交 Claude 终审）",
    )
    parser.add_argument("--agy-model", default=None, help="Antigravity 讨论阶段模型（默认不传，用 agy 默认模型）")
    parser.add_argument("--codex-model", default=None, help="Codex 讨论/执行模型（默认不传，用 codex 默认模型）")
    parser.add_argument(
        "--opus-model",
        default="auto",
        help="终审使用的 Claude 模型 ID，或 auto 自动从 `agy models` 匹配（优先 Sonnet）",
    )
    parser.add_argument(
        "--opus-effort",
        default="high",
        help="终审模型的 --effort 级别（若模型 ID 已带 -low/-medium/-high/-xhigh 会自动跳过；传 none 也可显式关闭）",
    )
    parser.add_argument("--agy-bin", default=None, help="手动指定 agy 可执行文件路径")
    parser.add_argument("--codex-bin", default=None, help="手动指定 codex 可执行文件路径")
    parser.add_argument("--output-dir", default=None, help="结果输出目录（默认 <workspace>/ai_council_runs/<时间戳>）")
    parser.add_argument("--timeout", type=int, default=600, help="单次模型调用超时秒数（默认 600）")
    parser.add_argument("--keep-codex-sessions", action="store_true", help="保留 Codex 讨论会话到历史列表")
    parser.add_argument("--no-context", action="store_true", help="关闭自动提取工作区 .docx/.pptx/.xlsx/.pdf/.md 文本")
    parser.add_argument("--context-max-chars", type=int, default=80000, help="自动附带文档摘要总字数上限（默认 80000）")
    parser.add_argument("--no-prompt", action="store_true", help="非交互模式（必须配合 --rounds >= 1 使用）")
    parser.add_argument("--check", action="store_true", help="仅检查本地环境与 CLI 可用性")
    parser.add_argument("--dry-run", action="store_true", help="生成示例 prompt 与目录结构，但不真正调用模型")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    if args.rounds < 0:
        print("错误：--rounds 必须 >= 0（0 表示不限轮数，由你随时喊停）", file=sys.stderr)
        return 2
    if args.no_prompt and args.rounds == 0 and not args.check and not args.dry_run:
        print("错误：--no-prompt 模式下请显式指定 --rounds（例如 --rounds 2），避免无限循环。", file=sys.stderr)
        return 2

    if args.check:
        return run_check(args)

    workspace = Path(args.workspace).resolve()
    if not workspace.is_dir():
        print(f"错误：工作目录不存在：{workspace}", file=sys.stderr)
        return 2

    task = read_task(args)
    if not task:
        print("错误：任务内容为空。", file=sys.stderr)
        return 2

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = Path(args.output_dir).resolve() if args.output_dir else workspace / "ai_council_runs" / stamp
    prompts_dir = run_dir / "prompts"
    prompts_dir.mkdir(parents=True, exist_ok=True)
    (run_dir / "task.md").write_text(task + "\n", encoding="utf-8")
    live_path = run_dir / "live_transcript.md"
    init_live_transcript(live_path, task, workspace)

    codex_bin = find_codex(args.codex_bin)
    agy_bin = find_agy(args.agy_bin)

    ctx_dir: Optional[Path] = None
    bundle_path: Optional[Path] = None
    ctx_markdown = ""
    if not args.no_context:
        ctx_dir, bundle_path, ctx_markdown = doc_extract.build_workspace_context(
            workspace,
            run_dir,
            max_total_chars=max(args.context_max_chars, 4000),
        )
        if ctx_dir:
            print(f"已自动提取工作区文档纯文本：{ctx_dir}（总摘要：{bundle_path}）")

    if args.dry_run:
        r1_agy = build_round1_prompt(task, "Antigravity（默认模型）", workspace, ctx_markdown)
        r1_codex = build_round1_prompt(task, "Codex（默认模型）", workspace, ctx_markdown)
        (prompts_dir / "round1_agy.md").write_text(r1_agy, encoding="utf-8")
        (prompts_dir / "round1_codex.md").write_text(r1_codex, encoding="utf-8")
        r2_agy = build_critique_prompt(
            task,
            2,
            "Antigravity（默认模型）",
            "Codex（默认模型）",
            "（dry-run 占位：Antigravity 第 1 轮）",
            "（dry-run 占位：Codex 第 1 轮）",
            workspace,
            user_note="（dry-run 占位：用户插话追问）",
            context_dir=ctx_dir,
        )
        (prompts_dir / "round2_agy.md").write_text(r2_agy, encoding="utf-8")
        opus_prompt = build_opus_review_prompt(
            task,
            [
                RoundRecord(1, "（dry-run 占位：Antigravity 第 1 轮）", "（dry-run 占位：Codex 第 1 轮）"),
                RoundRecord(
                    2,
                    "（dry-run 占位：Antigravity 第 2 轮）",
                    "（dry-run 占位：Codex 第 2 轮）",
                    user_note_before="（dry-run 占位：用户插话追问）",
                ),
            ],
            workspace,
        )
        (prompts_dir / "final_opus_review.md").write_text(opus_prompt, encoding="utf-8")
        print("=== DRY RUN 完成（未调用任何模型） ===")
        print(f"工作目录 : {workspace}")
        print(f"输出目录 : {run_dir}")
        print(f"实时记录 : {live_path}")
        print(f"Codex    : {codex_bin or 'MISSING'}")
        print(f"agy CLI  : {agy_bin or 'MISSING'}")
        print(f"Opus模型 : {args.opus_model} (effort={args.opus_effort})")
        print(f"轮数模式 : {'不限（每轮后由你决定继续或交 Opus）' if args.rounds == 0 else f'最多 {args.rounds} 轮'}")
        print(f"已生成 prompt 示例：{prompts_dir}")
        return 0

    if not codex_bin:
        print("错误：未找到可用的 `codex` CLI。请运行 `--check` 查看状态。", file=sys.stderr)
        return 1
    if not agy_bin:
        print(
            "错误：未找到可用的 `agy` CLI。\n"
            "Windows 官方安装命令（PowerShell）：irm https://antigravity.google/cli/install.ps1 | iex\n"
            "装完重开终端，运行 `agy` 登录一次，再运行 `--check` 确认。",
            file=sys.stderr,
        )
        return 1

    opus_model = args.opus_model
    if opus_model == "auto":
        print("[初始化] 正在通过 `agy models` 自动匹配 Claude Opus 模型...")
        models = list_agy_models(agy_bin, workspace)
        picked = pick_opus_model(models)
        if not picked:
            print(
                "错误：未能从 `agy models` 自动找到 claude-opus-* 模型。\n"
                "请先手动运行 `agy models` 查看可用模型，再用 `--opus-model <模型ID>` 指定。",
                file=sys.stderr,
            )
            return 1
        opus_model = picked
    print(f"使用配置：Codex={codex_bin} | agy={agy_bin} | Opus终审={opus_model} (effort={args.opus_effort})")
    print(f"实时记录文件：{live_path}")
    if args.rounds == 0:
        print("讨论模式：不限轮数。每轮两边发言完会完整打印，并由你决定继续、插话还是交 Claude Opus 终审。")
    else:
        print(f"讨论模式：最多 {args.rounds} 轮（每轮结束也可提前喊停交 Claude Opus 终审）。")

    transcripts: list[RoundRecord] = []
    pending_user_note: Optional[str] = None
    rnum = 1

    while True:
        stage = "独立提案" if rnum == 1 else "平等互评"
        print(f"\n>>> 第 {rnum} 轮（{stage}）：Antigravity 与 Codex 正在并行思考（谁先答完先打印谁）...")
        if rnum == 1:
            agy_prompt = build_round1_prompt(
                task, f"Antigravity（{args.agy_model or '默认模型'}）", workspace, ctx_markdown
            )
            codex_prompt = build_round1_prompt(
                task, f"Codex（{args.codex_model or '默认模型'}）", workspace, ctx_markdown
            )
        else:
            prev = transcripts[-1]
            earlier = transcripts[:-1]
            agy_prompt = build_critique_prompt(
                task,
                rnum,
                f"Antigravity（{args.agy_model or '默认模型'}）",
                f"Codex（{args.codex_model or '默认模型'}）",
                prev.agy_text,
                prev.codex_text,
                workspace,
                user_note=pending_user_note,
                context_dir=ctx_dir,
                history=earlier,
                run_dir=run_dir,
            )
            codex_prompt = build_critique_prompt(
                task,
                rnum,
                f"Codex（{args.codex_model or '默认模型'}）",
                f"Antigravity（{args.agy_model or '默认模型'}）",
                prev.codex_text,
                prev.agy_text,
                workspace,
                user_note=pending_user_note,
                context_dir=ctx_dir,
                history=earlier,
                run_dir=run_dir,
            )

        if pending_user_note:
            append_live_transcript(live_path, f"主持人（用户）在第 {rnum} 轮前的补充 / 追问", pending_user_note)

        agy_prompt_file = prompts_dir / f"round{rnum}_agy.md"
        codex_prompt_file = prompts_dir / f"round{rnum}_codex.md"
        agy_prompt_file.write_text(agy_prompt, encoding="utf-8")
        codex_prompt_file.write_text(codex_prompt, encoding="utf-8")

        agy_out_file = run_dir / f"round{rnum}_agy.md"
        codex_out_file = run_dir / f"round{rnum}_codex.md"

        results: dict[str, AgentResult] = {}
        with ThreadPoolExecutor(max_workers=2) as pool:
            futures = {
                pool.submit(
                    invoke_agy,
                    agy_bin,
                    agy_prompt_file,
                    workspace,
                    agy_out_file,
                    args.timeout,
                    args.agy_model,
                    None,
                ): "agy",
                pool.submit(
                    invoke_codex,
                    codex_bin,
                    codex_prompt,
                    workspace,
                    codex_out_file,
                    args.timeout,
                    args.codex_model,
                    args.keep_codex_sessions,
                ): "codex",
            }
            for fut in as_completed(futures):
                who = futures[fut]
                res = fut.result()
                results[who] = res
                if who == "agy":
                    tag = "Antigravity（ConPTY）" if res.used_conpty else "Antigravity"
                else:
                    tag = "Codex"
                print_agent_block(f"第 {rnum} 轮 | {tag}", res.output)
                append_live_transcript(live_path, f"第 {rnum} 轮（{stage}）— {tag}", res.output)

        transcripts.append(
            RoundRecord(
                round_num=rnum,
                agy_text=results["agy"].output,
                codex_text=results["codex"].output,
                user_note_before=pending_user_note,
            )
        )
        pending_user_note = None

        if args.rounds > 0 and rnum >= args.rounds:
            print(f"\n已达到 --rounds {args.rounds} 上限，准备进入 Claude Opus 终审。")
            break

        if args.no_prompt:
            rnum += 1
            continue

        action, note = prompt_after_round(rnum, live_path)
        if action == "stop":
            break
        if action == "quit":
            print(f"已退出，未调用 Claude Opus 终审。已有讨论记录保存在：{live_path}")
            return 0
        pending_user_note = note
        rnum += 1

    print(f"\n>>> 正在调用 Antigravity Claude Opus ({opus_model}) 做终审收尾（共审阅 {len(transcripts)} 轮记录）...")
    opus_prompt = build_opus_review_prompt(task, transcripts, workspace)
    opus_prompt_file = prompts_dir / "final_opus_review.md"
    opus_prompt_file.write_text(opus_prompt, encoding="utf-8")
    opus_out_file = run_dir / "final_opus_review.md"
    opus_res = invoke_agy(
        agy_bin,
        opus_prompt_file,
        workspace,
        opus_out_file,
        args.timeout,
        opus_model,
        args.opus_effort,
    )

    summary = render_summary(
        task=task,
        workspace=workspace,
        run_dir=run_dir,
        agy_model=args.agy_model,
        codex_model=args.codex_model,
        opus_model=opus_model,
        opus_effort=args.opus_effort,
        transcripts=transcripts,
        opus_review=opus_res.output,
    )
    summary_path = run_dir / "council_summary.md"
    summary_path.write_text(summary, encoding="utf-8")
    append_live_transcript(live_path, f"Claude Opus 终审收尾（{opus_model}）", opus_res.output)

    print_agent_block(f"终审（共 {len(transcripts)} 轮） | Claude Opus（{opus_model}）", opus_res.output)
    print(f"完整报告已保存：{summary_path}")

    if not args.no_prompt:
        prompt_human_decision(run_dir, summary_path, workspace, agy_bin, codex_bin, args.codex_model)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except CouncilError as exc:
        print(f"运行失败：{exc}", file=sys.stderr)
        raise SystemExit(1)
    except KeyboardInterrupt:
        print("\n已取消（已完成的轮次仍保留在输出目录中）。", file=sys.stderr)
        raise SystemExit(130)
