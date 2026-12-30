#!/usr/bin/env python3
"""Minimal local Web UI for AI Council (works in any browser or VS Code Simple Browser).

Zero third-party dependencies (Python stdlib ThreadingHTTPServer).
Reuses council.py directly so discussion prompts, safety boundaries, and file outputs
stay 100% identical to the CLI version.

Security:
  - Binds strictly to 127.0.0.1 (localhost only).
  - Never runs YOLO/skip-permission flags; all discussion rounds stay read-only.
  - Rejects cross-origin POST requests from non-localhost origins.
  - Decision gate only generates HANDOFF.md and copy-pasteable commands; never auto-edits files.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from http import HTTPStatus
import http.client
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import threading
import time
from typing import Any, Optional
from urllib.parse import parse_qs, quote, urlparse
import webbrowser

SCRIPT_DIR = Path(__file__).resolve().parent
STATIC_DIR = SCRIPT_DIR / "static"
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import council  # noqa: E402
import doc_extract  # noqa: E402
import docx_export  # noqa: E402

USER_NOTE_FILE_RE = re.compile(r"^user_note_round(\d+)\.md$")
ROUND_FILE_RE = re.compile(r"^round(\d+)_(agy|codex)\.md$")


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


CONFIG_PATH = SCRIPT_DIR / "config.json"
STATE_FILE = SCRIPT_DIR / ".web_ui_state.json"
LOG_FILE = SCRIPT_DIR / "web_ui.log"
GENERIC_PARENT_NAMES = {"documents", "desktop", "downloads", "tools", "apps", "software", "projects"}


def _configure_windowless_io() -> None:
    """Redirect None stdio under pythonw.exe to a small log file so writes never crash."""
    if sys.stdout is not None and sys.stderr is not None:
        return
    try:
        mode = "w" if LOG_FILE.is_file() and LOG_FILE.stat().st_size > 1_048_576 else "a"
        log_fp = LOG_FILE.open(mode, encoding="utf-8", buffering=1)
        if sys.stdout is None:
            sys.stdout = log_fp
        if sys.stderr is None:
            sys.stderr = log_fp
    except Exception:
        devnull = open(os.devnull, "w", encoding="utf-8")
        if sys.stdout is None:
            sys.stdout = devnull
        if sys.stderr is None:
            sys.stderr = devnull


def _ping_ai_council(port: int, timeout: float = 0.6) -> bool:
    conn: Optional[http.client.HTTPConnection] = None
    try:
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
        conn.request("GET", "/api/ping", headers={"Host": f"127.0.0.1:{port}"})
        resp = conn.getresponse()
        if resp.status != 200:
            return False
        data = json.loads(resp.read().decode("utf-8", errors="replace"))
        return data.get("app") == "ai_council"
    except Exception:
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def _probe_existing_server(preferred_port: int) -> Optional[str]:
    candidates: list[int] = []
    if STATE_FILE.is_file():
        try:
            st = json.loads(STATE_FILE.read_text(encoding="utf-8", errors="replace"))
            p = int(st.get("port") or 0)
            if p > 0:
                candidates.append(p)
        except Exception:
            pass
    if preferred_port > 0 and preferred_port not in candidates:
        candidates.append(preferred_port)
    for port in candidates:
        if _ping_ai_council(port):
            return f"http://127.0.0.1:{port}/"
    return None


def _write_state_file(port: int, url: str) -> None:
    try:
        STATE_FILE.write_text(
            json.dumps({"pid": os.getpid(), "port": port, "url": url}, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    except Exception:
        pass


def _remove_state_file_if_owned() -> None:
    try:
        if not STATE_FILE.is_file():
            return
        st = json.loads(STATE_FILE.read_text(encoding="utf-8", errors="replace"))
        if int(st.get("pid") or -1) == os.getpid():
            STATE_FILE.unlink(missing_ok=True)
    except Exception:
        pass


def load_last_workspace() -> Optional[Path]:
    if not CONFIG_PATH.is_file():
        return None
    try:
        data = json.loads(CONFIG_PATH.read_text(encoding="utf-8", errors="replace"))
        p = Path(str(data.get("last_workspace") or "")).resolve()
        return p if p.is_dir() else None
    except Exception:
        return None


def save_last_workspace(ws: Path) -> None:
    try:
        CONFIG_PATH.write_text(
            json.dumps({"last_workspace": str(ws.resolve())}, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    except Exception:
        pass


_PICKER_LOCK = threading.Lock()
_PICKER_SCRIPT = (
    "import os, sys\n"
    "if os.name == 'nt':\n"
    "    try:\n"
    "        import ctypes\n"
    "        ctypes.windll.shcore.SetProcessDpiAwareness(1)\n"
    "    except Exception:\n"
    "        pass\n"
    "import tkinter as tk\n"
    "from tkinter import filedialog\n"
    "init_dir = sys.argv[1] if len(sys.argv) > 1 and os.path.isdir(sys.argv[1]) else os.path.expanduser('~')\n"
    "root = tk.Tk()\n"
    "root.withdraw()\n"
    "root.attributes('-topmost', True)\n"
    "root.update()\n"
    "chosen = filedialog.askdirectory(parent=root, title='选择讨论工作文件夹', initialdir=init_dir, mustexist=True)\n"
    "root.destroy()\n"
    "if chosen:\n"
    "    sys.stdout.buffer.write(os.path.normpath(chosen).encode('utf-8'))\n"
)


def pick_directory(initial_dir: Optional[str] = None) -> tuple[Optional[Path], bool]:
    """Open native folder picker in a clean subprocess. Returns (path_or_none, was_busy)."""
    if not _PICKER_LOCK.acquire(blocking=False):
        return None, True
    try:
        init = ""
        if initial_dir:
            cand = Path(initial_dir).expanduser()
            if cand.is_dir():
                init = str(cand.resolve())
        if not init:
            docs = Path.home() / "Documents"
            init = str(docs) if docs.is_dir() else str(Path.home())

        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        proc = subprocess.run(
            [sys.executable, "-c", _PICKER_SCRIPT, init],
            capture_output=True,
            env=env,
            timeout=300,
        )
        if proc.returncode != 0:
            err = proc.stderr.decode("utf-8", errors="replace").strip()
            raise ValueError(f"无法打开系统文件夹选择框：{err or 'tkinter 不可用'}")
        chosen = proc.stdout.decode("utf-8", errors="replace").strip()
        if not chosen:
            return None, False
        p = Path(chosen).resolve()
        if not p.is_dir():
            raise ValueError(f"所选路径不是有效文件夹：{p}")
        return p, False
    except subprocess.TimeoutExpired:
        return None, False
    finally:
        _PICKER_LOCK.release()


def default_workspace() -> Path:
    saved = load_last_workspace()
    if saved is not None:
        return saved
    parent = SCRIPT_DIR.parent
    if parent.is_dir() and parent != Path.home() and parent.name.lower() not in GENERIC_PARENT_NAMES:
        return parent
    return SCRIPT_DIR


def read_codex_defaults() -> tuple[Optional[str], Optional[str]]:
    """Read top-level model & model_reasoning_effort from ~/.codex/config.toml (no secrets)."""
    cfg = Path.home() / ".codex" / "config.toml"
    if not cfg.is_file():
        return None, None
    model: Optional[str] = None
    effort: Optional[str] = None
    try:
        for raw_line in cfg.read_text(encoding="utf-8", errors="replace").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#"):
                continue
            if line.startswith("["):
                break
            m = re.match(r'^model\s*=\s*"([^"]+)"', line)
            if m:
                model = m.group(1).strip()
                continue
            e = re.match(r'^model_reasoning_effort\s*=\s*"([^"]+)"', line)
            if e:
                effort = e.group(1).strip()
    except Exception:
        return None, None
    return model, effort


def read_codex_models() -> list[dict[str, Any]]:
    """Read visible model catalog from ~/.codex/models_cache.json (metadata only, no secrets)."""
    cache_path = Path.home() / ".codex" / "models_cache.json"
    if not cache_path.is_file():
        return []
    try:
        raw = json.loads(cache_path.read_text(encoding="utf-8", errors="replace"))
        models = raw.get("models") if isinstance(raw, dict) else []
        if not isinstance(models, list):
            return []
        visible: list[tuple[int, dict[str, Any]]] = []
        for idx, item in enumerate(models):
            if not isinstance(item, dict):
                continue
            slug = str(item.get("slug") or "").strip()
            if not slug or str(item.get("visibility") or "").lower() == "hide":
                continue
            display = str(item.get("display_name") or slug).strip()
            display = re.sub(r"^(GPT-[\d.]+)-", r"\1 ", display, flags=re.IGNORECASE)
            raw_levels = item.get("supported_reasoning_levels") or []
            efforts: list[str] = []
            for lv in raw_levels:
                val = lv.get("effort") if isinstance(lv, dict) else lv
                s = str(val or "").strip().lower()
                if s and s not in efforts:
                    efforts.append(s)
            pri = item.get("priority")
            order = int(pri) if isinstance(pri, (int, float)) else 999 + idx
            visible.append((
                order,
                {
                    "id": slug,
                    "label": display,
                    "default_effort": str(item.get("default_reasoning_level") or "").strip().lower(),
                    "efforts": efforts,
                },
            ))
        visible.sort(key=lambda pair: pair[0])
        return [entry for _, entry in visible]
    except Exception:
        return []


@dataclass
class EnvInfo:
    codex_bin: Optional[str] = None
    codex_version: Optional[str] = None
    codex_default_model: Optional[str] = None
    codex_default_effort: Optional[str] = None
    codex_model_options: list[dict[str, Any]] = field(default_factory=list)
    agy_bin: Optional[str] = None
    agy_version: Optional[str] = None
    opus_models: list[str] = field(default_factory=list)
    opus_model_options: list[dict[str, str]] = field(default_factory=list)
    default_opus: Optional[str] = None
    all_agy_models: list[str] = field(default_factory=list)
    agy_model_options: list[dict[str, str]] = field(default_factory=list)
    pywinpty: bool = False
    checked_at: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "codex_ok": bool(self.codex_bin),
            "codex_bin": self.codex_bin,
            "codex_version": self.codex_version,
            "codex_default_model": self.codex_default_model,
            "codex_default_effort": self.codex_default_effort,
            "codex_model_options": self.codex_model_options,
            "agy_ok": bool(self.agy_bin),
            "agy_bin": self.agy_bin,
            "agy_version": self.agy_version,
            "opus_models": self.opus_models,
            "opus_model_options": self.opus_model_options,
            "default_opus": self.default_opus,
            "all_agy_models": self.all_agy_models,
            "agy_model_options": self.agy_model_options,
            "pywinpty": self.pywinpty,
            "checked_at": self.checked_at,
        }


def detect_env(workspace: Path) -> EnvInfo:
    codex_bin = council.find_codex()
    codex_ver = council.probe_binary(codex_bin) if codex_bin else None
    codex_def_model, codex_def_effort = read_codex_defaults()
    codex_opts = read_codex_models()
    agy_bin = council.find_agy()
    agy_ver = council.probe_binary(agy_bin) if agy_bin else None
    opus_models: list[str] = []
    opus_opts: list[dict[str, str]] = []
    all_models: list[str] = []
    agy_opts: list[dict[str, str]] = []
    default_opus: Optional[str] = None

    if agy_bin:
        try:
            lines = council.list_agy_models(agy_bin, workspace, timeout=25)
            for line in lines:
                parts = line.split(None, 1)
                if not parts:
                    continue
                mid = parts[0].strip()
                label = parts[1].strip() if len(parts) > 1 else mid
                all_models.append(mid)
                agy_opts.append({"id": mid, "label": label})
                if "claude-" in mid.lower() and "opus" not in mid.lower() and mid not in opus_models:
                    opus_models.append(mid)
                    opus_opts.append({"id": mid, "label": label})
            # Prefer Sonnet (high > medium > low) as default reviewer since Opus triggers safety filters on long reviews.
            sonnet_ids = [m for m in opus_models if "sonnet" in m.lower()]
            if sonnet_ids:
                def _sonnet_score(name: str) -> tuple:
                    nums = tuple(int(x) for x in re.findall(r"\d+", name))
                    tier = 3 if "high" in name else (2 if "medium" in name else (1 if "low" in name else 0))
                    return (nums, tier, name)
                sonnet_ids.sort(key=_sonnet_score, reverse=True)
                default_opus = sonnet_ids[0]
            else:
                default_opus = opus_models[0] if opus_models else None
        except Exception:
            pass

    return EnvInfo(
        codex_bin=codex_bin,
        codex_version=codex_ver,
        codex_default_model=codex_def_model,
        codex_default_effort=codex_def_effort,
        codex_model_options=codex_opts,
        agy_bin=agy_bin,
        agy_version=agy_ver,
        opus_models=opus_models,
        opus_model_options=opus_opts,
        default_opus=default_opus,
        all_agy_models=all_models,
        agy_model_options=agy_opts,
        pywinpty=council.has_pywinpty(),
        checked_at=now_str(),
    )


class CouncilSessionManager:
    """Thread-safe controller for active and historical council runs."""

    def __init__(self, workspace: Path, timeout: int = 600) -> None:
        self.lock = threading.Lock()
        self.workspace = workspace.resolve()
        self.timeout = timeout
        self.env = detect_env(self.workspace)

        # Active session state
        self.session_id: Optional[str] = None
        self.status: str = "idle"  # idle | running_round | partial_error | awaiting_user | running_opus | opus_done | stopped | error
        self.task: str = ""
        self.display_title: Optional[str] = None
        self.run_dir: Optional[Path] = None
        self.live_path: Optional[Path] = None
        self.summary_path: Optional[Path] = None
        self.summary_docx_path: Optional[Path] = None
        self.handoff_path: Optional[Path] = None
        self.handoff_choice: Optional[str] = None
        self.handoff_command: Optional[str] = None
        self.agy_model: Optional[str] = None
        self.codex_model: Optional[str] = None
        self.codex_effort: Optional[str] = None
        self.opus_model: Optional[str] = None
        self.mode: str = "dialog"
        self.selected_files: Optional[list[str]] = None
        self.rounds: list[dict[str, Any]] = []
        self.partial_round: Optional[dict[str, Any]] = None
        self.opus_review: Optional[str] = None
        self.error: Optional[str] = None
        self.busy_started_at: Optional[float] = None
        self.readonly_history: bool = False
        self.keep_codex_sessions: bool = False
        self.created_at: Optional[str] = None
        self.cancel_token: Optional[council.CancelToken] = None
        self.retrying_side: Optional[str] = None

    def refresh_env(self, workspace: Optional[str] = None) -> dict[str, Any]:
        ws = Path(workspace).resolve() if workspace else self.workspace
        if not ws.is_dir():
            raise ValueError(f"工作目录不存在：{ws}")
        env = detect_env(ws)
        with self.lock:
            self.env = env
            if workspace:
                self.workspace = ws
        if workspace:
            save_last_workspace(ws)
        return env.to_dict()

    def set_workspace(self, ws: Path) -> None:
        resolved = ws.resolve()
        if not resolved.is_dir():
            raise ValueError(f"工作目录不存在：{resolved}")
        with self.lock:
            if self.status == "idle":
                self.workspace = resolved
        save_last_workspace(resolved)

    def get_state(self) -> dict[str, Any]:
        with self.lock:
            elapsed = None
            if self.busy_started_at and self.status in ("running_round", "running_opus"):
                elapsed = round(time.time() - self.busy_started_at, 1)
            return {
                "session_id": self.session_id,
                "status": self.status,
                "workspace": str(self.workspace),
                "task": self.task,
                "display_title": self.display_title,
                "run_dir": str(self.run_dir) if self.run_dir else None,
                "live_path": str(self.live_path) if self.live_path else None,
                "summary_path": str(self.summary_path) if self.summary_path else None,
                "summary_docx_path": str(self.summary_docx_path) if self.summary_docx_path else None,
                "handoff_path": str(self.handoff_path) if self.handoff_path else None,
                "handoff_choice": self.handoff_choice,
                "handoff_command": self.handoff_command,
                "agy_model": self.agy_model,
                "codex_model": self.codex_model,
                "codex_effort": self.codex_effort,
                "opus_model": self.opus_model,
                "mode": self.mode,
                "selected_files": self.selected_files,
                "rounds": list(self.rounds),
                "partial_round": dict(self.partial_round) if self.partial_round else None,
                "opus_review": self.opus_review,
                "error": self.error,
                "retrying_side": self.retrying_side,
                "elapsed_sec": elapsed,
                "readonly_history": self.readonly_history,
                "created_at": self.created_at,
                "env": self.env.to_dict(),
            }

    def list_files(self, workspace: Optional[str] = None) -> dict[str, Any]:
        ws = Path(workspace).resolve() if workspace else self.workspace
        if not ws.is_dir():
            raise ValueError(f"工作目录不存在：{ws}")
        return {
            "workspace": str(ws),
            "files": doc_extract.list_workspace_files(ws),
        }

    def _validate_run_dir(self, run_dir_str: str) -> Path:
        target = Path(run_dir_str).resolve()
        if not target.is_dir() or target.parent.name != "ai_council_runs":
            raise ValueError("只能管理 ai_council_runs 目录下的讨论记录。")
        return target

    def _read_meta(self, run_dir: Path) -> dict[str, Any]:
        mf = run_dir / "meta.json"
        if not mf.is_file():
            return {}
        try:
            data = json.loads(mf.read_text(encoding="utf-8", errors="replace"))
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _write_meta(self, run_dir: Path, meta: dict[str, Any]) -> None:
        (run_dir / "meta.json").write_text(
            json.dumps(meta, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )

    def rename_run(self, run_dir_str: str, title: str) -> dict[str, Any]:
        clean = (title or "").strip()
        if not clean:
            raise ValueError("标题不能为空。")
        target = self._validate_run_dir(run_dir_str)
        meta = self._read_meta(target)
        meta["title"] = clean[:100]
        meta["updated_at"] = now_str()
        self._write_meta(target, meta)
        with self.lock:
            if self.run_dir and self.run_dir.resolve() == target:
                self.display_title = meta["title"]
        return self.get_state()

    def delete_run(self, run_dir_str: str) -> dict[str, Any]:
        target = self._validate_run_dir(run_dir_str)
        with self.lock:
            is_active = bool(self.run_dir and self.run_dir.resolve() == target)
            if is_active and self.status in ("running_round", "running_opus"):
                raise ValueError("当前讨论正在运行中，请先停止生成再删除。")
        shutil.rmtree(target)
        if is_active:
            return self.reset_new()
        return self.get_state()

    def export_run_markdown(self, run_dir_str: str) -> tuple[str, bytes]:
        target = self._validate_run_dir(run_dir_str)
        meta = self._read_meta(target)
        base = meta.get("title") or target.name
        safe_base = re.sub(r'[<>:"/\\|?*\s]+', "_", str(base)).strip("_") or target.name
        filename = f"Roundtable_{safe_base}.md"
        for name in ("council_summary.md", "live_transcript.md"):
            cand = target / name
            if cand.is_file():
                return filename, cand.read_bytes()
        task = (target / "task.md").read_text(encoding="utf-8", errors="replace").strip() if (target / "task.md").is_file() else ""
        return filename, f"# Roundtable 记录：{base}\n\n{task}\n".encode("utf-8")

    def _discover_project_workspaces(self, ws: Path) -> list[Path]:
        """Return active workspace plus sibling project folders under the same collection directory."""
        resolved_ws = ws.resolve()
        found: list[Path] = []
        seen: set[str] = set()

        def add_dir(p: Path) -> None:
            try:
                rp = p.resolve()
            except OSError:
                return
            if not rp.is_dir():
                return
            key = str(rp).lower() if os.name == "nt" else str(rp)
            if key in seen:
                return
            seen.add(key)
            found.append(rp)

        add_dir(resolved_ws)

        skip_names = set(doc_extract.SKIP_DIRS)
        def _is_valid_child(child: Path) -> bool:
            if not child.is_dir():
                return False
            name = child.name
            if name in skip_names or name.startswith(".") or name.startswith("~$"):
                return False
            return True

        home = Path.home().resolve()
        generic_parents = {
            home,
            (home / "Documents").resolve(),
            (home / "Desktop").resolve(),
            (home / "Downloads").resolve(),
            (home / "Pictures").resolve(),
            (home / "Videos").resolve(),
            (home / "Music").resolve(),
        }
        parent = resolved_ws.parent
        parent_is_generic = (parent == parent.parent) or (parent in generic_parents)

        # Siblings under the parent folder (e.g., projects/project-a, projects/project-b)
        if parent.is_dir() and parent != resolved_ws:
            try:
                siblings = sorted(parent.iterdir(), key=lambda x: x.name.lower())
            except OSError:
                siblings = []
            for sib in siblings[:40]:
                if not _is_valid_child(sib):
                    continue
                if not parent_is_generic or (sib / "ai_council_runs").is_dir():
                    add_dir(sib)

        # If the user selected a collection folder directly (e.g., projects/), include child folders with runs
        try:
            children = sorted(resolved_ws.iterdir(), key=lambda x: x.name.lower())
        except OSError:
            children = []
        for ch in children[:40]:
            if _is_valid_child(ch) and (ch / "ai_council_runs").is_dir():
                add_dir(ch)

        return found[:40]

    def _collect_runs_for_dir(self, proj_ws: Path) -> list[dict[str, Any]]:
        runs_root = proj_ws / "ai_council_runs"
        if not runs_root.is_dir():
            return []
        items: list[dict[str, Any]] = []
        for entry in sorted(runs_root.iterdir(), reverse=True):
            if not entry.is_dir():
                continue
            meta = self._read_meta(entry)
            title = str(meta.get("title") or "").strip()
            task_file = entry / "task.md"
            if not title:
                title = entry.name
                if task_file.is_file():
                    raw = task_file.read_text(encoding="utf-8", errors="replace").strip()
                    if raw:
                        first_line = raw.splitlines()[0].strip()
                        title = first_line[:60] + ("…" if len(first_line) > 60 else "")
            round_nums: set[int] = set()
            for child in entry.iterdir():
                m = ROUND_FILE_RE.match(child.name)
                if m:
                    round_nums.add(int(m.group(1)))
            has_opus = (entry / "final_opus_review.md").is_file()
            has_handoff = (entry / "HANDOFF.md").is_file()
            run_status = "handoff" if has_handoff else ("opus_done" if has_opus else "active")
            mtime_ts = entry.stat().st_mtime
            items.append(
                {
                    "run_id": entry.name,
                    "run_dir": str(entry),
                    "workspace": str(proj_ws),
                    "workspace_name": proj_ws.name or str(proj_ws),
                    "title": title,
                    "round_count": len(round_nums),
                    "has_opus": has_opus,
                    "has_handoff": has_handoff,
                    "status": run_status,
                    "mtime": datetime.fromtimestamp(mtime_ts).strftime("%m-%d %H:%M"),
                    "_mtime_ts": mtime_ts,
                }
            )
        return items

    def list_runs_payload(self, workspace: Optional[str] = None) -> dict[str, Any]:
        ws = Path(workspace).resolve() if workspace else self.workspace
        ws_list = self._discover_project_workspaces(ws)
        all_items: list[dict[str, Any]] = []
        ws_meta: list[dict[str, Any]] = []
        ws_key = str(ws).lower() if os.name == "nt" else str(ws)

        for proj_ws in ws_list:
            proj_items = self._collect_runs_for_dir(proj_ws)
            latest_ts = max((it["_mtime_ts"] for it in proj_items), default=0.0)
            all_items.extend(proj_items)
            p_key = str(proj_ws).lower() if os.name == "nt" else str(proj_ws)
            ws_meta.append(
                {
                    "path": str(proj_ws),
                    "name": proj_ws.name or str(proj_ws),
                    "is_current": p_key == ws_key,
                    "run_count": len(proj_items),
                    "_latest_ts": latest_ts,
                }
            )

        all_items.sort(key=lambda x: (x["_mtime_ts"], x["run_id"]), reverse=True)
        ws_meta.sort(key=lambda x: (not x["is_current"], x["run_count"] == 0, -x["_latest_ts"], x["name"].lower()))
        for it in all_items:
            it.pop("_mtime_ts", None)
        for wm in ws_meta:
            wm.pop("_latest_ts", None)
        return {"runs": all_items[:120], "workspaces": ws_meta}

    def list_runs(self, workspace: Optional[str] = None) -> list[dict[str, Any]]:
        return self.list_runs_payload(workspace)["runs"]

    def load_run(self, run_dir_str: str) -> dict[str, Any]:
        with self.lock:
            if self.status in ("running_round", "running_opus"):
                raise ValueError("当前还有讨论或终审正在运行，请先等本轮完成。")
        target = Path(run_dir_str).resolve()
        if not target.is_dir():
            raise ValueError(f"记录目录不存在：{target}")

        task = ""
        task_file = target / "task.md"
        if task_file.is_file():
            task = task_file.read_text(encoding="utf-8", errors="replace").strip()

        by_round: dict[int, dict[str, Any]] = {}
        for child in sorted(target.iterdir()):
            m = ROUND_FILE_RE.match(child.name)
            if m:
                rnum = int(m.group(1))
                who = m.group(2)
                rec = by_round.setdefault(
                    rnum,
                    {
                        "round_num": rnum,
                        "stage": "独立提案" if rnum == 1 else "平等互评",
                        "user_note_before": None,
                        "agy_text": None,
                        "codex_text": None,
                        "agy_done": False,
                        "codex_done": False,
                        "agy_error": None,
                        "codex_error": None,
                        "agy_note": "",
                        "codex_note": "",
                    },
                )
                txt = child.read_text(encoding="utf-8", errors="replace").strip()
                rec[f"{who}_text"] = txt
                rec[f"{who}_done"] = True
                continue
            nm = USER_NOTE_FILE_RE.match(child.name)
            if nm:
                rnum = int(nm.group(1))
                rec = by_round.setdefault(
                    rnum,
                    {
                        "round_num": rnum,
                        "stage": "独立提案" if rnum == 1 else "平等互评",
                        "user_note_before": None,
                        "agy_text": None,
                        "codex_text": None,
                        "agy_done": False,
                        "codex_done": False,
                        "agy_error": None,
                        "codex_error": None,
                        "agy_note": "",
                        "codex_note": "",
                    },
                )
                rec["user_note_before"] = child.read_text(encoding="utf-8", errors="replace").strip()

        rounds = [by_round[k] for k in sorted(by_round.keys())]
        opus_file = target / "final_opus_review.md"
        opus_review = opus_file.read_text(encoding="utf-8", errors="replace").strip() if opus_file.is_file() else None
        summary_file = target / "council_summary.md"
        handoff_file = target / "HANDOFF.md"
        live_file = target / "live_transcript.md"
        meta = self._read_meta(target)
        sel_file = target / "selected_files.json"
        loaded_selected: Optional[list[str]] = None
        if sel_file.is_file():
            try:
                loaded_selected = json.loads(sel_file.read_text(encoding="utf-8", errors="replace"))
            except Exception:
                loaded_selected = None

        last_incomplete = bool(rounds and (not rounds[-1]["agy_done"] or not rounds[-1]["codex_done"]) and not opus_review)
        if opus_review:
            status = "opus_done"
        elif last_incomplete:
            status = "partial_error"
            for side in ("agy", "codex"):
                if not rounds[-1][f"{side}_done"]:
                    rounds[-1][f"{side}_error"] = "此侧尚未完成，可点击单独重试。"
        elif rounds:
            status = "awaiting_user"
        else:
            status = "stopped"
        can_continue = bool(rounds and not last_incomplete and not opus_review)
        run_ws = target.parent.parent if target.parent.name == "ai_council_runs" and target.parent.parent.is_dir() else None
        with self.lock:
            if run_ws is not None:
                self.workspace = run_ws
            self.session_id = target.name
            self.run_dir = target
            self.task = task
            self.display_title = str(meta.get("title") or "").strip() or None
            loaded_mode = str(meta.get("mode") or "").strip().lower()
            self.mode = loaded_mode if loaded_mode in ("dialog", "parallel") else "dialog"
            self.selected_files = loaded_selected
            self.rounds = rounds
            self.partial_round = None
            self.opus_review = opus_review
            self.summary_path = summary_file if summary_file.is_file() else None
            summary_docx_file = target / "council_summary.docx"
            if summary_file.is_file() and (
                not summary_docx_file.is_file()
                or summary_file.stat().st_mtime > summary_docx_file.stat().st_mtime
            ):
                try:
                    summary_docx_file = docx_export.write_summary_docx(summary_file, summary_docx_file)
                except Exception:
                    pass
            self.summary_docx_path = summary_docx_file if summary_docx_file.is_file() else None
            self.handoff_path = handoff_file if handoff_file.is_file() else None
            self.handoff_choice = None
            self.handoff_command = None
            self.live_path = live_file if live_file.is_file() else None
            self.status = status
            self.error = None
            self.retrying_side = None
            self.busy_started_at = None
            self.readonly_history = not can_continue
            self.created_at = target.name
            if not self.opus_model:
                self.opus_model = self.env.default_opus
        if run_ws is not None:
            save_last_workspace(run_ws)
        return self.get_state()

    def reset_new(self) -> dict[str, Any]:
        with self.lock:
            if self.status in ("running_round", "running_opus"):
                raise ValueError("当前还有讨论或终审正在运行，请先等本轮完成。")
            self.session_id = None
            self.status = "idle"
            self.task = ""
            self.display_title = None
            self.run_dir = None
            self.live_path = None
            self.summary_path = None
            self.summary_docx_path = None
            self.handoff_path = None
            self.handoff_choice = None
            self.handoff_command = None
            self.selected_files = None
            self.rounds = []
            self.partial_round = None
            self.opus_review = None
            self.error = None
            self.retrying_side = None
            self.busy_started_at = None
            self.readonly_history = False
            self.created_at = None
            self.cancel_token = None
        return self.get_state()

    def cancel_current(self) -> dict[str, Any]:
        with self.lock:
            token = self.cancel_token
            status = self.status
        if status not in ("running_round", "running_opus") or token is None:
            return self.get_state()
        token.cancel()
        return self.get_state()

    def start(
        self,
        task: str,
        workspace_str: Optional[str],
        opus_model: Optional[str],
        agy_model: Optional[str],
        codex_model: Optional[str],
        codex_effort: Optional[str] = None,
        selected_files: Optional[list[str]] = None,
        mode: Optional[str] = None,
    ) -> dict[str, Any]:
        task = (task or "").strip()
        if not task:
            raise ValueError("任务内容不能为空。")
        ws = Path(workspace_str).resolve() if workspace_str else self.workspace
        if not ws.is_dir():
            raise ValueError(f"工作目录不存在：{ws}")

        with self.lock:
            if self.status in ("running_round", "running_opus"):
                raise ValueError("已有任务正在运行中。")
            env = self.env
        if ws != self.workspace or not env.agy_bin or not env.codex_bin:
            env = detect_env(ws)
            with self.lock:
                self.env = env
                self.workspace = ws

        if not env.codex_bin:
            raise ValueError("未找到可用的 `codex` CLI。")
        if not env.agy_bin:
            raise ValueError("未找到可用的 `agy` CLI。")

        chosen_opus = (opus_model or "").strip() or env.default_opus
        if not chosen_opus or chosen_opus == "auto":
            chosen_opus = env.default_opus
        if not chosen_opus:
            raise ValueError("未检测到可用的 Claude Opus 模型，请先运行 `agy models` 确认。")

        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        run_dir = ws / "ai_council_runs" / stamp
        (run_dir / "prompts").mkdir(parents=True, exist_ok=True)
        (run_dir / "task.md").write_text(task + "\n", encoding="utf-8")
        save_last_workspace(ws)
        if selected_files is not None:
            (run_dir / "selected_files.json").write_text(
                json.dumps(selected_files, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
        chosen_mode = "dialog" if (mode or "").strip().lower() == "dialog" else "parallel"
        live_path = run_dir / "live_transcript.md"
        council.init_live_transcript(live_path, task, ws)
        self._write_meta(run_dir, {"mode": chosen_mode, "updated_at": now_str()})
        token = council.CancelToken()

        with self.lock:
            self.session_id = stamp
            self.workspace = ws
            self.task = task
            self.display_title = None
            self.run_dir = run_dir
            self.live_path = live_path
            self.summary_path = None
            self.summary_docx_path = None
            self.handoff_path = None
            self.handoff_choice = None
            self.handoff_command = None
            self.agy_model = (agy_model or "").strip() or None
            self.codex_model = (codex_model or "").strip() or None
            self.codex_effort = (codex_effort or "").strip() or None
            self.opus_model = chosen_opus
            self.mode = chosen_mode
            self.selected_files = selected_files
            self.rounds = []
            self.opus_review = None
            self.error = None
            self.retrying_side = None
            self.readonly_history = False
            self.created_at = now_str()
            self.status = "running_round"
            self.busy_started_at = time.time()
            self.cancel_token = token
            self.partial_round = {
                "round_num": 1,
                "stage": "沟通模式" if chosen_mode == "dialog" else "独立提案",
                "user_note_before": None,
                "agy_text": None,
                "codex_text": None,
                "agy_done": False,
                "codex_done": False,
                "agy_error": None,
                "codex_error": None,
                "agy_note": "",
                "codex_note": "",
            }

        t = threading.Thread(target=self._run_round_worker, args=(1, None, token), daemon=True)
        t.start()
        return self.get_state()

    def _apply_model_overrides_locked(
        self,
        agy_model: Optional[str] = None,
        codex_model: Optional[str] = None,
        codex_effort: Optional[str] = None,
        opus_model: Optional[str] = None,
    ) -> None:
        if agy_model and agy_model.strip():
            self.agy_model = agy_model.strip()
        if codex_model and codex_model.strip():
            self.codex_model = codex_model.strip()
        if codex_effort and codex_effort.strip():
            self.codex_effort = codex_effort.strip()
        if opus_model and opus_model.strip():
            self.opus_model = opus_model.strip()

    def next_round(
        self,
        user_note: Optional[str],
        agy_model: Optional[str] = None,
        codex_model: Optional[str] = None,
        codex_effort: Optional[str] = None,
        opus_model: Optional[str] = None,
        mode: Optional[str] = None,
        include_opus: bool = False,
    ) -> dict[str, Any]:
        note = (user_note or "").strip() or None
        token = council.CancelToken()
        prior_opus: Optional[str] = None
        with self.lock:
            if self.status not in ("awaiting_user", "opus_done"):
                raise ValueError("当前状态不能发起下一轮讨论（若有未完成的一侧，请先重试或交终审）。")
            if not self.rounds or not self.run_dir:
                raise ValueError("没有可继续的讨论记录。")
            was_opus_done = self.status == "opus_done"
            self._apply_model_overrides_locked(agy_model, codex_model, codex_effort, opus_model)
            if mode and mode.strip().lower() in ("dialog", "parallel"):
                self.mode = mode.strip().lower()
            cur_mode = self.mode
            run_dir = self.run_dir
            rnum = self.rounds[-1]["round_num"] + 1
            if was_opus_done and self.opus_review:
                prior_opus = self.opus_review.strip() if include_opus else None
                try:
                    bak = run_dir / f"opus_review_before_round{rnum}.md"
                    if not bak.is_file():
                        bak.write_text(self.opus_review.strip() + "\n", encoding="utf-8")
                except Exception:
                    pass
                self.opus_review = None
                self.summary_path = None
                self.summary_docx_path = None
                self.readonly_history = False
            self.status = "running_round"
            self.error = None
            self.retrying_side = None
            self.busy_started_at = time.time()
            self.cancel_token = token
            self.partial_round = {
                "round_num": rnum,
                "stage": "沟通模式" if cur_mode == "dialog" else "平等互评",
                "user_note_before": note,
                "agy_text": None,
                "codex_text": None,
                "agy_done": False,
                "codex_done": False,
                "agy_error": None,
                "codex_error": None,
                "agy_note": "",
                "codex_note": "",
            }
        try:
            meta = self._read_meta(run_dir)
            meta["mode"] = cur_mode
            meta["updated_at"] = now_str()
            self._write_meta(run_dir, meta)
        except Exception:
            pass
        t = threading.Thread(target=self._run_round_worker, args=(rnum, note, token, prior_opus), daemon=True)
        t.start()
        return self.get_state()

    def retry_side(
        self,
        side: str,
        agy_model: Optional[str] = None,
        codex_model: Optional[str] = None,
        codex_effort: Optional[str] = None,
    ) -> dict[str, Any]:
        if side not in ("agy", "codex"):
            raise ValueError("side 必须是 agy 或 codex。")
        token = council.CancelToken()
        with self.lock:
            if self.status not in ("partial_error", "error") or not self.rounds or not self.run_dir:
                raise ValueError("当前没有需要单边重试的轮次。")
            self._apply_model_overrides_locked(agy_model, codex_model, codex_effort, None)
            last = dict(self.rounds[-1])
            self.rounds = self.rounds[:-1]
            last[f"{side}_error"] = None
            last[f"{side}_done"] = False
            last[f"{side}_text"] = None
            self.partial_round = last
            self.status = "running_round"
            self.retrying_side = side
            self.error = None
            self.busy_started_at = time.time()
            self.cancel_token = token
        t = threading.Thread(target=self._retry_side_worker, args=(last["round_num"], side, token), daemon=True)
        t.start()
        return self.get_state()

    def run_opus_review(self, opus_model_override: Optional[str] = None) -> dict[str, Any]:
        token = council.CancelToken()
        with self.lock:
            if self.status not in ("awaiting_user", "partial_error", "error") or not self.rounds or not self.run_dir:
                raise ValueError("当前没有可供终审的讨论记录。")
            if opus_model_override and opus_model_override.strip():
                self.opus_model = opus_model_override.strip()
            if not self.opus_model:
                self.opus_model = self.env.default_opus
            if not self.opus_model:
                raise ValueError("未指定 Claude Opus 模型。")
            self.status = "running_opus"
            self.error = None
            self.retrying_side = None
            self.busy_started_at = time.time()
            self.cancel_token = token
        t = threading.Thread(target=self._run_opus_worker, args=(token,), daemon=True)
        t.start()
        return self.get_state()

    def stop_without_opus(self) -> dict[str, Any]:
        with self.lock:
            if self.status in ("running_round", "running_opus"):
                raise ValueError("当前正在等待模型回复，请先等本轮结束再退出。")
            self.status = "stopped"
            self.busy_started_at = None
        return self.get_state()

    def create_handoff(self, choice: str, user_note: str) -> dict[str, Any]:
        label_map = {
            "antigravity": "Antigravity",
            "codex": "Codex",
            "split": "拆分合作（由用户分别派发）",
        }
        if choice not in label_map:
            raise ValueError(f"不支持的执行方选项：{choice}")
        with self.lock:
            if not self.run_dir:
                raise ValueError("没有当前讨论记录。")
            run_dir = self.run_dir
            ws = self.workspace
            summary_path = self.summary_path or (run_dir / "council_summary.md")
            if not summary_path.is_file():
                summary_path = self.live_path or (run_dir / "task.md")
            env = self.env
            codex_model = self.codex_model

        handoff_path = council.write_handoff(run_dir, summary_path, label_map[choice], (user_note or "").strip())
        if choice == "antigravity":
            agy_cmd = env.agy_bin or "agy"
            cmd = f'cd "{ws}" ; & "{agy_cmd}"'
        elif choice == "codex":
            codex_cmd = env.codex_bin or "codex"
            model_part = f' -m "{codex_model}"' if codex_model else ""
            win_sb = ' -c windows.sandbox="unelevated"' if os.name == "nt" else ""
            cmd = (
                f'cd "{ws}" ; & "{codex_cmd}" exec --sandbox workspace-write '
                f'--skip-git-repo-check{win_sb} -C "{ws}"{model_part} '
                f'"请阅读 {handoff_path} 和 {summary_path}，按用户执行决议实施。"'
            )
        else:
            cmd = f'把交接单路径发给两边即可：{handoff_path}'

        with self.lock:
            self.handoff_path = handoff_path
            self.handoff_choice = label_map[choice]
            self.handoff_command = cmd
        return self.get_state()

    def _build_earlier_records(self) -> list[council.RoundRecord]:
        with self.lock:
            earlier_dicts = [dict(r) for r in self.rounds[:-1]]
        return [
            council.RoundRecord(
                round_num=r["round_num"],
                agy_text=r.get("agy_text") or "",
                codex_text=r.get("codex_text") or "",
                user_note_before=r.get("user_note_before"),
            )
            for r in earlier_dicts
        ]

    def _build_dialog_messages(
        self,
        rounds: list[dict[str, Any]],
        agy_label: str,
        codex_label: str,
        max_full_chars: int = 36000,
    ) -> list[tuple[str, str]]:
        # Keep the trailing complete rounds verbatim within budget so long sessions stay fast
        # without dropping the latest full agreed plan or any user interjection.
        raw_total = sum(len((r.get("agy_text") or "")) + len((r.get("codex_text") or "")) for r in rounds)
        cutoff = 0
        if raw_total > max_full_chars and len(rounds) > 2:
            tail_used = 0
            kept = 0
            cutoff = len(rounds)
            for idx in range(len(rounds) - 1, -1, -1):
                r = rounds[idx]
                r_len = len(r.get("agy_text") or "") + len(r.get("codex_text") or "")
                if kept < 2 or (tail_used + r_len <= max_full_chars):
                    tail_used += r_len
                    kept += 1
                    cutoff = idx
                else:
                    break
        msgs: list[tuple[str, str]] = []
        for idx, r in enumerate(rounds):
            un = (r.get("user_note_before") or "").strip()
            if un:
                msgs.append(("主持人（用户）", un))
            at = (r.get("agy_text") or "").strip()
            ct = (r.get("codex_text") or "").strip()
            if idx < cutoff:
                if at:
                    msgs.append((f"{agy_label}（第 {r.get('round_num', idx+1)} 轮节选）", council._excerpt_text(at, 850)))
                if ct:
                    msgs.append((f"{codex_label}（第 {r.get('round_num', idx+1)} 轮节选）", council._excerpt_text(ct, 850)))
            else:
                if at:
                    msgs.append((agy_label, at))
                if ct:
                    msgs.append((codex_label, ct))
        return msgs

    def _run_round_worker(
        self,
        rnum: int,
        user_note: Optional[str],
        token: council.CancelToken,
        prior_opus: Optional[str] = None,
    ) -> None:
        try:
            with self.lock:
                ws = self.workspace
                task = self.task
                run_dir = self.run_dir
                live_path = self.live_path
                agy_bin = self.env.agy_bin
                codex_bin = self.env.codex_bin
                agy_model = self.agy_model
                codex_model = self.codex_model
                codex_effort = self.codex_effort
                cur_mode = self.mode
                keep_codex = self.keep_codex_sessions
                selected_files = list(self.selected_files) if self.selected_files is not None else None
                prev = dict(self.rounds[-1]) if self.rounds else None
                prior_rounds = [dict(r) for r in self.rounds]
            assert run_dir and live_path and agy_bin and codex_bin
            earlier = self._build_earlier_records()

            prompts_dir = run_dir / "prompts"
            prompts_dir.mkdir(parents=True, exist_ok=True)
            stage = "沟通模式" if cur_mode == "dialog" else ("独立提案" if rnum == 1 else "平等互评")

            ctx_dir = run_dir / "context"
            bundle_path = run_dir / "context_bundle.md"
            ctx_markdown = ""
            if rnum == 1 or (not ctx_dir.is_dir() and selected_files != []):
                ctx_dir_opt, bundle_opt, ctx_markdown = doc_extract.build_workspace_context(
                    ws, run_dir, selected_files=selected_files
                )
                ctx_dir = ctx_dir_opt if ctx_dir_opt else ctx_dir
                bundle_path = bundle_opt if bundle_opt else bundle_path
            elif bundle_path.is_file() and rnum == 2 and not (run_dir / "prompts" / "round1_has_ctx.flag").exists():
                ctx_markdown = bundle_path.read_text(encoding="utf-8", errors="replace")

            agy_out_file = run_dir / f"round{rnum}_agy.md"
            codex_out_file = run_dir / f"round{rnum}_codex.md"
            agy_prompt_file = prompts_dir / f"round{rnum}_agy.md"
            codex_prompt_file = prompts_dir / f"round{rnum}_codex.md"

            if user_note:
                (run_dir / f"user_note_round{rnum}.md").write_text(user_note + "\n", encoding="utf-8")
                council.append_live_transcript(live_path, f"主持人（用户）在第 {rnum} 轮前的补充 / 追问", user_note)

            effective_note = user_note
            if prior_opus:
                opus_block = (
                    "### 上一轮终审意见（请重点围绕其中指出的未解决问题、共同盲区与待确认项继续敲定）\n"
                    f"{prior_opus.strip()}"
                )
                if user_note:
                    effective_note = f"{opus_block}\n\n### 主持人（用户）本轮补充 / 拍板条件\n{user_note.strip()}"
                else:
                    effective_note = opus_block
                council.append_live_transcript(live_path, f"带入上一轮终审意见进入第 {rnum} 轮继续讨论", prior_opus)

            if cur_mode == "dialog":
                agy_label = f"Antigravity（{agy_model or '默认模型'}）"
                codex_label = f"Codex（{codex_model or '默认模型'}）"
                msgs = self._build_dialog_messages(prior_rounds, agy_label, codex_label)

                # Step 1: Antigravity speaks first
                if not msgs:
                    agy_prompt = council.build_dialog_opening_prompt(task, agy_label, codex_label, ws, ctx_markdown)
                    if ctx_markdown:
                        (prompts_dir / "round1_has_ctx.flag").write_text("1", encoding="utf-8")
                else:
                    agy_prompt = council.build_dialog_reply_prompt(
                        task,
                        agy_label,
                        codex_label,
                        ws,
                        msgs,
                        user_note=effective_note,
                        context_dir=ctx_dir if ctx_dir.is_dir() else None,
                        context_section=ctx_markdown,
                    )
                agy_prompt_file.write_text(agy_prompt, encoding="utf-8")

                agy_ok = False
                agy_output = ""
                try:
                    res_a = council.invoke_agy(
                        agy_bin, agy_prompt_file, ws, agy_out_file, self.timeout, agy_model, None, token
                    )
                    agy_output = res_a.output
                    agy_ok = True
                    label_a = "Antigravity（ConPTY）" if res_a.used_conpty else "Antigravity"
                    council.append_live_transcript(live_path, f"第 {rnum} 轮（沟通模式）— {label_a}", res_a.output)
                    with self.lock:
                        if self.partial_round:
                            self.partial_round["agy_text"] = res_a.output
                            self.partial_round["agy_done"] = True
                            self.partial_round["agy_error"] = None
                            self.partial_round["agy_note"] = "ConPTY" if res_a.used_conpty else ""
                except Exception as exc_a:
                    with self.lock:
                        if self.partial_round:
                            self.partial_round["agy_done"] = False
                            self.partial_round["agy_error"] = str(exc_a)
                            self.partial_round["codex_done"] = False
                            self.partial_round["codex_error"] = "等待 Antigravity 发言完成后再回应（重试 Antigravity 后会自动接续回应）。"

                # Step 2: Codex reads Antigravity's brand-new turn and immediately replies
                if agy_ok and not token.is_cancelled():
                    msgs_for_codex = list(msgs)
                    if effective_note:
                        msgs_for_codex.append(("主持人 / 终审续议", effective_note))
                    msgs_for_codex.append((agy_label, agy_output))
                    codex_prompt = council.build_dialog_reply_prompt(
                        task,
                        codex_label,
                        agy_label,
                        ws,
                        msgs_for_codex,
                        user_note=None,
                        context_dir=ctx_dir if ctx_dir.is_dir() else None,
                        context_section=ctx_markdown,
                    )
                    codex_prompt_file.write_text(codex_prompt, encoding="utf-8")
                    try:
                        res_c = council.invoke_codex(
                            codex_bin, codex_prompt, ws, codex_out_file, self.timeout, codex_model, keep_codex, token, codex_effort
                        )
                        council.append_live_transcript(live_path, f"第 {rnum} 轮（沟通模式）— Codex", res_c.output)
                        with self.lock:
                            if self.partial_round:
                                self.partial_round["codex_text"] = res_c.output
                                self.partial_round["codex_done"] = True
                                self.partial_round["codex_error"] = None
                                self.partial_round["codex_note"] = ""
                    except Exception as exc_c:
                        with self.lock:
                            if self.partial_round:
                                self.partial_round["codex_done"] = False
                                self.partial_round["codex_error"] = str(exc_c)
                elif agy_ok and token.is_cancelled():
                    with self.lock:
                        if self.partial_round:
                            self.partial_round["codex_done"] = False
                            self.partial_round["codex_error"] = "已由用户手动停止。"
            else:
                if rnum == 1 or prev is None:
                    agy_prompt = council.build_round1_prompt(
                        task, f"Antigravity（{agy_model or '默认模型'}）", ws, ctx_markdown
                    )
                    codex_prompt = council.build_round1_prompt(
                        task, f"Codex（{codex_model or '默认模型'}）", ws, ctx_markdown
                    )
                    if ctx_markdown:
                        (prompts_dir / "round1_has_ctx.flag").write_text("1", encoding="utf-8")
                else:
                    agy_prompt = council.build_critique_prompt(
                        task,
                        rnum,
                        f"Antigravity（{agy_model or '默认模型'}）",
                        f"Codex（{codex_model or '默认模型'}）",
                        prev.get("agy_text") or "",
                        prev.get("codex_text") or "",
                        ws,
                        user_note=effective_note,
                        context_dir=ctx_dir if ctx_dir.is_dir() else None,
                        history=earlier,
                        run_dir=run_dir,
                    )
                    codex_prompt = council.build_critique_prompt(
                        task,
                        rnum,
                        f"Codex（{codex_model or '默认模型'}）",
                        f"Antigravity（{agy_model or '默认模型'}）",
                        prev.get("codex_text") or "",
                        prev.get("agy_text") or "",
                        ws,
                        user_note=effective_note,
                        context_dir=ctx_dir if ctx_dir.is_dir() else None,
                        history=earlier,
                        run_dir=run_dir,
                    )
                    # If Round 1 didn't have extracted context (e.g. continuing old CLI run 20261229_114543),
                    # attach the extracted digest directly into Round 2 so Codex catches up immediately!
                    if ctx_markdown:
                        agy_prompt += "\n\n" + ctx_markdown
                        codex_prompt += "\n\n" + ctx_markdown

                agy_prompt_file.write_text(agy_prompt, encoding="utf-8")
                codex_prompt_file.write_text(codex_prompt, encoding="utf-8")

                with ThreadPoolExecutor(max_workers=2) as pool:
                    futures = {
                        pool.submit(
                            council.invoke_agy,
                            agy_bin,
                            agy_prompt_file,
                            ws,
                            agy_out_file,
                            self.timeout,
                            agy_model,
                            None,
                            token,
                        ): "agy",
                        pool.submit(
                            council.invoke_codex,
                            codex_bin,
                            codex_prompt,
                            ws,
                            codex_out_file,
                            self.timeout,
                            codex_model,
                            keep_codex,
                            token,
                            codex_effort,
                        ): "codex",
                    }
                    for fut in as_completed(futures):
                        who = futures[fut]
                        try:
                            res = fut.result()
                            label = (
                                "Antigravity（ConPTY）"
                                if (who == "agy" and res.used_conpty)
                                else ("Antigravity" if who == "agy" else "Codex")
                            )
                            council.append_live_transcript(live_path, f"第 {rnum} 轮（{stage}）— {label}", res.output)
                            with self.lock:
                                if self.partial_round:
                                    self.partial_round[f"{who}_text"] = res.output
                                    self.partial_round[f"{who}_done"] = True
                                    self.partial_round[f"{who}_error"] = None
                                    self.partial_round[f"{who}_note"] = "ConPTY" if res.used_conpty else ""
                        except Exception as side_exc:
                            with self.lock:
                                if self.partial_round:
                                    self.partial_round[f"{who}_done"] = False
                                    self.partial_round[f"{who}_error"] = str(side_exc)

            with self.lock:
                pr = dict(self.partial_round) if self.partial_round else None
                self.partial_round = None
                self.cancel_token = None
                self.busy_started_at = None
                self.retrying_side = None
                if pr:
                    self.rounds.append(pr)
                    both_ok = bool(pr.get("agy_done") and pr.get("codex_done"))
                    self.status = "awaiting_user" if both_ok else "partial_error"
                    self.error = None
                else:
                    self.status = "error"
                    self.error = "本轮未产生有效记录。"
        except Exception as exc:
            with self.lock:
                self.status = "error"
                self.error = str(exc)
                self.busy_started_at = None
                self.cancel_token = None
                self.retrying_side = None

    def _retry_side_worker(self, rnum: int, side: str, token: council.CancelToken) -> None:
        try:
            with self.lock:
                ws = self.workspace
                run_dir = self.run_dir
                live_path = self.live_path
                agy_bin = self.env.agy_bin
                codex_bin = self.env.codex_bin
                agy_model = self.agy_model
                codex_model = self.codex_model
                codex_effort = self.codex_effort
                keep_codex = self.keep_codex_sessions
            assert run_dir and live_path
            prompt_file = run_dir / "prompts" / f"round{rnum}_{side}.md"
            if not prompt_file.is_file():
                raise ValueError(f"找不到该侧保存的 prompt：{prompt_file}")
            out_file = run_dir / f"round{rnum}_{side}.md"
            stage = "独立提案" if rnum == 1 else "平等互评"

            if side == "agy":
                assert agy_bin
                res = council.invoke_agy(agy_bin, prompt_file, ws, out_file, self.timeout, agy_model, None, token)
                label = "Antigravity（ConPTY · 重试）" if res.used_conpty else "Antigravity（重试）"
            else:
                assert codex_bin
                prompt_text = prompt_file.read_text(encoding="utf-8", errors="replace")
                res = council.invoke_codex(codex_bin, prompt_text, ws, out_file, self.timeout, codex_model, keep_codex, token, codex_effort)
                label = "Codex（重试）"

            council.append_live_transcript(live_path, f"第 {rnum} 轮（{stage}）— {label}", res.output)
            chain_codex = False
            with self.lock:
                pr = dict(self.partial_round) if self.partial_round else None
                cur_mode = self.mode
                task = self.task
                prior_rounds = [dict(r) for r in self.rounds]
                if pr:
                    pr[f"{side}_text"] = res.output
                    pr[f"{side}_done"] = True
                    pr[f"{side}_error"] = None
                    pr[f"{side}_note"] = "ConPTY" if res.used_conpty else ""
                    if cur_mode == "dialog" and side == "agy" and not pr.get("codex_done") and codex_bin and not token.is_cancelled():
                        pr["codex_error"] = None
                        self.partial_round = pr
                        self.retrying_side = "codex"
                        chain_codex = True
                    else:
                        self.rounds.append(pr)
                        both_ok = bool(pr.get("agy_done") and pr.get("codex_done"))
                        self.status = "awaiting_user" if both_ok else "partial_error"
                if not chain_codex:
                    self.partial_round = None
                    self.retrying_side = None
                    self.cancel_token = None
                    self.busy_started_at = None

            if chain_codex and pr is not None:
                try:
                    agy_label = f"Antigravity（{agy_model or '默认模型'}）"
                    codex_label = f"Codex（{codex_model or '默认模型'}）"
                    msgs = self._build_dialog_messages(prior_rounds, agy_label, codex_label)
                    un = (pr.get("user_note_before") or "").strip()
                    if un:
                        msgs.append(("主持人（用户）", un))
                    msgs.append((agy_label, res.output))
                    ctx_dir = run_dir / "context"
                    bundle_path = run_dir / "context_bundle.md"
                    ctx_md = bundle_path.read_text(encoding="utf-8", errors="replace") if (rnum == 1 and bundle_path.is_file()) else ""
                    c_prompt = council.build_dialog_reply_prompt(
                        task,
                        codex_label,
                        agy_label,
                        ws,
                        msgs,
                        user_note=None,
                        context_dir=ctx_dir if ctx_dir.is_dir() else None,
                        context_section=ctx_md,
                    )
                    (run_dir / "prompts" / f"round{rnum}_codex.md").write_text(c_prompt, encoding="utf-8")
                    res_c = council.invoke_codex(
                        codex_bin, c_prompt, ws, run_dir / f"round{rnum}_codex.md", self.timeout, codex_model, keep_codex, token, codex_effort
                    )
                    council.append_live_transcript(live_path, f"第 {rnum} 轮（沟通模式）— Codex", res_c.output)
                    with self.lock:
                        pr["codex_text"] = res_c.output
                        pr["codex_done"] = True
                        pr["codex_error"] = None
                        pr["codex_note"] = ""
                        self.rounds.append(pr)
                        self.partial_round = None
                        self.retrying_side = None
                        self.cancel_token = None
                        self.busy_started_at = None
                        self.status = "awaiting_user"
                except Exception as exc_c:
                    with self.lock:
                        pr["codex_done"] = False
                        pr["codex_error"] = str(exc_c)
                        self.rounds.append(pr)
                        self.partial_round = None
                        self.retrying_side = None
                        self.cancel_token = None
                        self.busy_started_at = None
                        self.status = "partial_error"
        except Exception as exc:
            with self.lock:
                pr = dict(self.partial_round) if self.partial_round else None
                if pr:
                    pr[f"{side}_done"] = False
                    pr[f"{side}_error"] = str(exc)
                    self.rounds.append(pr)
                self.partial_round = None
                self.retrying_side = None
                self.cancel_token = None
                self.busy_started_at = None
                self.status = "partial_error"

    def _run_opus_worker(self, token: council.CancelToken) -> None:
        try:
            with self.lock:
                ws = self.workspace
                task = self.task
                run_dir = self.run_dir
                live_path = self.live_path
                agy_bin = self.env.agy_bin
                opus_model = self.opus_model
                agy_model = self.agy_model
                codex_model = self.codex_model
                records = [
                    council.RoundRecord(
                        round_num=r["round_num"],
                        agy_text=r["agy_text"] or "（本轮未完成）",
                        codex_text=r["codex_text"] or "（本轮未完成）",
                        user_note_before=r.get("user_note_before"),
                    )
                    for r in self.rounds
                ]
            assert run_dir and live_path and agy_bin and opus_model

            opus_prompt = council.build_opus_review_prompt(task, records, ws)
            opus_prompt_file = run_dir / "prompts" / "final_opus_review.md"
            opus_prompt_file.parent.mkdir(parents=True, exist_ok=True)
            opus_prompt_file.write_text(opus_prompt, encoding="utf-8")
            opus_out_file = run_dir / "final_opus_review.md"

            opus_res = council.invoke_agy(
                agy_bin,
                opus_prompt_file,
                ws,
                opus_out_file,
                self.timeout,
                opus_model,
                "high",
                token,
            )
            council.append_live_transcript(live_path, f"Claude Opus 终审收尾（{opus_model}）", opus_res.output)

            merged_plan_text: Optional[str] = None
            if not token.is_cancelled():
                try:
                    merge_prompt = council.build_merged_plan_prompt(task, records, opus_res.output, ws)
                    merge_prompt_file = run_dir / "prompts" / "final_merged_plan.md"
                    merge_prompt_file.write_text(merge_prompt, encoding="utf-8")
                    merge_out_file = run_dir / "final_merged_plan.md"
                    merge_res = council.invoke_agy(
                        agy_bin,
                        merge_prompt_file,
                        ws,
                        merge_out_file,
                        self.timeout,
                        opus_model,
                        "high",
                        token,
                    )
                    merged_plan_text = merge_res.output.strip() or None
                except council.CouncilCancelled:
                    raise
                except Exception as merge_exc:
                    print(f"[WARN] 整合最终方案失败，回退精简汇编：{merge_exc}", flush=True)

            if merged_plan_text:
                summary_text = council.render_merged_summary(
                    task=task,
                    workspace=ws,
                    run_dir=run_dir,
                    agy_model=agy_model,
                    codex_model=codex_model,
                    opus_model=opus_model,
                    total_rounds=len(records),
                    merged_plan=merged_plan_text,
                )
            else:
                summary_text = council.render_summary(
                    task=task,
                    workspace=ws,
                    run_dir=run_dir,
                    agy_model=agy_model,
                    codex_model=codex_model,
                    opus_model=opus_model,
                    opus_effort="auto-tier" if re.search(r"-(low|medium|high|xhigh|max)$", opus_model, re.I) else "high",
                    transcripts=records,
                    opus_review=opus_res.output,
                )
            summary_path = run_dir / "council_summary.md"
            summary_path.write_text(summary_text, encoding="utf-8")
            summary_docx_path: Optional[Path] = None
            try:
                summary_docx_path = docx_export.write_summary_docx(summary_path, run_dir / "council_summary.docx")
            except Exception as docx_exc:
                print(f"[WARN] 生成 Word 报告失败：{docx_exc}", flush=True)

            with self.lock:
                self.opus_review = opus_res.output
                self.summary_path = summary_path
                self.summary_docx_path = summary_docx_path
                self.status = "opus_done"
                self.cancel_token = None
                self.busy_started_at = None
        except council.CouncilCancelled:
            with self.lock:
                last = self.rounds[-1] if self.rounds else None
                incomplete = bool(last and (not last.get("agy_done") or not last.get("codex_done")))
                self.status = "partial_error" if incomplete else "awaiting_user"
                self.error = "已停止 Claude 终审，所有讨论记录均保留。"
                self.cancel_token = None
                self.busy_started_at = None
        except Exception as exc:
            with self.lock:
                self.status = "error"
                self.error = str(exc)
                self.cancel_token = None
                self.busy_started_at = None


def make_handler(manager: CouncilSessionManager, server_ref: Optional[dict[str, Any]] = None):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, fmt: str, *args: Any) -> None:
            # Keep terminal quiet except startup notice.
            return

        def _is_local_origin(self) -> bool:
            origin = self.headers.get("Origin")
            if not origin:
                return True
            parsed = urlparse(origin)
            return parsed.hostname in ("127.0.0.1", "localhost", "::1")

        def _send_json(self, code: int, payload: Any) -> None:
            raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(raw)

        def _read_json(self) -> dict[str, Any]:
            length = int(self.headers.get("Content-Length") or "0")
            if length <= 0:
                return {}
            raw = self.rfile.read(length).decode("utf-8", errors="replace")
            return json.loads(raw) if raw.strip() else {}

        def do_GET(self) -> None:
            parsed = urlparse(self.path)
            path = parsed.path

            if path == "/" or path == "/index.html":
                html_path = STATIC_DIR / "index.html"
                if not html_path.is_file():
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "static/index.html missing"})
                    return
                raw = html_path.read_bytes()
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(raw)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(raw)
                return

            if path == "/api/ping":
                srv_port = server_ref.get("port") if server_ref else None
                self._send_json(HTTPStatus.OK, {"app": "ai_council", "pid": os.getpid(), "port": srv_port})
                return

            if path == "/api/state":
                self._send_json(HTTPStatus.OK, manager.get_state())
                return

            if path == "/api/runs":
                qs = parse_qs(parsed.query)
                ws = qs.get("workspace", [None])[0]
                self._send_json(HTTPStatus.OK, manager.list_runs_payload(ws))
                return

            if path == "/api/files":
                qs = parse_qs(parsed.query)
                ws = qs.get("workspace", [None])[0]
                try:
                    self._send_json(HTTPStatus.OK, manager.list_files(ws))
                except ValueError as exc:
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return

            if path == "/api/export":
                qs = parse_qs(parsed.query)
                rd = qs.get("run_dir", [""])[0]
                try:
                    filename, data = manager.export_run_markdown(rd)
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", "text/markdown; charset=utf-8")
                    self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(filename)}")
                    self.send_header("Content-Length", str(len(data)))
                    self.send_header("Cache-Control", "no-store")
                    self.end_headers()
                    self.wfile.write(data)
                except ValueError as exc:
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"error": "not found"})

        def do_POST(self) -> None:
            if not self._is_local_origin():
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "forbidden origin"})
                return

            parsed = urlparse(self.path)
            path = parsed.path
            try:
                body = self._read_json()
                if path == "/api/env/refresh":
                    env = manager.refresh_env(body.get("workspace"))
                    self._send_json(HTTPStatus.OK, {"env": env, "state": manager.get_state()})
                    return
                if path == "/api/pick_directory":
                    chosen, busy = pick_directory(body.get("initial_dir"))
                    if busy:
                        self._send_json(HTTPStatus.OK, {"path": None, "cancelled": True, "busy": True})
                        return
                    if chosen is None:
                        self._send_json(HTTPStatus.OK, {"path": None, "cancelled": True, "busy": False})
                        return
                    manager.set_workspace(chosen)
                    self._send_json(HTTPStatus.OK, {"path": str(chosen), "cancelled": False, "busy": False})
                    return
                if path == "/api/new":
                    self._send_json(HTTPStatus.OK, manager.reset_new())
                    return
                if path == "/api/start":
                    state = manager.start(
                        task=body.get("task", ""),
                        workspace_str=body.get("workspace"),
                        opus_model=body.get("opus_model"),
                        agy_model=body.get("agy_model"),
                        codex_model=body.get("codex_model"),
                        codex_effort=body.get("codex_effort"),
                        selected_files=body.get("selected_files"),
                        mode=body.get("mode"),
                    )
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/next":
                    state = manager.next_round(
                        body.get("user_note"),
                        agy_model=body.get("agy_model"),
                        codex_model=body.get("codex_model"),
                        codex_effort=body.get("codex_effort"),
                        opus_model=body.get("opus_model"),
                        mode=body.get("mode"),
                        include_opus=bool(body.get("include_opus")),
                    )
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/cancel":
                    state = manager.cancel_current()
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/retry_side":
                    state = manager.retry_side(
                        body.get("side", ""),
                        agy_model=body.get("agy_model"),
                        codex_model=body.get("codex_model"),
                        codex_effort=body.get("codex_effort"),
                    )
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/opus":
                    state = manager.run_opus_review(body.get("opus_model"))
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/stop":
                    state = manager.stop_without_opus()
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/load":
                    state = manager.load_run(body.get("run_dir", ""))
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/workspace":
                    raw_ws = str(body.get("workspace") or "").strip()
                    if not raw_ws:
                        raise ValueError("缺少目录路径。")
                    target_ws = Path(raw_ws).resolve()
                    if not target_ws.is_dir():
                        raise ValueError(f"目录不存在：{target_ws}")
                    with manager.lock:
                        if manager.status in ("running_round", "running_opus"):
                            raise ValueError("当前还有讨论或终审正在运行，请先等本轮完成后再切换目录。")
                        manager.workspace = target_ws
                    save_last_workspace(target_ws)
                    payload = manager.list_runs_payload(str(target_ws))
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "workspace": str(target_ws),
                            "files": doc_extract.list_workspace_files(target_ws),
                            "runs": payload["runs"],
                            "workspaces": payload["workspaces"],
                            "state": manager.get_state(),
                        },
                    )
                    return
                if path == "/api/run/rename":
                    state = manager.rename_run(body.get("run_dir", ""), body.get("title", ""))
                    payload = manager.list_runs_payload()
                    self._send_json(HTTPStatus.OK, {"state": state, "runs": payload["runs"], "workspaces": payload["workspaces"]})
                    return
                if path == "/api/run/delete":
                    state = manager.delete_run(body.get("run_dir", ""))
                    payload = manager.list_runs_payload()
                    self._send_json(HTTPStatus.OK, {"state": state, "runs": payload["runs"], "workspaces": payload["workspaces"]})
                    return
                if path == "/api/open_file":
                    raw_path = str(body.get("path") or "").strip()
                    raw_run_dir = str(body.get("run_dir") or "").strip()
                    target: Optional[Path] = None
                    if raw_path:
                        target = Path(raw_path).resolve()
                    elif raw_run_dir:
                        target = (Path(raw_run_dir).resolve() / "council_summary.docx")
                    if target is None:
                        raise ValueError("缺少要打开的文件路径。")
                    if "ai_council_runs" not in {p.name for p in target.parents}:
                        raise ValueError("出于安全限制，仅允许打开 ai_council_runs 目录内的报告文件。")
                    if target.suffix.lower() not in (".docx", ".md", ".txt"):
                        raise ValueError("仅允许打开 .docx / .md / .txt 文件。")
                    if target.name.lower() == "council_summary.docx":
                        md_fallback = target.with_suffix(".md")
                        if md_fallback.is_file() and (
                            not target.is_file()
                            or md_fallback.stat().st_mtime > target.stat().st_mtime
                        ):
                            target = docx_export.write_summary_docx(md_fallback, target)
                    if not target.is_file():
                        raise ValueError(f"文件不存在：{target}")
                    if os.name == "nt":
                        os.startfile(str(target))  # type: ignore[attr-defined]
                    elif sys.platform == "darwin":
                        subprocess.Popen(["open", str(target)])
                    else:
                        subprocess.Popen(["xdg-open", str(target)])
                    self._send_json(HTTPStatus.OK, {"ok": True, "path": str(target)})
                    return
                if path == "/api/handoff":
                    state = manager.create_handoff(body.get("choice", ""), body.get("user_note", ""))
                    self._send_json(HTTPStatus.OK, state)
                    return
                if path == "/api/shutdown":
                    force = bool(body.get("force"))
                    with manager.lock:
                        busy = manager.status in ("running_round", "running_opus")
                    if busy and not force:
                        self._send_json(HTTPStatus.CONFLICT, {"error": "当前仍有讨论在运行", "busy": True})
                        return
                    if busy:
                        try:
                            manager.cancel_current()
                        except Exception:
                            pass
                    srv = server_ref.get("server") if server_ref else None
                    close_cb = server_ref.get("close_window") if server_ref else None
                    self._send_json(HTTPStatus.OK, {"ok": True, "stopping": bool(srv or close_cb), "native": bool(close_cb)})
                    if close_cb is not None:
                        t = threading.Timer(0.18, close_cb)
                        t.daemon = True
                        t.start()
                    elif srv is not None:
                        t = threading.Timer(0.25, srv.shutdown)
                        t.daemon = True
                        t.start()
                    return
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "not found"})
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

    return Handler


def find_free_server(host: str, preferred_port: int, handler_cls) -> ThreadingHTTPServer:
    for port in range(preferred_port, preferred_port + 20):
        try:
            return ThreadingHTTPServer((host, port), handler_cls)
        except OSError:
            continue
    return ThreadingHTTPServer((host, 0), handler_cls)


def _open_ui_window(url: str) -> None:
    """Open the Web UI in a dedicated Edge/Chrome --app window so `window.close()` works cleanly."""
    if os.name == "nt":
        candidates = [
            Path(os.environ.get("ProgramFiles(x86)", "")) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
            Path(os.environ.get("ProgramFiles", "")) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
            Path(os.environ.get("ProgramFiles", "")) / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path(os.environ.get("LOCALAPPDATA", "")) / "Google" / "Chrome" / "Application" / "chrome.exe",
        ]
        for exe in candidates:
            if exe.is_file():
                try:
                    subprocess.Popen(
                        [str(exe), f"--app={url}"],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        close_fds=True,
                    )
                    return
                except Exception:
                    continue
    webbrowser.open(url)


def main() -> int:
    _configure_windowless_io()
    parser = argparse.ArgumentParser(description="Roundtable 本地网页界面（兼容浏览器与 VS Code Simple Browser）")
    parser.add_argument("--workspace", default=str(default_workspace()), help="默认项目目录")
    parser.add_argument("--port", type=int, default=8765, help="本地端口（默认 8765，占用会自动顺延）")
    parser.add_argument("--timeout", type=int, default=600, help="单次模型调用超时秒数（默认 600）")
    parser.add_argument("--no-browser", action="store_true", help="启动时不自动打开浏览器")
    args = parser.parse_args()

    existing_url = _probe_existing_server(args.port)
    if existing_url:
        print(f"检测到 Roundtable 已在运行，直接打开：{existing_url}", flush=True)
        if not args.no_browser:
            _open_ui_window(existing_url)
        return 0

    ws = Path(args.workspace).resolve()
    if not ws.is_dir():
        print(f"错误：工作目录不存在：{ws}", file=sys.stderr)
        return 2

    server_ref: dict[str, Any] = {}
    manager = CouncilSessionManager(ws, timeout=args.timeout)
    server = find_free_server("127.0.0.1", args.port, make_handler(manager, server_ref))
    actual_port = server.server_address[1]
    server_ref["server"] = server
    server_ref["port"] = actual_port
    url = f"http://127.0.0.1:{actual_port}/"
    _write_state_file(actual_port, url)

    print("=" * 60)
    print(f"Roundtable 界面已启动：{url}")
    print(f"默认工作目录：{ws}")
    print(f"Codex ：{manager.env.codex_bin or '未找到'}")
    print(f"agy   ：{manager.env.agy_bin or '未找到'}")
    print(f"终审  ：{manager.env.default_opus or '未检测到'}")
    print("在 VS Code 里使用：按 Ctrl+Shift+P -> 输入 Simple Browser: Show -> 粘贴上面网址")
    print("关闭服务：在网页左下角点退出按钮，或在本窗口按 Ctrl+C")
    print("=" * 60, flush=True)

    if not args.no_browser:
        threading.Timer(0.6, lambda: _open_ui_window(url)).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n已关闭 Roundtable 界面。")
    finally:
        server.server_close()
        _remove_state_file_if_owned()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
