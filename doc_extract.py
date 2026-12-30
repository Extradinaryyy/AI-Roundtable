#!/usr/bin/env python3
"""Zero-dependency extractor for workspace documents (.docx, .pptx, .xlsx, .md, .txt, etc.)
with optional PDF text extraction (prefers PyMuPDF, falls back to pypdf/pdfplumber/pdftotext).

Uses only Python stdlib (zipfile + xml.etree.ElementTree) for Office/text files so
Codex and Antigravity can read the exact same text context even when optional libraries
are not installed.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from typing import Optional
import xml.etree.ElementTree as ET
import zipfile

TEXT_EXTS = {".md", ".txt", ".csv", ".tsv", ".py", ".json", ".yaml", ".yml", ".srt"}
OFFICE_EXTS = {".docx", ".pptx", ".xlsx"}
PDF_EXTS = {".pdf"}
SUPPORTED_EXTS = TEXT_EXTS | OFFICE_EXTS | PDF_EXTS

_OCR_CACHE_DIR = Path(__file__).resolve().parent / ".ocr_cache"
_OCR_CACHE_VER = "winocr_v1_rgb2600"

_WIN_OCR_PS1 = r"""
param([string]$ManifestPath, [string]$OutPath)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.StorageFile, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.IRandomAccessStream, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}

$engine = $null
foreach ($tag in @('zh-Hans-CN', 'zh-Hans', 'zh-CN', 'en-US')) {
    try {
        $lang = New-Object Windows.Globalization.Language($tag)
        if ([Windows.Media.Ocr.OcrEngine]::IsLanguageSupported($lang)) {
            $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
            if ($null -ne $engine) { break }
        }
    } catch {}
}
if ($null -eq $engine) {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}
if ($null -eq $engine) {
    throw "No Windows OCR recognizer language is installed."
}

$rawItems = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ($rawItems -is [System.Array]) { $items = $rawItems } else { $items = @($rawItems) }
$results = @()
foreach ($it in $items) {
    $stream = $null
    $bitmap = $null
    try {
        $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync([string]$it.path)) ([Windows.Storage.StorageFile])
        $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $ocr = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $lines = @()
        foreach ($ln in $ocr.Lines) {
            if ($ln.Text) { $lines += $ln.Text }
        }
        $results += [PSCustomObject]@{ page = [int]$it.page; text = ($lines -join "`n") }
    } finally {
        if ($null -ne $bitmap) { $bitmap.Dispose() }
        if ($null -ne $stream) { $stream.Dispose() }
    }
}
$json = ConvertTo-Json -InputObject @($results) -Depth 4
[System.IO.File]::WriteAllText($OutPath, $json, [System.Text.UTF8Encoding]::new($false))
"""

SKIP_DIRS = {
    "ai_council",
    "ai_council_runs",
    ".git",
    ".venv",
    "venv",
    "node_modules",
    "__pycache__",
    ".pytest_cache",
}


@dataclass
class ExtractedDoc:
    rel_path: str
    full_path: Path
    kind: str
    text: str
    char_count: int
    note: str = ""


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _read_text_auto(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _extract_docx(path: Path) -> str:
    parts: list[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return ""
        root = ET.fromstring(zf.read("word/document.xml"))

    body = next((el for el in root.iter() if _local(el.tag) == "body"), root)

    def para_text(p_el: ET.Element) -> str:
        buf: list[str] = []
        for node in p_el.iter():
            ln = _local(node.tag)
            if ln == "t" and node.text:
                buf.append(node.text)
            elif ln == "tab":
                buf.append("\t")
            elif ln in ("br", "cr"):
                buf.append("\n")
        return "".join(buf).strip()

    for child in body:
        ln = _local(child.tag)
        if ln == "p":
            txt = para_text(child)
            if not txt:
                continue
            style = ""
            ppr = next((c for c in child if _local(c.tag) == "pPr"), None)
            if ppr is not None:
                ps = next((c for c in ppr if _local(c.tag) == "pStyle"), None)
                if ps is not None:
                    for k, v in ps.attrib.items():
                        if _local(k) == "val":
                            style = v
                            break
            m = re.match(r"Heading(\d)", style, re.IGNORECASE)
            if m:
                level = min(int(m.group(1)), 4)
                parts.append(f"{'#' * level} {txt}")
            else:
                parts.append(txt)
        elif ln == "tbl":
            rows: list[list[str]] = []
            for tr in child:
                if _local(tr.tag) != "tr":
                    continue
                cells: list[str] = []
                for tc in tr:
                    if _local(tc.tag) != "tc":
                        continue
                    cell_lines = [para_text(p) for p in tc if _local(p.tag) == "p"]
                    cell_txt = " / ".join(x for x in cell_lines if x).replace("|", "\\|").replace("\n", " ")
                    cells.append(cell_txt)
                if any(cells):
                    rows.append(cells)
            if rows:
                col_n = max(len(r) for r in rows)
                norm = [r + [""] * (col_n - len(r)) for r in rows]
                parts.append("| " + " | ".join(norm[0]) + " |")
                parts.append("| " + " | ".join(["---"] * col_n) + " |")
                for r in norm[1:]:
                    parts.append("| " + " | ".join(r) + " |")

    return "\n\n".join(parts)


def _extract_pptx(path: Path) -> str:
    slides_out: list[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = [
            n
            for n in zf.namelist()
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)
        ]
        names.sort(key=lambda n: int(re.search(r"slide(\d+)\.xml", n).group(1)))

        for name in names:
            snum = int(re.search(r"slide(\d+)\.xml", name).group(1))
            root = ET.fromstring(zf.read(name))
            lines: list[str] = []
            for el in root.iter():
                if _local(el.tag) == "p":
                    texts = [t.text for t in el.iter() if _local(t.tag) == "t" and t.text]
                    line = "".join(texts).strip()
                    if line:
                        lines.append(line)
            if lines:
                slides_out.append(f"### Slide {snum}\n" + "\n".join(lines))
    return "\n\n".join(slides_out)


def _col_to_idx(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(idx - 1, 0)


def _extract_xlsx(path: Path, max_rows_per_sheet: int = 250) -> str:
    out: list[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root:
                if _local(si.tag) != "si":
                    continue
                txt = "".join(t.text or "" for t in si.iter() if _local(t.tag) == "t")
                shared.append(txt)

        # Map sheet names to worksheet XML paths.
        sheet_entries: list[tuple[str, str]] = []
        if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rid_to_target: dict[str, str] = {}
            for rel in rels_root:
                if _local(rel.tag) != "Relationship":
                    continue
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                if target and not target.startswith("xl/"):
                    target = f"xl/{target}"
                if rid and target:
                    rid_to_target[rid] = target
            for sh in wb_root.iter():
                if _local(sh.tag) != "sheet":
                    continue
                sname = sh.attrib.get("name", "Sheet")
                rid = ""
                for k, v in sh.attrib.items():
                    if _local(k) == "id":
                        rid = v
                        break
                target = rid_to_target.get(rid, "")
                if target in names:
                    sheet_entries.append((sname, target))

        if not sheet_entries:
            fallback = sorted(n for n in names if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
            sheet_entries = [(Path(n).stem, n) for n in fallback]

        for sname, spath in sheet_entries:
            root = ET.fromstring(zf.read(spath))
            rows_txt: list[str] = []
            truncated = False
            for row_el in root.iter():
                if _local(row_el.tag) != "row":
                    continue
                if len(rows_txt) >= max_rows_per_sheet:
                    truncated = True
                    break
                row_cells: dict[int, str] = {}
                max_col = -1
                for c_el in row_el:
                    if _local(c_el.tag) != "c":
                        continue
                    ref = c_el.attrib.get("r", "")
                    cidx = _col_to_idx(ref) if ref else (max_col + 1)
                    ctype = c_el.attrib.get("t", "")
                    val = ""
                    if ctype == "s":
                        v_el = next((x for x in c_el if _local(x.tag) == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            try:
                                val = shared[int(v_el.text)]
                            except (ValueError, IndexError):
                                val = v_el.text
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c_el.iter() if _local(t.tag) == "t")
                    else:
                        v_el = next((x for x in c_el if _local(x.tag) == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            val = v_el.text
                    val = val.replace("\r", " ").replace("\n", " ").replace("\t", " ").strip()
                    if val:
                        row_cells[cidx] = val
                        if cidx > max_col:
                            max_col = cidx
                if row_cells:
                    line = "\t".join(row_cells.get(i, "") for i in range(max_col + 1))
                    rows_txt.append(line)
            if rows_txt:
                body = "\n".join(rows_txt)
                if truncated:
                    body += f"\n...（此工作表超过 {max_rows_per_sheet} 行，后续行已省略）"
                out.append(f"### 工作表：{sname}\n```tsv\n{body}\n```")

    return "\n\n".join(out)


def _clean_pdf_page_text(raw: str) -> str:
    txt = str(raw or "").replace("\r\n", "\n").replace("\r", "\n").replace("\u00ad", "")
    lines = [ln.rstrip() for ln in txt.split("\n")]
    cleaned = "\n".join(lines)
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    return cleaned.strip()


def _clean_ocr_line(raw: str) -> str:
    """Collapse spurious inter-character spaces produced by Windows Chinese OCR."""
    s = str(raw or "").strip()
    if not s:
        return ""
    cjk = r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]"
    s = re.sub(rf"(?<={cjk})\s+(?={cjk})", "", s)
    s = re.sub(rf"(?<={cjk})\s+(?=[0-9A-Za-z（《「【“‘])", "", s)
    s = re.sub(rf"(?<=[0-9A-Za-z）》」】”’])\s+(?={cjk})", "", s)
    # Collapse isolated spaced digits like "2 0 2 6年" -> "2026年" without merging multi-digit columns like "12 34".
    s = re.sub(r"(?<!\d)\d(?:\s+\d)+(?!\d)", lambda m: re.sub(r"\s+", "", m.group(0)), s)
    s = re.sub(r"([（《「【“‘])\s+", r"\1", s)
    s = re.sub(r"\s+([）》」】”’，。；：！？、％%])", r"\1", s)
    return re.sub(r"[ \t]{2,}", " ", s).strip()


def _pdf_cache_path(path: Path, max_pages: int) -> Path:
    st = path.stat()
    h = hashlib.sha256()
    h.update(f"{_OCR_CACHE_VER}|{st.st_size}|{st.st_mtime_ns}|{max_pages}".encode("utf-8"))
    with path.open("rb") as fh:
        h.update(fh.read(65536))
        if st.st_size > 65536:
            fh.seek(max(0, st.st_size - 65536))
            h.update(fh.read(65536))
    return _OCR_CACHE_DIR / f"{h.hexdigest()[:24]}.txt"


def _win_ocr_pdf_pages(doc, page_indices: list[int], *, batch_size: int = 24) -> dict[int, str]:
    """Render selected PyMuPDF pages to temp PNGs and run offline Windows OCR in silent batches."""
    if os.name != "nt" or not page_indices:
        return {}
    ps_bin = shutil.which("powershell.exe") or shutil.which("powershell")
    if not ps_bin:
        return {}

    results: dict[int, str] = {}
    kwargs: dict[str, object] = {
        "capture_output": True,
        "text": True,
        "encoding": "utf-8",
        "errors": "replace",
    }
    if hasattr(subprocess, "CREATE_NO_WINDOW"):
        kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW  # type: ignore[attr-defined]

    with tempfile.TemporaryDirectory(prefix="aic_ocr_") as td:
        tmp = Path(td)
        ps_path = tmp / "run_ocr.ps1"
        ps_path.write_text(_WIN_OCR_PS1, encoding="utf-8-sig")

        import pymupdf as _pm  # type: ignore[import-not-found]

        for start in range(0, len(page_indices), batch_size):
            chunk = page_indices[start:start + batch_size]
            manifest: list[dict[str, object]] = []
            png_paths: list[Path] = []
            for pno in chunk:
                page = doc[pno]
                longest = max(float(page.rect.width), float(page.rect.height), 1.0)
                scale = min(3.0, 2600.0 / longest)
                pix = page.get_pixmap(matrix=_pm.Matrix(scale, scale), colorspace=_pm.csRGB, alpha=False)
                img_path = tmp / f"p_{pno + 1:04d}.png"
                pix.save(str(img_path))
                png_paths.append(img_path)
                manifest.append({"page": pno + 1, "path": str(img_path)})

            m_path = tmp / "manifest.json"
            o_path = tmp / "out.json"
            m_path.write_text(json.dumps(manifest), encoding="utf-8")
            timeout_sec = max(90, len(chunk) * 5)
            proc = subprocess.run(
                [ps_bin, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_path), "-ManifestPath", str(m_path), "-OutPath", str(o_path)],
                timeout=timeout_sec,
                **kwargs,  # type: ignore[arg-type]
            )
            for p in png_paths:
                p.unlink(missing_ok=True)
            if proc.returncode != 0 or not o_path.is_file():
                err = (proc.stderr or proc.stdout or "").strip()
                raise RuntimeError(f"Windows 离线 OCR 执行失败：{err[:220] or proc.returncode}")
            raw_data = json.loads(o_path.read_text(encoding="utf-8-sig"))
            items = raw_data if isinstance(raw_data, list) else ([raw_data] if isinstance(raw_data, dict) else [])
            for item in items:
                p_num = int(item.get("page", 0))
                if p_num <= 0:
                    continue
                lines = [_clean_ocr_line(ln) for ln in str(item.get("text") or "").splitlines()]
                cleaned = "\n".join(ln for ln in lines if ln)
                if cleaned:
                    results[p_num - 1] = cleaned
            o_path.unlink(missing_ok=True)

    return results


def _format_pdf_pages(page_texts: list[str], total_pages: int, max_pages: int, *, ocr_pages: int = 0) -> str:
    out: list[str] = []
    if ocr_pages > 0:
        out.append(
            f"> [说明：本 PDF 有 {ocr_pages} 页为纯图片/扫描页，已通过本机 Windows 离线 OCR 自动识别文字并缓存（图表数字及小字号脚注建议人工复核）。]"
        )
    total_chars = 0
    for idx, raw in enumerate(page_texts, start=1):
        body = _clean_pdf_page_text(raw)
        if body:
            total_chars += len(body)
            out.append(f"### 第 {idx} 页\n{body}")
    if total_pages > 0 and (total_chars == 0 or (total_pages >= 2 and total_chars < total_pages * 15)):
        return (
            f"[提示：本 PDF 共 {total_pages} 页，几乎未提取到可选中文字（仅 {total_chars} 字符），"
            "可能是纯扫描图片版 PDF；当前环境无可用离线 OCR 或未识别出文字，请先做 OCR 或转为可复制文字的 Word/TXT]"
        )
    if total_pages > max_pages:
        out.append(f"...（此 PDF 共 {total_pages} 页，已提取前 {max_pages} 页，后续页面已省略）")
    return "\n\n".join(out)


def _extract_pdf(path: Path, max_pages: int = 120) -> str:
    # 1. Preferred: PyMuPDF (+ automatic offline Windows OCR for image-only pages with caching)
    try:
        try:
            import pymupdf as fitz  # type: ignore[import-not-found]
        except ImportError:
            import fitz  # type: ignore[import-not-found]
        with fitz.open(str(path)) as doc:
            if getattr(doc, "is_encrypted", False):
                if not doc.authenticate(""):
                    raise RuntimeError("PDF 已加密，无法提取文字")
            total_pages = len(doc)
            n_read = min(total_pages, max_pages)
            pages = [doc[i].get_text("text", sort=False) for i in range(n_read)]
            ocr_targets = [
                i for i in range(n_read)
                if len(_clean_pdf_page_text(pages[i])) < 30 and len(doc[i].get_images()) > 0
            ]
            if ocr_targets:
                cache_file = _pdf_cache_path(path, max_pages)
                if cache_file.is_file():
                    return cache_file.read_text(encoding="utf-8", errors="replace").strip()
                try:
                    ocr_map = _win_ocr_pdf_pages(doc, ocr_targets)
                except Exception:
                    ocr_map = {}
                if ocr_map:
                    for pno, o_txt in ocr_map.items():
                        digital = _clean_pdf_page_text(pages[pno])
                        pages[pno] = f"{digital}\n{o_txt}".strip() if digital else o_txt
                    formatted = _format_pdf_pages(pages, total_pages, max_pages, ocr_pages=len(ocr_map))
                    try:
                        _OCR_CACHE_DIR.mkdir(parents=True, exist_ok=True)
                        tmp_cache = cache_file.with_suffix(".txt.tmp")
                        tmp_cache.write_text(formatted, encoding="utf-8")
                        os.replace(tmp_cache, cache_file)
                    except OSError:
                        pass
                    return formatted
        return _format_pdf_pages(pages, total_pages, max_pages)
    except ImportError:
        pass

    # 2. Fallback: pypdf / PyPDF2
    for mod_name in ("pypdf", "PyPDF2"):
        try:
            mod = __import__(mod_name)
            reader = mod.PdfReader(str(path))
            if getattr(reader, "is_encrypted", False):
                try:
                    ok = reader.decrypt("")
                except Exception:
                    ok = 0
                if not ok:
                    raise RuntimeError("PDF 已加密，无法提取文字")
            total_pages = len(reader.pages)
            pages = [(reader.pages[i].extract_text() or "") for i in range(min(total_pages, max_pages))]
            return _format_pdf_pages(pages, total_pages, max_pages)
        except ImportError:
            continue

    # 3. Fallback: pdfplumber
    try:
        import pdfplumber  # type: ignore[import-not-found]
        with pdfplumber.open(str(path)) as pdf:
            total_pages = len(pdf.pages)
            pages = [(pdf.pages[i].extract_text() or "") for i in range(min(total_pages, max_pages))]
        return _format_pdf_pages(pages, total_pages, max_pages)
    except ImportError:
        pass

    # 4. Fallback: poppler pdftotext CLI
    pdftotext_bin = shutil.which("pdftotext")
    if pdftotext_bin:
        kwargs: dict[str, object] = {
            "capture_output": True,
            "timeout": 60,
        }
        if hasattr(subprocess, "CREATE_NO_WINDOW"):
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW  # type: ignore[attr-defined]
        proc = subprocess.run(
            [pdftotext_bin, "-enc", "UTF-8", "-l", str(max_pages), str(path), "-"],
            **kwargs,  # type: ignore[arg-type]
        )
        if proc.returncode != 0:
            err = (proc.stderr or b"").decode("utf-8", errors="replace").strip()
            raise RuntimeError(f"pdftotext 解析失败：{err[:200] or proc.returncode}")
        raw_txt = (proc.stdout or b"").decode("utf-8", errors="replace")
        pages = [p for p in raw_txt.split("\f")]
        if pages and not pages[-1].strip():
            pages.pop()
        return _format_pdf_pages(pages, len(pages), max_pages)

    raise RuntimeError("尚未安装 PDF 解析组件，请运行：pip install pymupdf")


def extract_file(path: Path) -> ExtractedDoc:
    ext = path.suffix.lower()
    if ext == ".docx":
        text = _extract_docx(path)
    elif ext == ".pptx":
        text = _extract_pptx(path)
    elif ext == ".xlsx":
        text = _extract_xlsx(path)
    elif ext == ".pdf":
        text = _extract_pdf(path)
    else:
        text = _read_text_auto(path)
    return ExtractedDoc(
        rel_path=path.name,
        full_path=path,
        kind=ext.lstrip(".") or "txt",
        text=text.strip(),
        char_count=len(text.strip()),
    )


def _discover_candidates(
    workspace: Path,
    max_depth: int = 2,
    max_file_bytes: int = 25 * 1024 * 1024,
) -> list[Path]:
    candidates: list[Path] = []
    for p in sorted(workspace.rglob("*")):
        if not p.is_file():
            continue
        try:
            rel = p.relative_to(workspace)
        except ValueError:
            continue
        if len(rel.parts) - 1 > max_depth:
            continue
        if any(part in SKIP_DIRS or part.startswith("~$") for part in rel.parts):
            continue
        if p.suffix.lower() not in SUPPORTED_EXTS:
            continue
        try:
            byte_limit = max(max_file_bytes, 100 * 1024 * 1024) if p.suffix.lower() == ".pdf" else max_file_bytes
            if p.stat().st_size > byte_limit:
                continue
        except OSError:
            continue
        candidates.append(p)

    # Prioritize shallower paths first, then newer files within the same depth.
    def priority(p: Path) -> tuple[int, float, str]:
        rel_depth = len(p.relative_to(workspace).parts)
        try:
            mtime = p.stat().st_mtime
        except OSError:
            mtime = 0.0
        return (rel_depth, -mtime, str(p).lower())

    candidates.sort(key=priority)
    return candidates


def list_workspace_files(
    workspace: Path,
    max_depth: int = 2,
    max_file_bytes: int = 25 * 1024 * 1024,
) -> list[dict[str, object]]:
    """Return selectable document metadata inside workspace."""
    items: list[dict[str, object]] = []
    for p in _discover_candidates(workspace, max_depth=max_depth, max_file_bytes=max_file_bytes):
        rel_str = str(p.relative_to(workspace)).replace("\\", "/")
        try:
            st = p.stat()
            size = st.st_size
            mtime = datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")
        except OSError:
            size = 0
            mtime = ""
        items.append(
            {
                "rel_path": rel_str,
                "name": p.name,
                "kind": p.suffix.lower().lstrip(".") or "txt",
                "size": size,
                "mtime": mtime,
            }
        )
    return items


def build_workspace_context(
    workspace: Path,
    out_dir: Path,
    max_depth: int = 2,
    max_file_chars: int = 40000,
    max_total_chars: int = 100000,
    max_file_bytes: int = 25 * 1024 * 1024,
    selected_files: Optional[list[str]] = None,
) -> tuple[Optional[Path], Optional[Path], str]:
    """Extract readable documents in workspace to out_dir/context/ and assemble a compact bundle.

    If `selected_files` is provided (even empty list `[]`), only those relative paths are included.
    Returns: (context_dir, bundle_path, bundle_markdown_for_prompt)
    """
    candidates = _discover_candidates(workspace, max_depth=max_depth, max_file_bytes=max_file_bytes)
    if selected_files is not None:
        allow = {
            str(item).replace("\\", "/").lstrip("./")
            for item in selected_files
            if str(item).strip()
        }
        candidates = [
            p for p in candidates
            if str(p.relative_to(workspace)).replace("\\", "/") in allow
        ]

    if not candidates:
        return None, None, ""

    ctx_dir = out_dir / "context"
    ctx_dir.mkdir(parents=True, exist_ok=True)

    toc_lines: list[str] = []
    bundle_sections: list[str] = []
    total_used = 0

    for idx, path in enumerate(candidates, start=1):
        rel_str = str(path.relative_to(workspace)).replace("\\", "/")
        try:
            doc = extract_file(path)
        except Exception as exc:
            toc_lines.append(f"- `{rel_str}`：提取失败（{exc}）")
            continue

        safe_name = re.sub(r'[<>:"/\\|?*]+', "_", rel_str)
        saved_txt = ctx_dir / f"{idx:02d}_{safe_name}.txt"
        saved_txt.write_text(
            f"# {rel_str}\n\n{doc.text}\n",
            encoding="utf-8",
        )

        if not doc.text:
            toc_lines.append(f"- `{rel_str}`：空内容（已跳过）")
            continue

        remaining = max_total_chars - total_used
        if remaining <= 400:
            toc_lines.append(
                f"- `{rel_str}`（共 {doc.char_count:,} 字）：因总摘要上限已省略，全文已保存至 `{saved_txt}`"
            )
            continue

        limit = min(max_file_chars, remaining)
        snippet = doc.text
        trunc_note = ""
        if len(snippet) > limit:
            snippet = snippet[:limit].rstrip()
            trunc_note = f"\n\n> [已截断：本文件共 {doc.char_count:,} 字，上方仅附前 {limit:,} 字；全文见 `{saved_txt}`]"
        total_used += len(snippet)

        toc_lines.append(
            f"- `{rel_str}`（{doc.kind}，{doc.char_count:,} 字"
            + (f"，全文：`{saved_txt}`）" if trunc_note else "，已完整附在下方）")
        )
        bundle_sections.append(f"### 文档 {idx}：{rel_str}\n\n{snippet}{trunc_note}")

    bundle_text = (
        "## 工作区文档自动提取摘要（供只读讨论公平参考）\n\n"
        f"原始目录：`{workspace}`\n"
        f"完整提取文本目录：`{ctx_dir}`\n\n"
        "### 文件清单\n"
        + "\n".join(toc_lines)
        + "\n\n"
        + "\n\n---\n\n".join(bundle_sections)
        + "\n"
    )
    bundle_path = out_dir / "context_bundle.md"
    bundle_path.write_text(bundle_text, encoding="utf-8")
    return ctx_dir, bundle_path, bundle_text
