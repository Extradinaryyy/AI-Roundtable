# Roundtable

让 **Google Antigravity**（`agy`）和 **OpenAI Codex**（`codex`）围绕同一份项目材料进行只读讨论，最后由 **Claude** 独立终审并整合成一份可直接阅读、可交付的 **Word / Markdown 最终方案**。

> Local-first, zero-mandatory-dependency multi-agent discussion desktop/web app orchestrating `agy` and `codex` CLIs in read-only mode, finishing with a standalone `.docx` / `.md` synthesized report.

## 界面预览

> 截图均使用虚构演示数据生成，不含任何个人项目文件。

![Roundtable 欢迎页](assets/welcome.png)

![Roundtable 分屏沟通模式](assets/split-dialog.png)

## 特性

- **两种讨论模式**
  - **沟通模式**（默认）：Antigravity → Codex 交替接话、直接回应彼此上一句；
  - **并行互评**：首轮各自独立提案，后续轮次并排互评修正。
- **不限轮数、随时可控**：讨论中可随时切换模型或模式、插话追问、停止生成、单侧重试；内置防无限套娃收敛约束。
- **终审整合直接出成品**：Claude（Sonnet）独立给出“停不停 / 阻断硬伤 / 待实测与待拍板清单”，并自动整合成一份去对话化的完整方案（`council_summary.md` 与排版友好的 `council_summary.docx`，支持 Word 原生公式 OMML、自适应表格列宽、提示卡片和矢量流程卡片）。
- **多格式材料读取**：
  - 纯文本：`.md`、`.txt`、`.csv`、`.tsv`、`.py`、`.json`、`.yaml`、`.yml`、`.srt`
  - Office（纯标准库解析）：`.docx`、`.pptx`、`.xlsx`
  - PDF（可选）：装了 `pymupdf`（或 `pypdf` / `pdfplumber` / `pdftotext`）即可按页读取；Windows 下遇到纯图片/扫描版 PDF 会自动调用系统自带离线中文 OCR 并本地缓存（`.ocr_cache/`）。
- **多项目侧栏**：自动发现当前工作目录及其同级项目子文件夹（例如 `projects/project-a`、`projects/project-b`），点击标题直接切换目录和文件列表。
- **三种打开方式**：原生桌面窗口（`desktop_app.py`，基于 `pywebview` / WebView2）、浏览器 / VS Code Simple Browser（`web_ui.py`）、命令行（`council.py`）。

## 安全边界

- 讨论、终审、整合阶段全程**严格只读**，不会修改你的业务文件，也不会传入任何跳过权限/YOLO 参数。
- 本地服务仅绑定 `127.0.0.1`，并校验来源阻止跨站请求。
- 核心脚本不强制依赖第三方包，也不加载外部 CDN。
- 本地 OCR 缓存（`.ocr_cache/`）、桌面端偏好（`.webview_profile/`）、`config.json` 与运行日志均已列入 `.gitignore`，不会误传敏感资料。

## 前置准备

1. **Python 3.10+**（核心功能仅用标准库）。
2. 在本机安装并登录你自己的官方 CLI：
   - **Antigravity CLI (`agy`)**：确保 `agy models` 可正常输出模型列表。
   - **Codex CLI (`codex`)**：确保已登录并可在终端调用。
3. **可选依赖**（按需安装）：
   ```bash
   pip install -r requirements-optional.txt
   ```
   - `pywebview`：启用原生桌面窗口（点右上角 `×` 或左下角电源按钮直接退出关闭）；未安装时自动回退浏览器模式。
   - `pymupdf`：启用文字版 PDF 读取及图片型 PDF 分页渲染（配合 Windows 离线 OCR）。
   - `pywinpty`：仅 Windows，防止 `agy -p` 在普通管道偶发空输出。

检查环境是否就绪：

```bash
python council.py --check
```

## 使用方式

### 1. 原生桌面窗口（推荐）

```bash
python desktop_app.py
```

Windows 下可创建桌面快捷方式指向 `pythonw.exe "你的路径\desktop_app.py"`，实现无黑框双击启动。

### 2. 网页 / VS Code Simple Browser

- Windows：双击 `start_web_ui.cmd` 或运行 `python web_ui.py`
- macOS / Linux：`bash start_web_ui.sh` 或运行 `python3 web_ui.py`
- VS Code 内嵌：启动后按 `Ctrl+Shift+P` → `Simple Browser: Show` → 输入 `http://127.0.0.1:8765/`

### 3. 命令行（CLI）

```bash
# 无消耗检查路径和 prompt
python council.py --dry-run

# 交互式讨论（输入 s 进入终审整合，q 直接退出）
python council.py --workspace "/path/to/project" "分析当前方案最容易忽略的风险"
```

## 输出产物

每次讨论保存在 `<工作目录>/ai_council_runs/<时间戳>/`：

- `council_summary.docx` / `council_summary.md`：最终整合后的完整方案（直接打开交付）
- `final_opus_review.md`：Claude 独立终审原文
- `final_merged_plan.md`：整合方案正文
- `live_transcript.md`：全部轮次原始讨论与用户插话记录
- `round*_*.md`：每轮双方原始回复
- `context/` 与 `context_bundle.md`：本轮提取给双方公平查阅的纯文本材料
- `prompts/`：发送给模型的完整提示词快照（排查用，定稿后可删）

## 许可

[MIT License](LICENSE)
