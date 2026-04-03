---
name: resume-automation
version: 1.0.0
description: 简历全流程自动化处理 - 从邮箱读取简历、提取信息、生成 Excel 台账。使用前请配置邮箱与路径，见文内「首次使用检查清单」。
metadata:
  openclaw:
    emoji: "📋"
---

# Resume Automation - 简历自动化处理

自动完成简历收取与台账录入：

1. 读取邮箱「简历处理」文件夹中的未读邮件（可配合命令行日期范围）
2. 下载 PDF 简历附件到指定目录
3. 从 PDF 提取关键信息（姓名、性别、年龄、学历、院校、工作年限、**曾任职公司**（工作经历区块内公司名，含常见「有限公司」等后缀）等），可选结合本地 **`KNOWLEDGE_GRAPH_DB`** 院校 SQLite 补充排序与层次
4. 生成或追加 Excel 招聘台账（**简历收取时间**为日期时间类型；含 **是否约面**（默认空，可自行填「是/否」）；**项目类型标签**（仅在「项目经历/项目经验」等区块内按 `process.py` 中 **`_PROJECT_TYPE_TAG_RULES`** 匹配，与专业技能全文匹配不同）；以及从 PDF 抽取的 **专业技能标签**、**编程语言**、**加分项**）

**说明**：「按招聘要求自动打分/筛选」未在脚本中实现；若需该能力请在对话中另行约定或扩展 `process.py`。

**未读与附件**：脚本只拉取 **当前所选 IMAP 文件夹** 内的未读，网页上的「未读」往往是 **全邮箱合计**，数字可能更大。附件需为 **`.pdf` / `.doc` / `.docx`**，或文件名含 **简历、履历、Resume、CV** 等；否则会打印跳过原因（无附件 / 附件名不符合）。Word 仅保存文件并从文件名尽量补全信息，正文解析以 PDF 为主。

## 首次使用检查清单

下载本技能后，请逐项确认后再运行脚本：

- [ ] 已设置环境变量 **`IMAP_USER`**、**`IMAP_PASS`**（及按需 **`IMAP_HOST`**），**勿**将密码写入仓库或提交到 Git
- [ ] 已安装 Python 依赖：`imap-tools`、`pdfplumber`、`openpyxl`（见下文）
- [ ] 邮箱中简历文件夹名称与 **`IMAP_FOLDER_CANDIDATES`** 一致；若使用腾讯企业邮默认层级，可先不改
- [ ] 已确认 **`RESUME_DIR`** / **`RESUME_EXCEL_FILE`** 或使用默认路径（见环境变量表）
- [ ] 院校排名：默认使用技能目录下 **`school.db`**；若改用自建库，设置 **`KNOWLEDGE_GRAPH_DB`**；表结构需与脚本一致（见环境变量表）；Python 需能 `import sqlite3`（见下文 **SQLite**）
- [ ] 扫描件 PDF 如需更好识别：本脚本主流程以 `pdfplumber` 文本提取为主；完整 OCR 需本机安装 `pdftoppm`、`tesseract` 及语言包（见下文）

## 使用方法

将 `{SKILL_ROOT}` 换成本技能在你机器上的实际目录（例如 `~/.claude/skills/resume-automation` 或 OpenClaw 工作区下的 `skills/resume-automation`）：

```bash
python3 {SKILL_ROOT}/process.py
```

或直接在对话中要求「处理简历」即可触发（需已配置环境变量）。

**命令行参数**（可选）：

- `python3 process.py` — 拉取未读邮件（默认日期区间由脚本内逻辑决定，见源码注释）
- `python3 process.py 2026-03-27` — 指定单日，配合未读与日期过滤
- `python3 process.py -3` — 最近 3 天

## 环境变量（可配置项）

| 变量 | 含义 | 默认值 |
|------|------|--------|
| `IMAP_HOST` | IMAP 服务器 | `imap.exmail.qq.com` |
| `IMAP_USER` | 邮箱账号（**必填**） | 无 |
| `IMAP_PASS` | 邮箱密码或客户端专用密码（**必填**） | 无 |
| `IMAP_FOLDER_CANDIDATES` | 依次尝试的文件夹路径，逗号分隔 | `其他文件夹/简历处理,简历处理` |
| `IMAP_FETCH_LIMIT` | 每次最多拉取的未读邮件条数 | `50` |
| `RESUME_DIR` | PDF 保存目录 | `~/Downloads/resume` |
| `RESUME_EXCEL_FILE` | Excel 台账完整路径；未设置则使用 `RESUME_DIR/招聘台账.xlsx` | （由 `RESUME_DIR` 推导） |
| `KNOWLEDGE_GRAPH_DB` | 院校信息 SQLite 路径（表 `universities`：列 `name`、`综合排序`、`办学层次`、`校友会全国排名`） | 与 `process.py` 同目录的 **`school.db`**（技能自带名单时无需配置） |

示例（shell 中临时导出后运行）：

```bash
export IMAP_USER="you@example.com"
export IMAP_PASS="your-app-password"
python3 {SKILL_ROOT}/process.py
```

## 依赖

**Python（pip）**

- `imap-tools` — 连接邮箱、拉取未读与附件
- `pdfplumber` — 从 PDF 抽取文本
- `openpyxl` — 读写 Excel 台账

若本机尚未安装，任选其一方式安装（需已安装 Python 3，且 `pip` 可用）：

```bash
# 推荐：一次性安装三个包（当前用户）
python3 -m pip install --user imap-tools pdfplumber openpyxl
```

```bash
# 若你使用 pip3 命令
pip3 install imap-tools pdfplumber openpyxl
```

```bash
# 若在虚拟环境中使用本技能，先激活 venv 再执行（不要用 --user）
python3 -m pip install imap-tools pdfplumber openpyxl
```

安装后自检（无报错即表示已就绪）：

```bash
python3 -c "import imap_tools; import pdfplumber; import openpyxl; print('ok')"
```

若提示 `No module named 'xxx'`，说明对应包未装到当前 `python3` 所用的环境；请确认运行 `process.py` 时用的是同一个解释器（可用 `which python3` / `python3 -V` 核对）。

**SQLite（Python 标准库 `sqlite3`，无需 pip）**

脚本通过内置模块 **`sqlite3`** 读取 **`KNOWLEDGE_GRAPH_DB`**（院校表）。与 `pip install sqlite3` 无关；请勿安装 PyPI 上的第三方 `sqlite3` 包。

先自检当前 Python 是否带 `sqlite3`：

```bash
python3 -c "import sqlite3; print(sqlite3.sqlite_version)"
```

能打印版本号（如 `3.43.2`）即已就绪。若报错 `No module named '_sqlite3'` 或无法 import：

- **macOS**：换用官方或 Homebrew 的完整 Python，例如 `brew install python`，再用该 `python3` 运行脚本（避免使用未带 SQLite 的极简/自编译解释器）。
- **Ubuntu / Debian**：`sudo apt update && sudo apt install -y python3 python3-dev libsqlite3-dev`（若你从源码编译 Python，编译前需安装 `libsqlite3-dev` 并重新 `make`）。
- **Windows**：使用 [python.org](https://www.python.org/downloads/) 安装器安装的 Python 一般已包含 `sqlite3`。

仅当需要在终端里**手动执行 SQL** 查看 `.db` 文件时，才需要系统自带的 **`sqlite3` 命令行工具**（与 Python 模块是两回事）：

- **macOS**：系统常已自带；也可 `brew install sqlite`。
- **Ubuntu / Debian**：`sudo apt install -y sqlite3`。
- **Windows**：可从 [SQLite 下载页](https://www.sqlite.org/download.html) 下载 `sqlite-tools`，或安装 Git for Windows / WSL 后使用其中的工具。

若没有默认或配置的 **`school.db` / `KNOWLEDGE_GRAPH_DB`** 文件（或文件损坏），院校相关列会显示「未知」，**不影响**邮件拉取与台账其余列；这不属于「未安装 SQLite」，而是缺少可用的院校库文件。

**可选（扫描件 OCR、与本脚本中 `ocr_pdf` 辅助能力相关）**

- Poppler：`pdftoppm`
- Tesseract：`tesseract`，语言包 `chi_sim+eng`
