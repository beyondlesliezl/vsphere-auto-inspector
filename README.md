# vSphere Auto Inspector

**Read-only VMware vSphere (6.5 / 6.7 / 7.0 / 8.0) Automated Inspection, Evidence Screenshot Collector, Word Report Auto-Filler & Optional AI Health Check PDF Generator.**

**严格只读的 VMware vSphere (6.5 / 6.7 / 7.0 / 8.0) 全自动巡检工具：跨版本浏览器证据截图 + 中文 Excel 零代码控制台 + 现有客户 Word 巡检报告自动洗模板与精准填图 + 可选 AI 大模型 A4 PDF 健康报告。**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![VMware vSphere](https://img.shields.io/badge/VMware%20vSphere-6.5%20%7C%206.7%20%7C%207.0%20%7C%208.0-607078?logo=vmware&logoColor=white)](#core-features--核心特性)
[![Read-Only](https://img.shields.io/badge/Production%20Safety-100%25%20Read--Only-2EA043)](#security--read-only-guarantee--安全与只读保障)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20Ubuntu%20Linux-0078D4)](#ubuntu-linux-deployment--ubuntu-部署)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

---

## Why `vsphere-auto-inspector`? / 解决什么痛点？

IT operations & managed service teams spend hours every month clicking through VMware vCenter Web Client, taking dozens or hundreds of screenshots (Cluster Summary / Datastores / Hosts + 8 screenshots per ESXi host), and pasting them one by one into customer-specific Word inspection reports that also mix switches, firewalls, and storage arrays.

**`vsphere-auto-inspector`** automates the entire repetitive workflow without forcing customers to abandon their existing Word report formats:

- **No coding required for daily ops**: Every customer is managed via a single 4-sheet Chinese Excel workbook (`.xlsx`) with dropdowns, plus one-click drag-and-drop execution (`运行巡检.bat`) on Windows.
- **One universal Word filler for all customer templates**: Automatically locates VMware Cluster (3 shots) and ESXi Host (8 shots) sections by heading semantics and actual inventory names—leaving Switch, Firewall, and NetApp/SAN sections 100% untouched.
- **Handles real-world legacy messiness**: Supports legacy binary `.doc` files, legacy VML `<v:imagedata>` images, DrawingML images, multi-page scrolled screenshots (`_p2.png`, `_p3.png` inserted in numeric order), and multi-vCenter customers sharing a single Word report.
- **Optional Modern AI PDF Pipeline**: Whenever you want a standalone executive PDF report, switch the Excel dropdown to run `pyVmomi` read-only API collection + deterministic rule engine + any OpenAI-compatible LLM (Ollama / vLLM / DeepSeek / Qwen) → A4 PDF.

---

## Architecture / 系统架构

```mermaid
flowchart LR
    XL["Customer Excel Console<br/>clients/*.xlsx (4 Sheets)"] --> ENTRY["run_excel.py / 运行巡检.bat"]
    ENTRY -->|"--sync (pyVmomi Read-Only)"| XL
    ENTRY --> SHOT["Playwright Screenshot Engine<br/>vSphere 6.5 / 6.7 / 7.0 / 8.0"]
    ENTRY --> API["pyVmomi Read-Only API Collector<br/>(Optional PDF Mode)"]

    SHOT -->|"Cluster 3 + Host 8 (+ _p2/_p3)"| WORD["word_report_filler.py<br/>Universal Word Filler"]
    TPL["Customer Word Template<br/>(.docx / legacy .doc)"] -->|"--init-template"| WORD
    WORD --> OUTW["Filled Report .docx<br/>+ 3-Bucket Checklist .txt"]

    API --> RULES["Deterministic Rule Engine<br/>analyzers/rules_vmware.py"]
    RULES --> LLM["LLM Analyst (OpenAI-Compatible)<br/>--no-llm Fallback"]
    LLM --> PDF["report_builder.py<br/>HTML + A4 PDF"]
```

---

## Core Features / 核心特性

| Capability | Highlights |
| --- | --- |
| **Cross-Version vSphere UI Engine** | Auto-adapts to **vSphere 6.5 / 6.7** (Kendo UI grids & `.vui-toc-tabs`) and **vSphere 7.0U3 / 8.0** (Angular Clarity CDK flat tree, inline alarm definitions with pagination, virtual switch 2-level expansion). Supports per-site Cookie persistence, `--cdp auto` local Chrome reuse, headless mode, modal self-healing & retry. |
| **Excel 4-Sheet Control Panel** | Manage connection info, target inventory (`--sync` incremental merge from vCenter), custom screenshot toggles, and alert thresholds in Excel instead of JSON/CLI flags. |
| **One-Click Template Cleaner (`--init-template`)** | Converts any customer's historical `.doc`/`.docx` report into a clean `.docx` template without modifying the original: strips all old DrawingML/VML pictures, marks VMware slots red `【VMware自动填图】`, marks non-VMware slots (Switch/Firewall/NetApp) red `【待手工贴图】`, optional `--clear-results`. |
| **Smart Cross-Customer Word Filler** | 4-tier cluster resolution (**Excel Alias → Non-generic Name Boundary Match → Adjacent Host Ownership Vote → Single-Cluster Fallback**), IP boundary regex (prevents `192.168.10.1` matching `192.168.10.11`), multi-page scroll insertion in order, non-destructive save (auto timestamp fallback if locked by Word/WPS). |
| **Multi-vCenter Single-Report Support** | Supports customers with multiple independent vCenters sharing one Word report—either merge multiple `--shots` directories at once or drag-and-drop two Excels sequentially on the same day for automatic incremental filling. |
| **3-Bucket Audit Checklist (`.txt`)** | Prints to console and saves `<report>_填图核对清单.txt` alongside the `.docx` (never pollutes Word body): **🔴 Missing Placeholders**, **🟡 Preserved Existing Images**, and **🔵 Extra Unmatched Hosts/Clusters**. |
| **Optional API + AI PDF Report** | Full read-only `pyVmomi` collection (auto-filters `vCLS-*` system VMs, supports NTP/PTP, deduplicates cluster/host alarms) + zero-dependency stdlib HTTP LLM client + Playwright A4 PDF export (with switch CLI dark terminal blocks). |

---

## Quick Start / 快速上手

### 1. Installation / 安装依赖

```bash
git clone https://github.com/beyondlesliezl/vsphere-auto-inspector.git
cd vsphere-auto-inspector

python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1
# Linux / macOS:
# source .venv/bin/activate

pip install -r requirements.txt
playwright install chromium
```

> **Legacy `.doc` support**: On Windows, Microsoft Word COM is used automatically (read-only). On Ubuntu Linux, install `sudo apt-get install -y libreoffice-writer` if you need to process legacy binary `.doc` files (`.docx` requires no external office suite).

---

### 2. Primary Workflow: Auto-Fill Existing Customer Word Reports / 主流程：现有客户 Word 报告自动填图

#### Step 1: Clean a Historical Report into a Reusable Template (Once per Customer)

```bash
python word_report_filler.py --init-template "path/to/last_month_report.doc" --out "examples/demo_report_template.docx"
```

- Original report is **never modified**.
- All old images (both DrawingML and legacy VML) are cleared: VMware slots become red **`【VMware自动填图】`**, non-VMware slots become red **`【待手工贴图】`**.
- Add `--clear-results` if you also want `检查结果：...` cleared to `检查结果：【待核对】`.
- Or inspect the ready-to-use synthetic template included in this repo: [`examples/demo_report_template.docx`](examples/demo_report_template.docx).

#### Step 2: Create a Customer Excel & Sync Real Inventory from vCenter

```bash
# 1) Create customer workbook
python run_excel.py clients/DemoCorp.xlsx --init --customer "DemoCorp" --vc "https://192.168.10.10"

# 2) Open clients/DemoCorp.xlsx -> Sheet [01_基本信息]:
#    Fill in read-only username/password (optional, can prompt at runtime)
#    Set "Word报告模板" = examples/demo_report_template.docx
#    Keep "报告输出方式" = 自动（有Word模板则填Word）

# 3) Pull real clusters & ESXi hosts from vCenter (strictly read-only)
python run_excel.py clients/DemoCorp.xlsx --sync

# 4) Open Sheet [02_目标清单], set any unmanaged hosts to "否", save and close.
```

#### Step 3: Run Monthly Inspection (Screenshots + Auto-Fill Word)

- **Windows Drag-and-Drop**: Drag `clients/DemoCorp.xlsx` directly onto `运行巡检.bat`.
- **CLI (Windows / Linux)**:
  ```bash
  python run_excel.py clients/DemoCorp.xlsx
  ```

Outputs are isolated under `output/<Customer>/<YYYY-MM-DD>/`:
- `<Customer>_巡检报告_<YYYY-MM-DD>.docx` — Ready for colleagues to press `Ctrl+F` for `【待` and complete non-VMware sections/dates.
- `<Customer>_巡检报告_<YYYY-MM-DD>_填图核对清单.txt` — Full 3-bucket audit checklist.

---

### 3. Multi-vCenter Single-Report Workflow / 单客户多 vCenter 共用同一份 Word

- **Option A (Auto Incremental Drag-and-Drop)**: Create two Excels (e.g., `clients/DemoCorp_SiteA.xlsx` and `clients/DemoCorp_SiteB.xlsx`) sharing the **same `客户名称` and `Word报告模板`**. Run them sequentially on the same day—the second run isolates its screenshots under `shots_<vc_host>/` and automatically continues filling remaining `【VMware自动填图】` slots in the same day's `.docx` until zero remain.
- **Option B (One-Shot Multi-Directory CLI Merge)**:
  ```bash
  python word_report_filler.py \
    --doc "examples/demo_report_template.docx" \
    --shots "output/DemoCorp/2026-01-01/shots" \
    --shots "output/DemoCorp/2026-01-01/shots_192.168.20.10" \
    --out "output/DemoCorp_merged.docx"
  ```

---

### 4. Useful CLI Shortcuts / 常用快捷命令

| Goal | Command |
| --- | --- |
| Screenshots only (skip Word & PDF) | `python run_excel.py clients/DemoCorp.xlsx --shots-only` |
| Fill Word from existing screenshots (no browser) | `python run_excel.py clients/DemoCorp.xlsx --word-only` |
| Dry-run Word matching (print checklist only) | `python word_report_filler.py --doc examples/demo_report_template.docx --shots output/shots --dry-run` |
| Force re-capture & rebuild Word from clean template | `python run_excel.py clients/DemoCorp.xlsx --force` |
| Generate AI + Rule-Engine A4 PDF report | Set `报告输出方式` to `仅生成PDF报告` (or `Word和PDF都生成`) in Excel and run `run_excel.py` |
| Re-render PDF offline from saved API JSON | `python run_excel.py clients/DemoCorp.xlsx --report-only --data output/DemoCorp/2026-01-01/inspect_data.json` |
| Standalone vCenter screenshot CLI | `python collectors/vmware_screenshot.py --vc https://192.168.10.10 --list` |

> **AI PDF Configuration**: Copy `.env.example` to `.env` and set `LLM_BASE_URL`, `LLM_API_KEY`, and `LLM_MODEL` (supports Ollama, vLLM, DeepSeek, Qwen, or any OpenAI-compatible API). Customize audit rubric in `prompts/vmware_rubric.md`.

---

## Ubuntu Linux Deployment / Ubuntu 部署

```bash
chmod +x setup_ubuntu.sh
./setup_ubuntu.sh
source .venv/bin/activate

# Optional: only needed if converting legacy binary .doc files on Linux
sudo apt-get install -y libreoffice-writer
```

Set `浏览器模式` to `无头后台` in `01_基本信息`, then run `python run_excel.py clients/DemoCorp.xlsx`.

---

## Security & Read-Only Guarantee / 安全与只读保障

1. **Strict UI Action Blacklist**: `collectors/vsphere_ui/config.py` blocks clicking any button/control matching mutating keywords (`Edit`, `Delete`, `Remove`, `Reboot`, `Maintenance`, `Rescan`, `编辑`, `删除`, `重启`, `维护模式`, `迁移`, `重新扫描`, etc.). Always use a **Read-Only** vCenter account.
2. **Read-Only API Collection**: `collectors/vmware_api.py` only queries `pyVmomi` view properties and `PerformanceManager` read endpoints.
3. **Non-Destructive Document Handling**: Source `.doc`/`.docx` files are copied/converted in temporary directories and never overwritten; locked output files fall back to timestamped filenames.
4. **Git Secret Protection**: `.gitignore` blocks `.env`, `clients/*.xlsx` (except the demo template), `collectors/.sessions/`, `word/`, `output/`, and `*.doc`/`*.docx` (except `examples/demo_report_template.docx`).

---

## Project Structure / 目录结构

```text
vsphere-auto-inspector/
├── run_excel.py                       # Excel control panel unified entry point
├── 运行巡检.bat                        # Windows drag-and-drop launcher
├── word_report_filler.py              # Cross-customer Word template cleaner & auto-filler
├── excel_config.py                    # 4-sheet Excel generator, parser & --sync engine
├── report_builder.py                  # HTML -> Playwright A4 PDF builder
├── run_inspect.py                     # Standalone CLI API -> PDF entry point
├── collectors/
│   ├── vmware_screenshot.py           # Cross-version vSphere UI screenshot CLI
│   ├── vmware_api.py                  # pyVmomi read-only collector
│   └── vsphere_ui/                    # Modular UI engine (config/session/tree/ui/workflows)
├── analyzers/
│   ├── rules_vmware.py                # Deterministic VMware health rule engine
│   └── llm_analyst.py                 # Zero-dependency OpenAI-compatible LLM analyst
├── clients/
│   └── 示例客户_巡检配置.xlsx          # Sanitized 4-sheet demo Excel template
├── examples/
│   └── demo_report_template.docx      # Synthetic mixed-vendor demo Word template
├── config/                            # Default thresholds.json & screenshot config trees
├── prompts/vmware_rubric.md           # Customizable AI inspection rubric
├── templates/report.html              # Print-ready A4 PDF Jinja2 template
├── tests/                             # Unit test suite (22 tests)
├── .env.example                       # LLM & credential template
├── setup_ubuntu.sh                    # Ubuntu Linux bootstrap script
└── LICENSE                            # MIT License
```

---

## Testing / 运行单元测试

```bash
python -m unittest discover -s tests -v
```

---

## License

Released under the [MIT License](LICENSE).
