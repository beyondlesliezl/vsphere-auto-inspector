# vSphere Auto Inspector

<p align="center">
  <a href="README.md">简体中文</a> | <strong>English</strong>
</p>

**Read-only VMware vSphere (6.5 / 6.7 / 7.0 / 8.0) Automated Inspection, Evidence Screenshot Collector, Word Report Auto-Filler & Optional AI Health Check PDF Generator.**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![VMware vSphere](https://img.shields.io/badge/VMware%20vSphere-6.5%20%7C%206.7%20%7C%207.0%20%7C%208.0-607078?logo=vmware&logoColor=white)](#core-features)
[![Read-Only](https://img.shields.io/badge/Production%20Safety-100%25%20Read--Only-2EA043)](#security--read-only-guarantee)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20Ubuntu%20Linux-0078D4)](#ubuntu-linux-deployment)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

---

## Why `vsphere-auto-inspector`?

IT operations and managed service teams spend hours every month clicking through VMware vCenter Web Client, taking dozens or hundreds of screenshots (Cluster Summary / Datastores / Hosts + 8 screenshots per ESXi host), and pasting them one by one into customer-specific Word inspection reports that also include switches, firewalls, and storage arrays.

**`vsphere-auto-inspector`** automates the entire repetitive workflow without forcing customers to abandon their existing Word report formats:

- **No coding required for daily ops**: Every customer is managed via a single 4-sheet Excel workbook (`.xlsx`) with dropdowns, plus drag-and-drop execution (`运行巡检.bat`) on Windows.
- **One universal Word filler for all customer templates**: Automatically locates VMware Cluster (3 shots) and ESXi Host (8 shots) sections by heading semantics and actual inventory names—leaving Switch, Firewall, and NetApp/SAN sections 100% untouched.
- **Handles real-world legacy messiness**: Supports legacy binary `.doc` files, legacy VML `<v:imagedata>` images, DrawingML images, multi-page scrolled screenshots (`_p2.png`, `_p3.png` inserted in numeric order), and multi-vCenter customers sharing a single Word report.
- **Optional Modern AI PDF Pipeline**: Whenever you want a standalone executive PDF report, switch the Excel dropdown to run `pyVmomi` read-only API collection + deterministic rule engine + any OpenAI-compatible LLM (Ollama / vLLM / DeepSeek / Qwen) → A4 PDF.

---

## Architecture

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

## Core Features

| Capability | Highlights |
| --- | --- |
| **Cross-Version vSphere UI Engine** | Auto-adapts to **vSphere 6.5 / 6.7** (Kendo UI grids & `.vui-toc-tabs`) and **vSphere 7.0U3 / 8.0** (Angular Clarity CDK flat tree, inline alarm definitions with pagination, virtual switch 2-level expansion). Supports per-site Cookie persistence, `--cdp auto` local Chrome reuse, headless mode, modal self-healing & retry. |
| **Excel 4-Sheet Control Panel** | Manage connection info, target inventory (`--sync` incremental merge from vCenter), custom screenshot toggles, and alert thresholds in Excel instead of JSON/CLI flags. |
| **One-Click Template Cleaner (`--init-template`)** | Converts any customer's historical `.doc`/`.docx` report into a clean `.docx` template without modifying the original: strips all old DrawingML/VML pictures, marks VMware slots red `【VMware自动填图】`, marks non-VMware slots (Switch/Firewall/NetApp) red `【待手工贴图】`, optional `--clear-results`. |
| **Smart Cross-Customer Word Filler** | 4-tier cluster resolution (**Excel Alias → Non-generic Name Boundary Match → Adjacent Host Ownership Vote → Single-Cluster Fallback**), IP boundary regex (prevents `192.168.10.1` matching `192.168.10.11`), multi-page scroll insertion in order, non-destructive save (auto timestamp fallback if locked). |
| **Multi-vCenter Single-Report Support** | Supports customers with multiple independent vCenters sharing one Word report—either merge multiple `--shots` directories at once or drag-and-drop two Excels sequentially on the same day for automatic incremental filling. |
| **3-Bucket Audit Checklist (`.txt`)** | Prints to console and saves `<report>_填图核对清单.txt` alongside the `.docx` (never pollutes Word body): **Missing Placeholders**, **Preserved Existing Images**, and **Extra Unmatched Hosts/Clusters**. |
| **Optional API + AI PDF Report** | Full read-only `pyVmomi` collection (auto-filters `vCLS-*` system VMs, supports NTP/PTP, deduplicates cluster/host alarms) + zero-dependency stdlib HTTP LLM client + Playwright A4 PDF export (with switch CLI dark terminal blocks). |

---

## Quick Start

### 1. Installation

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

### 2. Primary Workflow: Auto-Fill Existing Customer Word Reports

```bash
# Step 1: Clean a historical report into a reusable template (once per customer)
python word_report_filler.py --init-template "path/to/last_month_report.doc" --out "examples/demo_report_template.docx"

# Step 2: Create a customer Excel workbook & sync real inventory from vCenter
python run_excel.py clients/DemoCorp.xlsx --init --customer "DemoCorp" --vc "https://192.168.10.10"
# Fill credentials & Word template path in Sheet [01_基本信息], then run:
python run_excel.py clients/DemoCorp.xlsx --sync

# Step 3: Monthly run (screenshots + auto-fill Word + 3-bucket audit checklist)
python run_excel.py clients/DemoCorp.xlsx
```

### 3. Multi-vCenter Single-Report Workflow

- **Option A (Auto Incremental)**: Create two Excels (`DemoCorp_SiteA.xlsx` and `DemoCorp_SiteB.xlsx`) sharing the same customer name and Word template path. Running them on the same day automatically isolates screenshots under `shots_<vc_host>/` and fills the remaining placeholders incrementally into the same `.docx`.
- **Option B (One-Shot CLI Merge)**:
  ```bash
  python word_report_filler.py \
    --doc "examples/demo_report_template.docx" \
    --shots "output/DemoCorp/2026-01-01/shots" \
    --shots "output/DemoCorp/2026-01-01/shots_192.168.20.10" \
    --out "output/DemoCorp_merged.docx"
  ```

---

## Ubuntu Linux Deployment

```bash
chmod +x setup_ubuntu.sh
./setup_ubuntu.sh
source .venv/bin/activate
# Optional: for legacy .doc conversion
sudo apt-get install -y libreoffice-writer
```

---

## Security & Read-Only Guarantee

1. **Strict UI Action Blacklist**: `collectors/vsphere_ui/config.py` blocks clicking any button/control matching mutating keywords (`Edit`, `Delete`, `Remove`, `Reboot`, `Maintenance`, `Rescan`, etc.). Always use a **Read-Only** vCenter account.
2. **Read-Only API Collection**: `collectors/vmware_api.py` only queries `pyVmomi` view properties and `PerformanceManager` read endpoints.
3. **Non-Destructive Document Handling**: Source `.doc`/`.docx` files are copied/converted in temporary directories and never overwritten; locked output files fall back to timestamped filenames.

---

## Testing

```bash
python -m unittest discover -s tests -v
```

## License

Released under the [MIT License](LICENSE).
