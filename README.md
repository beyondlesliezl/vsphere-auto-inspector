# vSphere Auto Inspector · VMware 全自动只读巡检与 Word 报告填图工具

<p align="center">
  <strong>简体中文</strong> | <a href="README_EN.md">English</a>
</p>

> **面向运维团队的 VMware vSphere（6.5 / 6.7 / 7.0 / 8.0）全自动只读巡检工具**：支持跨版本 vCenter 浏览器证据截图、非技术人员友好的中文 Excel 控制台、现有客户 Word（`.doc` / `.docx`）巡检报告一键洗模板与智能填图，以及可选的 `pyVmomi` API + 规则引擎 + AI 大模型 A4 PDF 健康报告。
>
> *Read-only VMware vSphere (6.5 / 6.7 / 7.0 / 8.0) automated inspection tool featuring cross-version Playwright screenshot capture, an Excel control panel, a universal Word (`.doc`/`.docx`) report auto-filler, and an optional AI-powered A4 PDF generator.*

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![VMware vSphere](https://img.shields.io/badge/VMware%20vSphere-6.5%20%7C%206.7%20%7C%207.0%20%7C%208.0-607078?logo=vmware&logoColor=white)](#核心特性)
[![Read-Only](https://img.shields.io/badge/生产安全-100%25%20严格只读-2EA043)](#安全与只读保障)
[![Platform](https://img.shields.io/badge/支持平台-Windows%20%7C%20Ubuntu%20Linux-0078D4)](#ubuntu-linux-部署)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

---

## 为什么做这个工具？（解决什么痛点）

对于 IT 维保、系统集成和企业虚拟化运维团队来说，每到月底都有一件极其耗时的重复劳动：
登录一个个客户的 vCenter，逐个点开群集和几十台 ESXi 主机的监控/配置页面，手动截一两百张图，再一张张贴进格式各不相同的客户 Word 巡检报告里——而且这些 Word 文档里往往还混杂着交换机、防火墙、NetApp 存储等其他设备章节，稍不留神就会漏换旧图或贴错主机。

**`vSphere Auto Inspector`** 就是为彻底解决这个痛点而生的，而且**不强迫客户更换原有的 Word 巡检报告模板**：

- **零代码门槛，运维同事直接上手**：每个客户只需维护一份 4-Sheet 中文 Excel 配置文件（下拉菜单选模式、`--sync` 自动同步主机清单），Windows 下直接把 Excel 拖到 `运行巡检.bat` 即可运行，完全不用记命令或改 JSON。
- **一套通用填图引擎通吃不同客户 Word**：基于“标题层级 + 真实群集/主机名”语义自动定位，精准填入每个群集的 **3 张核心图**和每台主机的 **8 张核心图**，**交换机、防火墙、NetApp 存储等非 VMware 章节 100% 零触碰**。
- **吃透真实环境里的各种历史脏坑**：
  - 自动兼容 **老版二进制 `.doc`** 与老式 **VML 图片**（`<v:imagedata>`）及新版 DrawingML 图片；
  - 单项多页滚动截图（如虚拟机列表 `_p2.png`、`_p3.png`）按页码顺序全部自动插入；
  - 支持**一个客户有多套独立 vCenter 共用同一份 Word 报告**（支持多目录一次合并，也支持同日分两份 Excel 拖拽自动增量续填）。
- **可选一键切换现代 AI PDF 报告**：如果希望直接产出带健康评分和整改建议的 A4 PDF，只需在 Excel 下拉切换输出方式，自动执行 `pyVmomi` 只读 API 采集 + 确定性规则引擎 + OpenAI 兼容大模型（Ollama / vLLM / DeepSeek / Qwen）→ 导出印刷级 PDF。

---

## 系统架构与工作流

```mermaid
flowchart LR
    XL["单客户 Excel 控制台<br/>clients/*.xlsx (4 个工作表)"] --> ENTRY["run_excel.py / 运行巡检.bat"]
    ENTRY -->|"--sync 只读同步主机清单"| XL
    ENTRY --> SHOT["Playwright 跨版本截图引擎<br/>vSphere 6.5 / 6.7 / 7.0 / 8.0"]
    ENTRY --> API["pyVmomi 全量只读 API 采集<br/>（可选 PDF 模式）"]

    SHOT -->|"群集 3 图 + 主机 8 图 (+ _p2/_p3)"| WORD["word_report_filler.py<br/>跨客户通用 Word 填图引擎"]
    TPL["客户现有 Word 报告/模板<br/>(.docx / 老版 .doc)"] -->|"--init-template 一键洗模板"| WORD
    WORD --> OUTW["自动填好的新 .docx<br/>+ 三栏填图核对清单 .txt"]

    API --> RULES["确定性规则引擎<br/>analyzers/rules_vmware.py"]
    RULES --> LLM["大模型分析（支持 --no-llm 兜底）<br/>analyzers/llm_analyst.py"]
    LLM --> PDF["report_builder.py<br/>HTML 预览 + A4 PDF"]
```

---

## 核心特性

| 模块 | 核心亮点 |
| --- | --- |
| **跨版本只读截图引擎** | 自动适配 **vSphere 6.5 / 6.7**（Kendo 表格、`.vui-toc-tabs`）与 **vSphere 7.0U3 / 8.0**（Angular Clarity CDK 扁平树、`警报定义` 行内展开翻页、虚拟交换机两级展开）；内置单站 Cookie 持久化、`--cdp auto` 复用本机 Chrome、无头模式、弹窗自愈与断网自动重试。 |
| **中文 4-Sheet Excel 控制台** | 用 Excel 替代命令行与 JSON：管理 vCenter 连接、目标群集/主机筛选（把非我方维护的主机改为 `否` 即可跳过）、自定义截图项与告警红线阈值。 |
| **一键洗模板（`--init-template`）** | 喂入任意客户上月历史 `.doc`/`.docx` 报告，**绝不动原稿**，另存为干净的标准 `.docx` 模板：一键清空全篇所有 DrawingML/VML 旧图，VMware 位标红 **`【VMware自动填图】`**，交换机/防火墙/NetApp 位标红 **`【待手工贴图】`**（可选 `--clear-results` 清空旧结论），杜绝漏改上月旧图事故。 |
| **跨客户通用 Word 智能填图** | 内置 **四级群集归属推断**（Excel 别名 → 非泛型群集名边界匹配 → 相邻主机归属多数票反推 → 单群集唯一兜底）+ **IP 边界正则**（防止 `192.168.10.1` 误命中 `192.168.10.11`）+ 多页滚动图按序插入；同时兼容干净模板占位符、历史报告原地换图、空白小节三种模式；目标文件被 Word/WPS 打开锁定时自动追加时间戳另存。 |
| **多 vCenter 共用同一份 Word** | 适配多机房/多 vCenter 客户：可一次传多个 `--shots` 合并填图，也可两份 Excel 设为相同客户名与模板，当天先后拖到 `运行巡检.bat` 自动隔离截图目录并增量续填至占位符清零。 |
| **三栏填图核对清单（`.txt`）** | 每次填图结束同时在终端打印并在输出 `.docx` 同目录保存 `<报告名>_填图核对清单.txt`（绝不弄脏 Word 正文）：分栏列出 **🔴 仍为空白漏项**、**🟡 保留已有旧图（多 vCenter 增量或复核）**、**🔵 新增未入模板设备**。 |
| **可选 API + 大模型 A4 PDF** | `pyVmomi` 严格只读采集（自动过滤 `vCLS-*` 系统虚机、兼容 NTP/PTP、去重群集冒泡警报）+ 零第三方依赖 HTTP 大模型客户端 + 支持嵌入交换机 CLI 黑底终端块导出 A4 PDF。 |

---

## 5 分钟快速上手

### 1. 安装环境

```bash
git clone https://github.com/beyondlesliezl/vsphere-auto-inspector.git
cd vsphere-auto-inspector

python -m venv .venv
# Windows PowerShell 激活虚拟环境：
.venv\Scripts\Activate.ps1
# Linux / macOS 激活虚拟环境：
# source .venv/bin/activate

pip install -r requirements.txt
playwright install chromium
```

> **关于老版二进制 `.doc` 文件**：Windows 环境会自动只读调用本机 Microsoft Word 静默转换；Ubuntu Linux 环境如需处理老版 `.doc`，额外安装 `sudo apt-get install -y libreoffice-writer` 即可（处理 `.docx` 无需安装 Office/LibreOffice）。

---

### 2. 日常主流程：给现有客户 Word 报告自动填图

#### 第 1 步：把客户上月历史报告一键洗成干净的标准模板（每个客户只做一次）

```bash
python word_report_filler.py --init-template "路径/上月历史报告.doc" --out "examples/demo_report_template.docx"
```

- 绝不修改原报告，保留全部标题、目录、表格、`操作目的`、`检查标准`；
- VMware 插图位标红 **`【VMware自动填图】`**，交换机/防火墙/NetApp 插图位标红 **`【待手工贴图】`**；
- 如需顺带把 `检查结果：xxx` 清空为 `检查结果：【待核对】`，在末尾加 `--clear-results`；
- 仓库已自带一份 100% 虚构的混合设备示例模板供体验：[`examples/demo_report_template.docx`](examples/demo_report_template.docx)。

#### 第 2 步：建客户 Excel 并一键同步真实群集/主机清单（每个客户只做一次）

```bash
# 1) 生成该客户的专属 4-Sheet Excel
python run_excel.py clients/DemoCorp.xlsx --init --customer "DemoCorp" --vc "https://192.168.10.10"

# 2) 打开 clients/DemoCorp.xlsx -> [01_基本信息]：
#    填好 vCenter 只读用户名与密码（密码可留空运行时输入）
#    填写 Word报告模板 = examples/demo_report_template.docx
#    报告输出方式保持默认「自动（有Word模板则填Word）」

# 3) 从 vCenter 只读拉取全部真实群集和主机名称填入 [02_目标清单]
python run_excel.py clients/DemoCorp.xlsx --sync

# 4) 打开 [02_目标清单]，把非我方维护的主机改为「否」，保存关闭
```

#### 第 3 步：每月一键“截图 + 自动填 Word”

- **Windows 懒人拖拽（推荐）**：直接用鼠标把 `clients/DemoCorp.xlsx` 拖到 **`运行巡检.bat`** 图标上松开！
- **命令行方式（Windows / Linux 通用）**：
  ```bash
  python run_excel.py clients/DemoCorp.xlsx
  ```

输出文件按 `output/<客户名>/<日期>/` 自动归档：
- **`<客户名>_巡检报告_<日期>.docx`**：所有 VMware 群集 3 图 + 主机 8 图（含多页滚动图）均已自动精准填入；
- **`<客户名>_巡检报告_<日期>_填图核对清单.txt`**：三栏对账单，黑框关掉也能随时打开复核。

#### 第 4 步：同事接力补全其他设备并交付

打开生成的半成品 `.docx`，按 **`Ctrl + F`** 搜 **`【待`**，顺着红字补齐交换机/防火墙/NetApp 截图与巡检结论、修改封面日期，确认全文搜不到 **`【待`** 和 **`【VMware`** 即可正式交付！

---

### 3. 进阶场景：一个客户有两套独立 vCenter 共用同一份 Word

- **方式 A（拖拽自动增量续填，最省事）**：为两套 vCenter 分别建两份 Excel（如 `clients/DemoCorp_SiteA.xlsx` 与 `clients/DemoCorp_SiteB.xlsx`），把两份 Excel 的 **`客户名称`** 和 **`Word报告模板`** 填成**相同值**。当天先后运行：
  - 第 1 份从干净模板填入站点 A 全部截图（站点 B 保持红字占位）；
  - 第 2 份自动隔离截图到 `shots_<vCenterIP>`，并检测到当日半成品仍有未填占位符，自动在其基础上**增量续填**站点 B，最终占位符清零！
- **方式 B（命令行一次合并多个截图目录）**：
  ```bash
  python word_report_filler.py \
    --doc "examples/demo_report_template.docx" \
    --shots "output/DemoCorp/2026-01-01/shots" \
    --shots "output/DemoCorp/2026-01-01/shots_192.168.20.10" \
    --out "output/DemoCorp_merged.docx"
  ```

---

### 4. 常用快捷命令速查

| 使用场景 | 命令示例 |
| --- | --- |
| **只跑截图，暂不填 Word / PDF** | `python run_excel.py clients/DemoCorp.xlsx --shots-only` |
| **已有截图，只填 Word（不重连 vCenter）** | `python run_excel.py clients/DemoCorp.xlsx --word-only` |
| **仅演练检查 Word 匹配关系（不写文件）** | `python word_report_filler.py --doc examples/demo_report_template.docx --shots output/shots --dry-run` |
| **强制重截当天截图 / 从原模板重头填 Word** | `python run_excel.py clients/DemoCorp.xlsx --force` |
| **生成 AI + 规则引擎 A4 PDF 报告** | 在 Excel `01_基本信息` 将 `报告输出方式` 改为 `仅生成PDF报告` 或 `Word和PDF都生成` 后运行 |
| **修改阈值或 Prompt 后 5 秒离线重出 PDF** | `python run_excel.py clients/DemoCorp.xlsx --report-only --data output/DemoCorp/2026-01-01/inspect_data.json` |
| **单独列出某 vCenter 全部群集和主机** | `python collectors/vmware_screenshot.py --vc https://192.168.10.10 --list` |

> **配置 AI 大模型（仅 PDF 模式需要）**：复制 `.env.example` 为 `.env`，填入 `LLM_BASE_URL`、`LLM_API_KEY`、`LLM_MODEL`（兼容 Ollama、vLLM、DeepSeek、通义千问、SiliconFlow 等 OpenAI 格式接口）；巡检研判规范可在 `prompts/vmware_rubric.md` 自定义。

---

## Ubuntu Linux 部署

```bash
chmod +x setup_ubuntu.sh
./setup_ubuntu.sh
source .venv/bin/activate

# 可选：仅当需要在 Linux 上直接处理老版 .doc 文件时安装
sudo apt-get install -y libreoffice-writer
```

将客户 Excel `01_基本信息` 中的 `浏览器模式` 设为 `无头后台`，即可直接执行 `python run_excel.py clients/DemoCorp.xlsx`。

---

## 安全与只读保障

1. **严格 UI 写操作黑名单**：`collectors/vsphere_ui/config.py` 内置危险关键词黑名单，拒绝点击任何含 `编辑 / 删除 / 移除 / 重启 / 维护模式 / 迁移 / 重新扫描 / Edit / Delete / Reboot` 等字样的按钮。强烈建议始终使用 **vCenter 只读账号**。
2. **严格只读 API 采集**：`collectors/vmware_api.py` 仅调用 `pyVmomi` 只读属性视图与性能统计接口，不触发任何写操作。
3. **非破坏性文档处理**：源 `.doc`/`.docx` 仅在临时目录中只读转换与编辑，绝不覆盖原文件；若目标文件正被 Word/WPS 打开锁定，自动加时间戳另存。
4. **防泄密 `.gitignore`**：默认屏蔽 `.env`、真实客户 `clients/*.xlsx`、`collectors/.sessions/`、`word/`、`output/`、`*.doc`/`*.docx` 等敏感目录和文件。

---

## 目录结构

```text
vsphere-auto-inspector/
├── run_excel.py                       # ★ Excel 控制台一键总入口
├── 运行巡检.bat                        # ★ Windows 鼠标拖拽 Excel 启动器
├── word_report_filler.py              # ★ 跨客户 Word 洗模板与 VMware 自动填图引擎
├── excel_config.py                    # 4-Sheet Excel 模板生成、解析与 --sync 同步
├── report_builder.py                  # HTML → Playwright A4 PDF 导出器
├── run_inspect.py                     # 原命令行 API → PDF 独立入口
├── collectors/
│   ├── vmware_screenshot.py           # 跨版本 vSphere 只读批量截图入口
│   ├── vmware_api.py                  # pyVmomi 全量只读 API 采集器
│   └── vsphere_ui/                    # 模块化 UI 引擎（config/session/tree/ui/workflows）
├── analyzers/
│   ├── rules_vmware.py                # 确定性规则引擎
│   └── llm_analyst.py                 # 零依赖 OpenAI 兼容大模型分析器
├── clients/
│   └── 示例客户_巡检配置.xlsx          # 脱敏 4-Sheet 示例客户配置
├── examples/
│   └── demo_report_template.docx      # 虚构混合设备示例 Word 模板
├── config/                            # 默认 thresholds.json 与截图配置树
├── prompts/vmware_rubric.md           # 可自定义的 AI 巡检研判规范
├── templates/report.html              # 现代印刷级 A4 PDF 模板
├── tests/                             # 单元测试套件（22 项测试）
├── .env.example                       # 大模型与可选凭证配置模板
├── setup_ubuntu.sh                    # Ubuntu Linux 一键部署脚本
├── README_EN.md                       # English Documentation
└── LICENSE                            # MIT 开源协议
```

---

## 运行单元测试

```bash
python -m unittest discover -s tests -v
```

---

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。欢迎提 Issue、PR，也欢迎点个 Star ⭐ 支持！
