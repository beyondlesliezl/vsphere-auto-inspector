# -*- coding: utf-8 -*-
"""
VMware Excel 控制台一键巡检入口（跨 Windows / Ubuntu Linux）

面向不熟悉命令行与 JSON 的运维同事：所有配置均在单个客户 Excel 中维护，
支持模板生成（--init）、从 vCenter 同步真实主机清单（--sync）以及一键跑完
[按清单截图 -> 全量只读 API 采集 -> 按 Excel 阈值算分 -> 大模型研判 -> 导出 PDF]。

用法示例：
  python run_excel.py clients/DemoCorp.xlsx --init       # 生成空白客户 Excel 模板
  python run_excel.py clients/DemoCorp.xlsx --sync       # 从 vCenter 自动拉取全部群集和主机填入 Sheet 2
  python run_excel.py clients/DemoCorp.xlsx              # 一键巡检（填了 Word 模板则自动截图+填 Word，否则生成 PDF）
  python run_excel.py clients/DemoCorp.xlsx --shots-only # 只执行截图
  python run_excel.py clients/DemoCorp.xlsx --word-only  # 跳过截图，直接复用已有截图目录填进客户 Word 模板
  python run_excel.py clients/DemoCorp.xlsx --report-only --data output/DemoCorp/2026-01-01/inspect_data.json
"""
import argparse
import datetime
import getpass
import json
import os
import re
import sys
from contextlib import contextmanager
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
COLLECTORS_DIR = BASE_DIR / "collectors"
for p in (BASE_DIR, COLLECTORS_DIR):
    if str(p) not in sys.path:
        sys.path.insert(0, str(p))

from analyzers.llm_analyst import analyze  # noqa: E402
from analyzers.rules_vmware import evaluate  # noqa: E402
from collectors.vmware_api import collect_vcenter  # noqa: E402
from collectors.vmware_screenshot import main as screenshot_main  # noqa: E402
from collectors.vsphere_ui.config import sanitize_filename  # noqa: E402
from excel_config import REPORT_MODE_AUTO, create_template, load_excel_config, sync_inventory_to_excel  # noqa: E402
from report_builder import build_report  # noqa: E402
from word_report_filler import (  # noqa: E402
    document_has_vmware_placeholders,
    fill_word_report,
    format_fill_checklist,
)


def _ensure_https(vc_url: str) -> str:
    raw = (vc_url or "").strip()
    if not raw:
        return ""
    return raw if "://" in raw else f"https://{raw}"


def _extract_vc_host(vc_url: str) -> str:
    raw = (vc_url or "").strip()
    raw = re.sub(r"^https?://", "", raw, flags=re.I)
    raw = raw.split("/", 1)[0].split(":", 1)[0]
    return raw.strip().lower()


def resolve_report_actions(basic: dict) -> tuple[bool, bool]:
    """根据 Excel 01_基本信息 中的「报告输出方式」与「Word报告模板」决定是否执行 (填Word, 生成PDF)。"""
    mode = (basic.get("report_mode") or REPORT_MODE_AUTO).strip()
    has_tpl = bool((basic.get("word_template") or "").strip())
    if "仅填充Word" in mode or mode == "填充Word模板":
        return True, False
    if "仅生成PDF" in mode or mode == "生成PDF报告":
        return False, True
    if "都生成" in mode:
        return True, True
    # 默认自动模式：填了 Word 模板就填 Word，未填则走原有 PDF 流程
    return (True, False) if has_tpl else (False, True)


def resolve_vc_shots_root(out_dir: Path, vc_url: str) -> Path:
    """
    计算本次 vCenter 截图目录：
      - 单 vCenter（首次或与已有标记一致）：使用 <out_dir>/shots（兼容既有目录结构）；
      - 同日同一输出目录下跑第 2 套不同地址的 vCenter：自动隔离到 <out_dir>/shots_<vc_host>，
        避免两套 vCenter 恰好都叫 Cluster 时互相覆盖。
    """
    out_dir = Path(out_dir)
    vc_host = _extract_vc_host(vc_url) or "default"
    primary = out_dir / "shots"
    marker = primary / ".vc_source"
    if marker.exists():
        existing = marker.read_text(encoding="utf-8").strip().lower()
        if existing and existing != vc_host:
            iso = out_dir / f"shots_{sanitize_filename(vc_host)}"
            iso.mkdir(parents=True, exist_ok=True)
            (iso / ".vc_source").write_text(vc_host, encoding="utf-8")
            return iso
    primary.mkdir(parents=True, exist_ok=True)
    if not marker.exists():
        marker.write_text(vc_host, encoding="utf-8")
    return primary


def resolve_word_template_path(raw_path: str, excel_path: Path) -> Path:
    p = Path(raw_path.strip().strip('"').strip("'"))
    if p.is_absolute() or p.exists():
        return p
    cand_base = BASE_DIR / p
    if cand_base.exists():
        return cand_base
    cand_rel = excel_path.parent / p
    if cand_rel.exists():
        return cand_rel
    return cand_base


def build_screenshot_argv(excel_cfg: dict, shots_root: Path,
                          custom_cfg_path: Path | None, force: bool = False) -> list[str] | None:
    """将 Excel 配置转换为 vmware_screenshot.py 的标准命令行参数列表；若无需截图返回 None。"""
    basic = excel_cfg["basic"]
    targets = excel_cfg["targets"]
    mode = basic.get("shot_mode", "日常8图")

    if mode == "不截图":
        return None
    if targets["has_rows"] and not targets["hosts"] and not targets["clusters"]:
        return None

    vc_url = _ensure_https(basic.get("vc_url", ""))
    if not vc_url:
        raise ValueError("01_基本信息 中未填写 vCenter地址。")

    argv = ["--vc", vc_url, "--out", str(shots_root)]

    # 截图模式
    if mode == "全量":
        argv.append("--all")
    elif mode == "自定义" and custom_cfg_path is not None:
        argv.extend(["--config", str(custom_cfg_path)])

    # 浏览器运行模式
    bmode = basic.get("browser_mode", "显示窗口")
    if "无头" in bmode:
        argv.append("--headless")
    elif "CDP" in bmode.upper() or "本地Chrome" in bmode:
        argv.extend(["--cdp", "auto"])

    # 目标主机与群集筛选
    if targets["has_rows"]:
        hosts = targets["hosts"]
        clusters = targets["clusters"]
        if hosts and clusters:
            argv.extend(["--only", ",".join(hosts), "--only-clusters", ",".join(clusters), "--clusters"])
        elif hosts:
            argv.extend(["--only", ",".join(hosts), "--no-clusters"])
        elif clusters:
            argv.extend(["--only-clusters", ",".join(clusters), "--clusters-only"])

    if force:
        argv.append("--force")
    return argv


@contextmanager
def _temp_vc_env(user: str, pwd: str):
    """在进程内临时注入 VC_USER / VC_PASS（绝不输出到日志），退出时恢复原环境变量。"""
    old_u = os.environ.get("VC_USER")
    old_p = os.environ.get("VC_PASS")
    try:
        if user:
            os.environ["VC_USER"] = user
        if pwd:
            os.environ["VC_PASS"] = pwd
        yield
    finally:
        if old_u is None:
            os.environ.pop("VC_USER", None)
        else:
            os.environ["VC_USER"] = old_u
        if old_p is None:
            os.environ.pop("VC_PASS", None)
        else:
            os.environ["VC_PASS"] = old_p


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="VMware Excel 客户巡检控制台")
    ap.add_argument("excel", help="客户 Excel 配置文件路径，如 clients/DemoCorp.xlsx")
    ap.add_argument("--init", action="store_true", help="生成新的 4-Sheet 客户 Excel 模板并退出")
    ap.add_argument("--sync", action="store_true", help="从 vCenter 只读拉取全部群集/主机并增量合并到 02_目标清单")
    ap.add_argument("--shots-only", action="store_true", help="只执行浏览器截图，不跑 Word 填图与 PDF 报告")
    ap.add_argument("--word-only", action="store_true", help="跳过截图与 PDF，直接复用已有截图填进客户 Word 模板")
    ap.add_argument("--shots", action="append", default=[],
                    help="指定已有截图目录（可重复传多次以合并多个 vCenter 截图目录），配合 --word-only 使用")
    ap.add_argument("--report-only", action="store_true", help="跳过截图，只执行 API/分析/PDF（可配合 --data 离线重跑）")
    ap.add_argument("--data", help="复用已采集的 inspect_data.json（跳过连 vCenter 拉 API）")
    ap.add_argument("--days", type=int, default=30, help="拉取性能历史天数（默认 30）")
    ap.add_argument("--skip-perf", action="store_true", help="API 采集时跳过 30 天性能历史查询")
    ap.add_argument("--force", action="store_true", help="强制重截当天已存在的截图（填 Word 时强制从原模板重新生成）")
    ap.add_argument("--customer", default="", help="--init 时指定初始客户名称")
    ap.add_argument("--vc", default="", help="--init 时指定初始 vCenter 地址")
    args = ap.parse_args(argv)

    xlsx_path = Path(args.excel)

    if args.init:
        cust = args.customer or xlsx_path.stem.replace("_巡检配置", "")
        out = create_template(xlsx_path, customer_name=cust, vc_url=args.vc)
        print(f"已生成客户巡检 Excel 模板：{out.resolve()}")
        print("下一步：打开 Excel 在「01_基本信息」填好 vCenter地址、只读账密和 Word报告模板，运行 --sync 拉出主机清单。")
        return 0

    if args.sync:
        saved = sync_inventory_to_excel(xlsx_path)
        print(f"已完成清单同步，已写入：{saved.resolve()}")
        print("下一步：打开 Excel 在「02_目标清单」中把不需要截图的主机改为「否」，保存后直接运行本脚本即可。")
        return 0

    cfg = load_excel_config(xlsx_path)
    basic = cfg["basic"]
    targets = cfg["targets"]
    customer = basic["customer_name"]
    today = datetime.date.today().isoformat()

    if basic["out_dir"]:
        out_dir = Path(basic["out_dir"])
    else:
        out_dir = BASE_DIR / "output" / sanitize_filename(customer) / today
    out_dir.mkdir(parents=True, exist_ok=True)

    if args.word_only:
        do_word, do_pdf = True, False
    elif args.report_only:
        do_word, do_pdf = False, True
    else:
        do_word, do_pdf = resolve_report_actions(basic)

    shots_root = resolve_vc_shots_root(out_dir, basic.get("vc_url", ""))
    shots_today_dir = shots_root / today

    # 统一确认一次凭证（避免截图与 API 重复问两遍）
    need_shot = (not args.report_only) and (not args.word_only) and (basic["shot_mode"] != "不截图")
    need_api = do_pdf and (not args.shots_only) and (not args.data)
    need_vc = need_shot or need_api
    vc_user = basic["vc_user"] or os.environ.get("VC_USER", "")
    vc_pass = basic["vc_pass"] or os.environ.get("VC_PASS", "")
    if need_vc and not vc_user and "CDP" not in basic["browser_mode"].upper():
        vc_user = input(f"请输入 {customer} ({basic['vc_url']}) 的 vCenter 只读用户名：").strip()
    if need_vc and not vc_pass and "CDP" not in basic["browser_mode"].upper():
        vc_pass = getpass.getpass("vCenter 密码（输入时不显示）：")

    with _temp_vc_env(vc_user, vc_pass):
        # ---------------- Step 1: 浏览器证据截图 ----------------
        if not args.report_only and not args.word_only:
            custom_cfg_path = None
            if basic["shot_mode"] == "自定义":
                custom_cfg_path = out_dir / "_excel_shot_config.json"
                custom_cfg_path.write_text(json.dumps(cfg["shot_config"], ensure_ascii=False, indent=2), encoding="utf-8")

            shot_argv = build_screenshot_argv(cfg, shots_root, custom_cfg_path, force=args.force)
            if shot_argv is None:
                print("[截图] 根据 Excel 配置（不截图或目标清单全为否），已跳过。")
            else:
                if not targets["has_rows"]:
                    print("提示：02_目标清单 为空，默认截取全部主机（推荐运行 --sync 自动填入主机列表）。")
                print(f"[截图] 开始执行截图（模式={basic['shot_mode']}，主机={len(targets['hosts'])}，群集={len(targets['clusters'])}）……")
                rc = screenshot_main(shot_argv)
                if rc != 0:
                    print(f"警告：截图阶段返回状态码 {rc}，继续执行后续流程……")
        elif args.word_only:
            print("[截图] 已指定 --word-only，跳过浏览器截图，直接复用已有截图。")
        else:
            print("[截图] 已指定 --report-only，跳过截图阶段。")

        if args.shots_only:
            print(f"完成（仅截图模式）。截图目录：{shots_today_dir.resolve()}")
            return 0

        # ---------------- Step 1.5: 填充客户 Word 巡检报告 ----------------
        word_rep = None
        if do_word:
            raw_tpl = (basic.get("word_template") or "").strip()
            if not raw_tpl:
                raise ValueError("当前输出方式需要填充 Word，但 01_基本信息 中未填写「Word报告模板」路径。")
            tpl_path = resolve_word_template_path(raw_tpl, xlsx_path)
            if not tpl_path.exists():
                raise FileNotFoundError(f"找不到 Word 报告模板：{tpl_path}")

            out_word = out_dir / f"{sanitize_filename(customer)}_巡检报告_{today}.docx"

            # 收集本次要用于填图的截图目录
            if args.shots:
                shot_dirs_for_word = [Path(s) for s in args.shots]
            elif args.word_only:
                # 独立 --word-only 且未指定 --shots：自动汇聚 out_dir 下全部 shots / shots_* 目录
                found = [d for d in sorted(out_dir.iterdir()) if d.is_dir() and (d.name == "shots" or d.name.startswith("shots_"))]
                shot_dirs_for_word = found or [shots_root]
            else:
                shot_dirs_for_word = [shots_today_dir if shots_today_dir.exists() else shots_root]

            # 同日多 vCenter 自动增量续填：若当日半成品已存在且仍含【VMware自动填图】占位符，在其基础上续填
            remaining_ph = 0 if args.force else document_has_vmware_placeholders(out_word)
            if remaining_ph > 0:
                print(f"[Word填图] 检测到当日半成品 {out_word.name} 仍有 {remaining_ph} 处【VMware自动填图】，本次将在其基础上增量续填……")
                word_src = out_word
                allow_overwrite_out = True
            else:
                print(f"[Word填图] 使用模板 {tpl_path.name} 自动填充 VMware 截图……")
                word_src = tpl_path
                allow_overwrite_out = False

            word_rep = fill_word_report(
                word_src,
                shot_dirs_for_word,
                out_word,
                aliases=targets.get("aliases"),
                allow_overwrite_output=allow_overwrite_out,
            )
            print(format_fill_checklist(word_rep))

        if not do_pdf:
            print("\n================ Word 自动填图完成 ================")
            print(f"配置文件：{xlsx_path.resolve()}")
            if word_rep:
                print(f"Word报告：{word_rep.output_path.resolve()}")
                if word_rep.checklist_path:
                    print(f"核对清单：{word_rep.checklist_path.resolve()}")
            return 0

        # ---------------- Step 2: 全量只读 API 采集 ----------------
        if args.data:
            data_path = Path(args.data)
            data = json.loads(data_path.read_text(encoding="utf-8"))
            print(f"[2/5] 复用已有巡检数据：{data_path}")
        else:
            if not basic["vc_url"]:
                raise ValueError("01_基本信息 中未填写 vCenter地址，无法采集 API 数据。")
            if not vc_user:
                vc_user = input("vCenter 只读用户名：").strip()
            if not vc_pass:
                vc_pass = getpass.getpass("vCenter 密码（输入时不显示）：")
            print(f"[2/5] 通过 pyVmomi 全量只读采集 vCenter ({basic['vc_url']}) 数据……")
            data = collect_vcenter(basic["vc_url"], vc_user, vc_pass, days=args.days, skip_perf=args.skip_perf)
            data_path = out_dir / "inspect_data.json"
            data_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    # ---------------- Step 3: 确定性规则引擎（使用 Excel Sheet 4 阈值） ----------------
    print("[3/5] 使用 Excel「04_告警阈值」执行确定性规则引擎核查……")
    findings = evaluate(data, cfg["thresholds"])
    findings_path = out_dir / "findings.json"
    findings_path.write_text(json.dumps(findings, ensure_ascii=False, indent=2), encoding="utf-8")

    # ---------------- Step 4: 大模型研判（按 Excel 启用大模型开关） ----------------
    print("[4/5] 生成巡检分析结论……")
    rubric_path = BASE_DIR / "prompts" / "vmware_rubric.md"
    analysis = analyze(findings, rubric_path, no_llm=not basic["use_llm"])
    analysis_path = out_dir / "analysis.json"
    analysis_path.write_text(json.dumps(analysis, ensure_ascii=False, indent=2), encoding="utf-8")

    # ---------------- Step 5: 装配 HTML & 导出 A4 PDF ----------------
    print("[5/5] 装配 HTML 并导出 A4 PDF 报告……")
    pdf_name = f"{sanitize_filename(customer)}_VMware巡检报告_{today}.pdf"
    shots_for_report = shots_today_dir if shots_today_dir.exists() else (shots_root if shots_root.exists() else None)
    sw_dir = Path(basic["switch_logs"]) if basic["switch_logs"] else None
    out_html, out_pdf = build_report(
        findings_path,
        analysis_path,
        out_dir / pdf_name,
        customer_name=customer,
        shots_dir=shots_for_report,
        switch_logs_dir=sw_dir,
    )

    print("\n================ Excel 控制台巡检完成 ================")
    print(f"配置文件：{xlsx_path.resolve()}")
    if word_rep:
        print(f"Word报告：{word_rep.output_path.resolve()}")
        if word_rep.checklist_path:
            print(f"核对清单：{word_rep.checklist_path.resolve()}")
    print(f"原始数据：{data_path.resolve()}")
    print(f"事实评分：{findings_path.resolve()}")
    print(f"分析结论：{analysis_path.resolve()}（来源：{analysis.get('source')}）")
    print(f"HTML报告：{out_html}")
    print(f"PDF 报告：{out_pdf}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
