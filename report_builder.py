# -*- coding: utf-8 -*-
"""
模块化巡检报告生成器（HTML → Playwright 无头导出 A4 PDF，跨 Windows / Ubuntu Linux）

输入：
  - findings.json（规则引擎事实表）
  - analysis.json（大模型/规则引擎结论）
  - 可选 --shots <截图目录>（自动扫描每台主机下的 01~08 核心巡检证据图嵌入报告）
  - 可选 --switch-logs <交换机CLI文本目录>（自动将 .txt 渲染为黑底白字终端块）
输出：
  - 完整可预览的 report.html + 印刷级 A4 PDF（report.pdf）
"""
import argparse
import datetime
import json
import sys
from pathlib import Path

from jinja2 import Environment, FileSystemLoader
from playwright.sync_api import sync_playwright

CORE_SHOT_ORDER = [
    ("01_摘要", "01 摘要信息"),
    ("02_虚拟机", "02 虚拟机列表"),
    ("03_时间配置", "03 时间配置 (NTP)"),
    ("04_CPU使用情况", "04 CPU 使用情况 (近一月)"),
    ("05_内存使用情况", "05 内存使用情况 (近一月)"),
    ("06_网络使用情况", "06 网络使用情况 (近一月)"),
    ("07_数据存储情况", "07 数据存储情况 (实时)"),
    ("08_硬件状态", "08 硬件运行状况"),
]


def scan_host_shots(shots_root: Path | None) -> dict[str, list[dict]]:
    """扫描截图根目录，返回 {host_name_lower: [{label, uri}, ...]}。"""
    if not shots_root or not shots_root.exists():
        return {}
    host_dirs: dict[str, Path] = {}
    for png in shots_root.rglob("01_摘要.png"):
        host_dirs[png.parent.name.lower()] = png.parent
    # 如果某些主机没有 01_摘要.png，也尝试匹配其他 0?_*.png
    for png in shots_root.rglob("0?_*.png"):
        if png.name.startswith("_"):
            continue
        host_dirs.setdefault(png.parent.name.lower(), png.parent)

    result: dict[str, list[dict]] = {}
    for hkey, hdir in host_dirs.items():
        items = []
        for prefix, label in CORE_SHOT_ORDER:
            exact = hdir / f"{prefix}.png"
            if exact.exists():
                items.append({"label": label, "uri": exact.resolve().as_uri()})
        if items:
            result[hkey] = items
    return result


def scan_switch_logs(sw_dir: Path | None) -> list[dict]:
    """扫描交换机 CLI 输出 .txt 文件，供模板渲染为黑底白字终端块。"""
    if not sw_dir or not sw_dir.exists():
        return []
    logs = []
    for txt in sorted(sw_dir.glob("*.txt")):
        content = txt.read_text(encoding="utf-8", errors="replace").strip()
        if content:
            logs.append({"title": txt.name, "content": content[:8000]})
    return logs


def build_report(findings_path: Path, analysis_path: Path, out_pdf: Path,
                 customer_name: str = "客户虚拟化平台",
                 shots_dir: Path | None = None,
                 switch_logs_dir: Path | None = None,
                 template_dir: Path | None = None) -> tuple[Path, Path]:
    findings = json.loads(findings_path.read_text(encoding="utf-8"))
    analysis = json.loads(analysis_path.read_text(encoding="utf-8"))

    tpl_dir = template_dir or (Path(__file__).resolve().parent / "templates")
    env = Environment(loader=FileSystemLoader(str(tpl_dir)), autoescape=True)
    tpl = env.get_template("report.html")

    now = datetime.datetime.now()
    html_str = tpl.render(
        customer_name=customer_name,
        report_date=now.strftime("%Y-%m-%d"),
        generated_at=now.strftime("%Y-%m-%d %H:%M:%S"),
        findings=findings,
        analysis=analysis,
        host_shots=scan_host_shots(shots_dir),
        switch_logs=scan_switch_logs(switch_logs_dir),
    )

    out_pdf = out_pdf.resolve()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    out_html = out_pdf.with_suffix(".html")
    out_html.write_text(html_str, encoding="utf-8")

    with sync_playwright() as p:
        try:
            browser = p.chromium.launch(channel="chrome", headless=True)
        except Exception:
            browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        page.goto(out_html.as_uri(), wait_until="networkidle")
        pdf_kwargs = dict(
            format="A4",
            print_background=True,
            margin={"top": "12mm", "bottom": "14mm", "left": "10mm", "right": "10mm"},
        )
        try:
            page.pdf(path=str(out_pdf), **pdf_kwargs)
        except PermissionError:
            alt_pdf = out_pdf.with_name(f"{out_pdf.stem}_{now.strftime('%H%M%S')}{out_pdf.suffix}")
            print(f"提示：{out_pdf.name} 正被其他程序打开占用，已自动另存为：{alt_pdf.name}")
            page.pdf(path=str(alt_pdf), **pdf_kwargs)
            out_pdf = alt_pdf
        browser.close()

    return out_html, out_pdf


def main():
    ap = argparse.ArgumentParser(description="生成 VMware 巡检 HTML & PDF 报告")
    ap.add_argument("--findings", required=True, help="findings.json 路径")
    ap.add_argument("--analysis", required=True, help="analysis.json 路径")
    ap.add_argument("--shots", help="可选：证据截图根目录（如 巡检截图/2026-11-27）")
    ap.add_argument("--switch-logs", help="可选：交换机 CLI 输出 .txt 目录（自动渲染黑底白字终端块）")
    ap.add_argument("--customer", default="企业客户", help="报告封面客户名称")
    ap.add_argument("--out", default="VMware巡检报告.pdf", help="输出 PDF 路径")
    args = ap.parse_args()

    out_html, out_pdf = build_report(
        Path(args.findings),
        Path(args.analysis),
        Path(args.out),
        customer_name=args.customer,
        shots_dir=Path(args.shots) if args.shots else None,
        switch_logs_dir=Path(args.switch_logs) if args.switch_logs else None,
    )
    print(f"HTML 报告：{out_html}")
    print(f"PDF  报告：{out_pdf}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
