# -*- coding: utf-8 -*-
"""
VMware 一键全自动巡检总入口（跨 Windows / Ubuntu Linux）

流水线：
  Step 1. 数据采集（pyVmomi 严格只读 API -> inspect_data.json，或传 --data 复用已有文件）
  Step 2. 规则引擎（rules_vmware.py -> findings.json，100% 确定性算分）
  Step 3. 大模型研判（llm_analyst.py -> analysis.json，支持 --no-llm 降级）
  Step 4. 报告装配与导出（report_builder.py -> report.html + report.pdf，自动嵌入证据截图与交换机终端日志）

用法示例：
  # 1) 全自动采集 + 本地大模型分析 + 嵌入已有截图 -> 输出 PDF
  python run_inspect.py --vc 192.168.10.10 --customer "DemoCorp" --shots output/shots/2026-01-01

  # 2) 仅基于已有 inspect_data.json 重新分析并生成 PDF（不连 vCenter）
  python run_inspect.py --data output/2026-01-01/inspect_data.json --customer "DemoCorp" --no-llm
"""
import argparse
import datetime
import getpass
import json
import os
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR))

from analyzers.llm_analyst import analyze
from analyzers.rules_vmware import evaluate
from collectors.vmware_api import collect_vcenter
from report_builder import build_report


def main():
    ap = argparse.ArgumentParser(description="VMware 一键自动化巡检与 PDF 报告生成")
    ap.add_argument("--vc", help="vCenter IP 或 URL（若传了 --data 则可省略）")
    ap.add_argument("--user", help="vCenter 只读用户名（也可用环境变量 VC_USER）")
    ap.add_argument("--days", type=int, default=30, help="拉取性能历史天数（默认 30）")
    ap.add_argument("--skip-perf", action="store_true", help="跳过性能历史查询")
    ap.add_argument("--data", help="复用已采集的 inspect_data.json（跳过 Step 1）")

    ap.add_argument("--customer", default="企业客户", help="报告封面客户名称")
    ap.add_argument("--shots", help="证据截图目录（由 collectors/vmware_screenshot.py 生成）")
    ap.add_argument("--switch-logs", help="可选：交换机 CLI 输出 .txt 目录")
    ap.add_argument("--thresholds", default=str(BASE_DIR / "config" / "thresholds.json"))
    ap.add_argument("--rubric", default=str(BASE_DIR / "prompts" / "vmware_rubric.md"))

    ap.add_argument("--no-llm", action="store_true", help="不调大模型 API，直接用规则引擎生成结论")
    ap.add_argument("--llm-base-url", default="", help="覆盖 .env 中的 LLM_BASE_URL")
    ap.add_argument("--llm-api-key", default="", help="覆盖 .env 中的 LLM_API_KEY")
    ap.add_argument("--llm-model", default="", help="覆盖 .env 中的 LLM_MODEL")
    ap.add_argument("--out-dir", default=str(BASE_DIR / "output" / datetime.date.today().isoformat()))
    args = ap.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    # Step 1: 数据采集
    if args.data:
        data_path = Path(args.data)
        data = json.loads(data_path.read_text(encoding="utf-8"))
        print(f"[1/4] 复用已有巡检数据：{data_path}")
    else:
        if not args.vc:
            ap.error("未传 --data 时必须提供 --vc 参数")
        user = args.user or os.environ.get("VC_USER") or input("vCenter 只读用户名：").strip()
        pwd = os.environ.get("VC_PASS") or getpass.getpass("vCenter 密码（输入时不显示）：")
        print(f"[1/4] 正在采集 vCenter ({args.vc}) 数据……")
        data = collect_vcenter(args.vc, user, pwd, days=args.days, skip_perf=args.skip_perf)
        data_path = out_dir / "inspect_data.json"
        data_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    # Step 2: 规则引擎
    print("[2/4] 执行确定性规则引擎核查……")
    thresholds = json.loads(Path(args.thresholds).read_text(encoding="utf-8"))
    findings = evaluate(data, thresholds)
    findings_path = out_dir / "findings.json"
    findings_path.write_text(json.dumps(findings, ensure_ascii=False, indent=2), encoding="utf-8")

    # Step 3: 大模型研判（自动降级兜底）
    print("[3/4] 生成巡检分析结论……")
    analysis = analyze(
        findings,
        Path(args.rubric),
        no_llm=args.no_llm,
        base_url=args.llm_base_url,
        api_key=args.llm_api_key,
        model=args.llm_model,
    )
    analysis_path = out_dir / "analysis.json"
    analysis_path.write_text(json.dumps(analysis, ensure_ascii=False, indent=2), encoding="utf-8")

    # Step 4: 生成 HTML & PDF
    print("[4/4] 装配 HTML 并导出 A4 PDF 报告……")
    pdf_name = f"{args.customer}_VMware巡检报告_{datetime.date.today().isoformat()}.pdf"
    out_html, out_pdf = build_report(
        findings_path,
        analysis_path,
        out_dir / pdf_name,
        customer_name=args.customer,
        shots_dir=Path(args.shots) if args.shots else None,
        switch_logs_dir=Path(args.switch_logs) if args.switch_logs else None,
    )
    print("\n================ 巡检流水线完成 ================")
    print(f"原始数据：{data_path.resolve()}")
    print(f"事实评分：{findings_path.resolve()}")
    print(f"分析结论：{analysis_path.resolve()}（来源：{analysis.get('source')}）")
    print(f"HTML报告：{out_html}")
    print(f"PDF 报告：{out_pdf}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
