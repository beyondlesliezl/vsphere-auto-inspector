# -*- coding: utf-8 -*-
"""
VMware 巡检大模型分析器（兼容本地部署 OpenAI 格式 API，支持 --no-llm 降级兜底）

读取 findings.json + prompts/vmware_rubric.md，调用本地/内网大模型 API 生成结构化
analysis.json；如果传了 --no-llm 或 API 不可用，自动降级为确定性规则模板生成结论，
保证报告流水线 100% 不中断。
"""
import argparse
import json
import os
import re
import sys
from pathlib import Path

try:
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).resolve().parent.parent / ".env")
except Exception:
    pass


def build_fallback_analysis(findings: dict) -> dict:
    """无大模型时的确定性兜底分析（纯规则生成，清晰准确）。"""
    sc = findings.get("summary_counts", {})
    vc = findings.get("vcenter", {})
    overall_map = {"PASS": "良好（未发现异常）", "WARN": "总体平稳（存在需关注隐患）", "FAIL": "存在高危异常（需尽快处理）"}
    overall_cn = overall_map.get(findings.get("overall_status", "PASS"), "平稳")

    exec_sum = (
        f"本次对 vCenter（{vc.get('address', '')}，版本 {vc.get('version', '')}）下共 "
        f"{sc.get('clusters', 0)} 个群集、{sc.get('hosts', 0)} 台 ESXi 主机（在线 {sc.get('hosts_connected', 0)} 台）、"
        f"{sc.get('datastores', 0)} 个数据存储及 {sc.get('vms_total', 0)} 台虚拟机（开机 {sc.get('vms_powered_on', 0)} 台）"
        f"进行了全面只读巡检。当前虚拟化平台整体健康状态为：{overall_cn}，"
        f"共检出严重异常（FAIL）{sc.get('fail_count', 0)} 项、关注隐患（WARN）{sc.get('warn_count', 0)} 项。"
    )

    recs = []
    for iss in findings.get("issues", [])[:6]:
        recs.append({
            "priority": "高" if iss["severity"] == "FAIL" else "中",
            "title": f"[{iss['category']}] {iss['target']} - {iss['item']}",
            "detail": f"{iss['detail']} {iss['suggestion']}",
        })
    if not recs:
        recs.append({
            "priority": "低",
            "title": "持续保持例行月度巡检",
            "detail": "当前各项核心指标均在安全阈值范围内，建议继续保持月度例行巡检与备份验证。",
        })

    host_conclusions = {}
    for h in findings.get("hosts", []):
        cpu_s = f"CPU 均值 {h['cpu_avg_pct']}%" if h.get("cpu_avg_pct") is not None else f"CPU 当前 {h.get('cpu_current_pct', '-')}%"
        mem_s = f"内存均值 {h['mem_avg_pct']}%" if h.get("mem_avg_pct") is not None else f"内存当前 {h.get('mem_current_pct', '-')}%"
        if h["status"] == "PASS":
            host_conclusions[h["name"]] = f"主机运行平稳（{cpu_s}，{mem_s}），连接与基础配置均正常。"
        else:
            host_conclusions[h["name"]] = f"存在需关注项：{'；'.join(h.get('notes', []))}（{cpu_s}，{mem_s}）。"

    high_ds = [d for d in findings.get("datastores", []) if d["status"] != "PASS"]
    if high_ds:
        ds_text = "以下数据存储存在容量或可访问性风险：" + "、".join(
            f"{d['name']}（已用 {d['used_pct']}%，剩余 {d['free_gb']} GB）" for d in high_ds[:6]
        ) + "，建议及时清理快照或规划扩容。"
    else:
        ds_text = f"全部 {sc.get('datastores', 0)} 个数据存储均处于可访问状态，容量使用率均在安全阈值内。"

    vm_text = (
        f"共纳管 {sc.get('vms_total', 0)} 台虚拟机（开机 {sc.get('vms_powered_on', 0)} 台，关机 {sc.get('vms_powered_off', 0)} 台）。"
        f"检出长期快照 {sc.get('old_snapshot_count', 0)} 个、VMware Tools 异常 {sc.get('tools_issue_count', 0)} 台、"
        f"仍挂载 ISO 光盘 {sc.get('iso_mounted_count', 0)} 台，建议结合业务窗口统一治理。"
    )

    return {
        "source": "rule_fallback",
        "executive_summary": exec_sum,
        "top_recommendations": recs,
        "host_conclusions": host_conclusions,
        "storage_conclusion": ds_text,
        "vm_conclusion": vm_text,
    }


def extract_json_block(text: str) -> dict:
    text = text.strip()
    m = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", text, re.S)
    if m:
        text = m.group(1)
    return json.loads(text)


def call_llm(findings: dict, rubric_path: Path, base_url: str, api_key: str, model: str) -> dict:
    """使用 Python 标准库 urllib 直接请求 OpenAI 兼容 /chat/completions 接口（零第三方 HTTP 依赖冲突）。"""
    import urllib.request

    rubric = rubric_path.read_text(encoding="utf-8")
    payload = json.dumps(findings, ensure_ascii=False)
    endpoint = base_url.rstrip("/")
    if not endpoint.endswith("/chat/completions"):
        endpoint += "/chat/completions"

    body = json.dumps({
        "model": model,
        "temperature": 0.2,
        "messages": [
            {"role": "system", "content": rubric},
            {"role": "user", "content": f"请严格依据以下 VMware 巡检事实表 findings.json 输出巡检分析 JSON：\n\n{payload}"},
        ],
    }, ensure_ascii=False).encode("utf-8")

    req = urllib.request.Request(
        endpoint,
        data=body,
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=120) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    raw = data["choices"][0]["message"]["content"] or ""
    parsed = extract_json_block(raw)
    parsed["source"] = f"llm:{model}"
    return parsed


def analyze(findings: dict, rubric_path: Path, no_llm: bool = False,
            base_url: str = "", api_key: str = "", model: str = "") -> dict:
    if no_llm:
        print("分析模式：纯规则引擎兜底（--no-llm）")
        return build_fallback_analysis(findings)

    url = base_url or os.environ.get("LLM_BASE_URL", "")
    key = api_key or os.environ.get("LLM_API_KEY", "local-key")
    mdl = model or os.environ.get("LLM_MODEL", "")
    if not url or not mdl:
        print("提示：未配置 LLM_BASE_URL / LLM_MODEL，自动降级为纯规则引擎结论。")
        return build_fallback_analysis(findings)

    try:
        print(f"正在调用大模型 API（{url} | model={mdl}）生成巡检研判……")
        return call_llm(findings, rubric_path, url, key, mdl)
    except Exception as e:
        print(f"警告：大模型 API 调用失败（{e}），已自动降级为纯规则引擎结论。")
        return build_fallback_analysis(findings)


def main():
    ap = argparse.ArgumentParser(description="VMware 巡检大模型分析器")
    ap.add_argument("--findings", required=True, help="rules_vmware.py 生成的 findings.json")
    ap.add_argument("--rubric", default=str(Path(__file__).resolve().parent.parent / "prompts" / "vmware_rubric.md"))
    ap.add_argument("--out", default="analysis.json", help="输出 analysis.json 路径")
    ap.add_argument("--no-llm", action="store_true", help="不调用大模型，使用规则引擎兜底生成结论")
    ap.add_argument("--base-url", default="", help="覆盖 .env 中的 LLM_BASE_URL")
    ap.add_argument("--api-key", default="", help="覆盖 .env 中的 LLM_API_KEY")
    ap.add_argument("--model", default="", help="覆盖 .env 中的 LLM_MODEL")
    args = ap.parse_args()

    findings = json.loads(Path(args.findings).read_text(encoding="utf-8"))
    res = analyze(findings, Path(args.rubric), no_llm=args.no_llm,
                  base_url=args.base_url, api_key=args.api_key, model=args.model)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"巡检分析结论已保存：{out.resolve()}（来源：{res.get('source')}）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
