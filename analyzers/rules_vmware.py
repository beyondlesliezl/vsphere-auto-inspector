# -*- coding: utf-8 -*-
"""
VMware 确定性巡检规则引擎（100% 零幻觉）

读取 collectors/vmware_api.py 产出的 inspect_data.json 和 config/thresholds.json，
对群集、主机、数据存储、虚拟机逐项执行硬指标核查，输出标准化的 findings.json。
"""
import argparse
import json
import sys
from pathlib import Path

SEVERITY_ORDER = {"FAIL": 3, "WARN": 2, "PASS": 1}


def worst(a: str, b: str) -> str:
    return a if SEVERITY_ORDER.get(a, 0) >= SEVERITY_ORDER.get(b, 0) else b


def evaluate(data: dict, thresholds: dict) -> dict:
    th_h = thresholds.get("host", {})
    th_ds = thresholds.get("datastore", {})
    th_vm = thresholds.get("vm", {})
    th_cl = thresholds.get("cluster", {})

    issues = []  # 全局异常/关注清单（按严重度排序）
    host_reports = []
    cluster_reports = []
    ds_reports = []

    def add_issue(severity: str, category: str, target: str, item: str, detail: str, suggestion: str):
        issues.append({
            "severity": severity,  # FAIL / WARN
            "category": category,  # 群集 / 主机 / 存储 / 虚拟机
            "target": target,
            "item": item,
            "detail": detail,
            "suggestion": suggestion,
        })

    # 预先收集各群集下属主机/虚拟机已触发的警报指纹，用于兼容旧 inspect_data.json 去除群集冒泡重复警报
    child_alarm_keys_by_cluster: dict[str, set[tuple[str, str]]] = {}
    for h in data.get("hosts", []):
        cl_k = h.get("cluster", "")
        for al in h.get("alarms", []):
            child_alarm_keys_by_cluster.setdefault(cl_k, set()).add((al.get("alarm", ""), al.get("status", "")))
    for vm in data.get("vms", []):
        cl_k = vm.get("cluster", "")
        for al in vm.get("alarms", []):
            child_alarm_keys_by_cluster.setdefault(cl_k, set()).add((al.get("alarm", ""), al.get("status", "")))

    def _is_sys_vm(vm_obj: dict) -> bool:
        return bool(vm_obj.get("is_system_vm")) or str(vm_obj.get("name", "")).startswith("vCLS-")

    all_vms = data.get("vms", [])
    biz_vms = [v for v in all_vms if not _is_sys_vm(v)]
    vcls_vm_count = len(all_vms) - len(biz_vms)

    # 预先统计每台主机下属业务虚拟机的开机/关机/异常数（自动排除 vSphere 7/8 vCLS-* 系统代理虚机）
    host_vm_stats: dict[str, dict] = {}
    for vm in biz_vms:
        hn = vm.get("host", "")
        st_box = host_vm_stats.setdefault(hn, {"on": 0, "off": 0, "abnormal": 0})
        if (vm.get("power_state") or "").lower() == "poweredon":
            st_box["on"] += 1
        else:
            st_box["off"] += 1
        vm_bad = (
            (vm.get("overall_status") or "").lower() in ("red", "yellow")
            or bool(vm.get("alarms"))
            or (vm.get("connection_state") or "").lower() in ("orphaned", "inaccessible", "invalid")
        )
        if vm_bad:
            st_box["abnormal"] += 1

    # ---------------- 1. 群集检查 ----------------
    for cl in data.get("clusters", []):
        st = "PASS"
        notes = []
        name = cl["name"]
        child_keys = child_alarm_keys_by_cluster.get(name, set())
        # 过滤掉已由下属主机/虚拟机上报的冒泡重复警报
        own_alarms = [
            al for al in cl.get("alarms", [])
            if (al.get("alarm", ""), al.get("status", "")) not in child_keys
        ]
        if cl.get("overall_status", "").lower() in ("red", "yellow") and own_alarms:
            sev = "FAIL" if cl["overall_status"].lower() == "red" else "WARN"
            st = worst(st, sev)
            notes.append(f"群集状态 {cl['overall_status']}")
        for al in own_alarms:
            sev = "FAIL" if al.get("status", "").lower() == "red" else "WARN"
            st = worst(st, sev)
            add_issue(sev, "群集", name, "群集触发警报", f"警报：{al['alarm']}（{al['status']}）", "登录 vCenter 核查并确认该群集级警报根因。")
        if th_cl.get("warn_ha_disabled", True) and not cl.get("ha_enabled", False) and cl.get("num_hosts", 0) >= 2:
            st = worst(st, "WARN")
            notes.append("vSphere HA 未开启")
            add_issue("WARN", "群集", name, "高可用未开启", f"群集下有 {cl['num_hosts']} 台主机但 vSphere HA 关闭。", "建议评估开启 vSphere HA 以保障主机宕机时虚拟机自动切换。")
        if th_cl.get("warn_drs_disabled", False) and not cl.get("drs_enabled", False) and cl.get("num_hosts", 0) >= 2:
            st = worst(st, "WARN")
            notes.append("vSphere DRS 未开启")
            add_issue("WARN", "群集", name, "DRS 未开启", "vSphere DRS 当前为关闭状态。", "建议按许可情况评估开启 DRS 实现负载均衡。")

        cluster_reports.append({
            "name": name,
            "status": st,
            "num_hosts": cl.get("num_hosts", 0),
            "num_effective_hosts": cl.get("num_effective_hosts", 0),
            "total_mem_gb": cl.get("total_mem_gb", 0),
            "ha_enabled": cl.get("ha_enabled", False),
            "drs_enabled": cl.get("drs_enabled", False),
            "evc_mode": cl.get("evc_mode", ""),
            "alarm_count": len(own_alarms),
            "notes": notes or ["运行正常"],
        })

    # ---------------- 2. 主机检查 ----------------
    for h in data.get("hosts", []):
        st = "PASS"
        notes = []
        name = h["name"]
        conn = (h.get("connection_state") or "").lower()
        if conn != "connected":
            st = worst(st, "FAIL")
            notes.append(f"连接异常({h.get('connection_state')})")
            add_issue("FAIL", "主机", name, "主机连接状态异常", f"当前连接状态为 {h.get('connection_state')}。", "立即检查主机管理网络、hostd/vpxa 服务及带外管理(iLO/iDRAC)状态。")
        if h.get("in_maintenance_mode"):
            st = worst(st, "WARN")
            notes.append("处于维护模式")
            add_issue("WARN", "主机", name, "维护模式", "主机当前处于维护模式。", "确认是否为计划内维护，如已结束请退出维护模式。")

        # 警报与硬件运行状况
        for al in h.get("alarms", []):
            sev = "FAIL" if al.get("status", "").lower() == "red" else "WARN"
            st = worst(st, sev)
            notes.append(f"警报:{al['alarm']}")
            add_issue(sev, "主机", name, "主机触发警报", f"{al['alarm']}（{al['status']}）", "结合硬件日志与事件排查警报原因。")
        for hw_al in h.get("hardware_alerts", []):
            sev = "FAIL" if hw_al.get("status", "").lower() == "red" else "WARN"
            st = worst(st, sev)
            notes.append(f"硬件异常:{hw_al['name']}")
            add_issue(sev, "主机", name, "硬件传感器告警", f"{hw_al['name']} 状态 {hw_al['status']}：{hw_al.get('summary','')}", "登录服务器带外管理(iLO/iDRAC/BMC)确认具体硬件故障并报修。")

        # NTP / PTP 时间同步
        ntp = h.get("ntp", {})
        proto = (ntp.get("protocol") or "ntp").lower()
        if th_h.get("require_ntp_running", True):
            if ntp.get("running") is False:
                st = worst(st, "WARN")
                notes.append(f"{proto.upper()}服务未运行")
                add_issue("WARN", "主机", name, "时间同步异常", f"{proto.upper()} 时间同步服务未运行（策略:{ntp.get('policy')}，服务器:{ntp.get('servers')}）。", "建议配置内网时间源并将时间同步服务设为随主机启动。")
            elif proto == "ntp" and not ntp.get("servers"):
                st = worst(st, "WARN")
                notes.append("未配置NTP服务器")
                add_issue("WARN", "主机", name, "未配置 NTP 服务器", "主机未配置任何 NTP 时间源。", "建议配置统一的内网 NTP 时间服务器防止时钟漂移。")

        # 性能指标（优先使用近 30 天均值/峰值，若无历史则回退到当前值）
        perf = h.get("perf_period") or {}
        cpu_avg = (perf.get("cpu_usage_pct") or {}).get("avg")
        cpu_max = (perf.get("cpu_usage_pct") or {}).get("max")
        mem_avg = (perf.get("mem_usage_pct") or {}).get("avg")
        mem_max = (perf.get("mem_usage_pct") or {}).get("max")
        cpu_check = cpu_avg if cpu_avg is not None else h.get("cpu_current_pct")
        mem_check = mem_avg if mem_avg is not None else h.get("mem_current_pct")

        if cpu_check is not None:
            if cpu_check >= th_h.get("cpu_avg_fail_pct", 85):
                st = worst(st, "FAIL")
                notes.append(f"CPU均值过高({cpu_check}%)")
                add_issue("FAIL", "主机", name, "CPU 使用率过高", f"CPU 均值达 {cpu_check}%（峰值 {cpu_max}%），超过严重阈值 {th_h.get('cpu_avg_fail_pct', 85)}%。", "排查高负载虚拟机并考虑跨主机迁移或扩容。")
            elif cpu_check >= th_h.get("cpu_avg_warn_pct", 70):
                st = worst(st, "WARN")
                notes.append(f"CPU均值偏高({cpu_check}%)")
                add_issue("WARN", "主机", name, "CPU 使用率偏高", f"CPU 均值达 {cpu_check}%（峰值 {cpu_max}%）。", "持续关注 CPU 趋势，必要时均衡虚拟机负载。")

        if mem_check is not None:
            if mem_check >= th_h.get("mem_avg_fail_pct", 88):
                st = worst(st, "FAIL")
                notes.append(f"内存均值过高({mem_check}%)")
                add_issue("FAIL", "主机", name, "内存使用率过高", f"内存均值达 {mem_check}%（峰值 {mem_max}%），超过严重阈值 {th_h.get('mem_avg_fail_pct', 88)}%。", "避免发生宿主机内存交换(Swap)，建议迁移部分高内存虚拟机或扩容内存。")
            elif mem_check >= th_h.get("mem_avg_warn_pct", 75):
                st = worst(st, "WARN")
                notes.append(f"内存均值偏高({mem_check}%)")
                add_issue("WARN", "主机", name, "内存使用率偏高", f"内存均值达 {mem_check}%（峰值 {mem_max}%）。", "关注内存增长趋势，预留 HA 故障切换所需余量。")

        # 运行时长（uptime_warn_days <= 0 表示不触发告警，仅作为信息展示）
        up = h.get("uptime_days")
        up_limit = th_h.get("uptime_warn_days") or 0
        if up is not None and up_limit > 0 and up >= up_limit:
            st = worst(st, "WARN")
            notes.append(f"连续运行{up}天")
            add_issue("WARN", "主机", name, "主机长时间未重启", f"已连续运行 {up} 天（超过 {up_limit} 天）。", "建议结合安全补丁窗口评估滚动维护与更新。")

        # 网络冗余与存储死路径
        if th_h.get("require_dual_uplink", True):
            for vs in (h.get("network") or {}).get("vswitches", []):
                if vs.get("uplink_count", 0) == 1:
                    st = worst(st, "WARN")
                    notes.append(f"{vs['name']}单上行链路")
                    add_issue("WARN", "主机", name, "虚拟交换机单上行链路", f"标准交换机 {vs['name']} 仅绑定 1 块物理网卡({vs.get('uplinks')})，无网卡冗余。", "建议为承载业务/管理的交换机配置双上行物理网卡冗余。")
        sp = h.get("storage_paths") or {}
        if sp.get("dead", 0) > 0:
            st = worst(st, "FAIL")
            notes.append(f"存储死路径({sp['dead']}条)")
            add_issue("FAIL", "主机", name, "存储多路径存在死路径", f"共 {sp['total']} 条路径中存在 {sp['dead']} 条 Dead 路径。", "检查光纤交换机/存储控制器/HBA 卡链路状态。")

        vstat = host_vm_stats.get(name, {"on": 0, "off": 0, "abnormal": 0})
        if vstat["abnormal"] > 0:
            notes.append(f"下属{vstat['abnormal']}台VM存在告警/异常")

        host_reports.append({
            "name": name,
            "cluster": h.get("cluster", "未分组"),
            "status": st,
            "model": h.get("model", ""),
            "version": f"{h.get('version', '')} ({h.get('build', '')})",
            "connection_state": h.get("connection_state", ""),
            "uptime_days": up,
            "vm_count": h.get("vm_count", 0),
            "vm_on": vstat["on"],
            "vm_off": vstat["off"],
            "vm_abnormal": vstat["abnormal"],
            "cpu_current_pct": h.get("cpu_current_pct"),
            "cpu_avg_pct": cpu_avg,
            "cpu_max_pct": cpu_max,
            "mem_total_gb": h.get("mem_total_gb"),
            "mem_current_pct": h.get("mem_current_pct"),
            "mem_avg_pct": mem_avg,
            "mem_max_pct": mem_max,
            "ntp_running": ntp.get("running"),
            "ntp_servers": ntp.get("servers", []),
            "alarm_count": len(h.get("alarms", [])),
            "hw_alert_count": len(h.get("hardware_alerts", [])),
            "dead_paths": sp.get("dead", 0),
            "notes": notes or ["各项指标正常"],
        })

    # ---------------- 3. 数据存储检查 ----------------
    for ds in data.get("datastores", []):
        st = "PASS"
        notes = []
        name = ds["name"]
        if not ds.get("accessible", True):
            st = worst(st, "FAIL")
            notes.append("不可访问")
            add_issue("FAIL", "存储", name, "数据存储不可访问", "Datastore 当前处于 Inaccessible 状态。", "立即排查底层存储阵列与主机存储网络。")
        used_pct = ds.get("used_pct", 0.0)
        free_gb = ds.get("free_gb", 0.0)
        if used_pct >= th_ds.get("used_fail_pct", 90):
            st = worst(st, "FAIL")
            notes.append(f"容量告急({used_pct}%)")
            add_issue("FAIL", "存储", name, "数据存储容量严重不足", f"已用 {used_pct}%（剩余 {free_gb} GB / 总量 {ds.get('capacity_gb')} GB）。", "立即清理老旧快照/无用文件，或执行 Storage vMotion 迁移与存储扩容。")
        elif used_pct >= th_ds.get("used_warn_pct", 80):
            st = worst(st, "WARN")
            notes.append(f"容量偏高({used_pct}%)")
            add_issue("WARN", "存储", name, "数据存储使用率偏高", f"已用 {used_pct}%（剩余 {free_gb} GB / 总量 {ds.get('capacity_gb')} GB）。", "建议提前规划容量扩容或清理闲置虚拟机/快照。")
        ds_reports.append({
            "name": name,
            "type": ds.get("type", ""),
            "status": st,
            "accessible": ds.get("accessible", True),
            "capacity_gb": ds.get("capacity_gb", 0),
            "used_gb": ds.get("used_gb", 0),
            "free_gb": free_gb,
            "used_pct": used_pct,
            "vm_count": ds.get("vm_count", 0),
            "notes": notes or ["空间充足"],
        })

    # ---------------- 4. 业务虚拟机状态与隐患汇总（已自动排除 vCLS-* 系统虚机） ----------------
    vm_total = len(biz_vms)
    vm_on = 0
    vm_off = 0
    old_snaps = []
    tools_issues = []
    iso_mounted = []
    orphaned_vms = []
    vm_alerts = []

    for vm in biz_vms:
        ps = (vm.get("power_state") or "").lower()
        if ps == "poweredon":
            vm_on += 1
        else:
            vm_off += 1
        v_host = vm.get("host", "")
        v_target = f"{vm['name']}（{v_host}）" if v_host else vm["name"]

        # 虚拟机自身已触发警报与整体健康状态
        has_explicit_alarm = False
        for al in vm.get("alarms", []):
            has_explicit_alarm = True
            sev = "FAIL" if (al.get("status") or "").lower() == "red" else "WARN"
            vm_alerts.append({
                "vm": vm["name"], "host": v_host, "power_state": vm.get("power_state", ""),
                "severity": sev, "reason": f"警报：{al['alarm']}（{al['status']}）",
            })
            add_issue(sev, "虚拟机", v_target, "虚拟机触发警报", f"警报：{al['alarm']}（{al['status']}）", "登录 vCenter 核查该虚拟机警报及资源/磁盘状态。")
        ov = (vm.get("overall_status") or "").lower()
        if ov in ("red", "yellow") and not has_explicit_alarm:
            sev = "FAIL" if ov == "red" else "WARN"
            vm_alerts.append({
                "vm": vm["name"], "host": v_host, "power_state": vm.get("power_state", ""),
                "severity": sev, "reason": f"状态异常（{vm.get('overall_status')}）",
            })
            add_issue(sev, "虚拟机", v_target, "虚拟机健康状态异常", f"虚拟机整体状态为 {vm.get('overall_status')}。", "检查虚拟机摘要页提示信息（如磁盘整合、内存/CPU 告警等）。")

        cs = (vm.get("connection_state") or "").lower()
        if cs in ("orphaned", "inaccessible", "invalid"):
            orphaned_vms.append(vm["name"])
            vm_alerts.append({
                "vm": vm["name"], "host": v_host, "power_state": vm.get("power_state", ""),
                "severity": "WARN", "reason": f"连接状态异常（{vm.get('connection_state')}）",
            })
            add_issue("WARN", "虚拟机", v_target, "虚拟机连接状态异常", f"连接状态为 {vm.get('connection_state')}。", "核实该虚拟机是否已失效，确认后从清单移除或重新注册。")
        if th_vm.get("check_mounted_iso", True) and vm.get("mounted_iso"):
            iso_mounted.append(vm["name"])
        if th_vm.get("check_vmtools", True) and ps == "poweredon":
            ts = (vm.get("tools_status") or "").lower()
            if ts in ("toolsnotinstalled", "toolsnotrunning"):
                tools_issues.append({"vm": vm["name"], "host": v_host, "status": vm.get("tools_status")})
        for s in vm.get("snapshots", []):
            age = s.get("age_days")
            if age is not None and age >= th_vm.get("snapshot_warn_days", 7):
                sev = "FAIL" if age >= th_vm.get("snapshot_fail_days", 30) else "WARN"
                old_snaps.append({"vm": vm["name"], "host": v_host, "snapshot": s["name"], "age_days": age, "severity": sev})
                add_issue(sev, "虚拟机", v_target, "存在长期快照", f"快照「{s['name']}」已保留 {age} 天。", "长期快照会持续膨胀并拖慢磁盘 I/O，建议业务确认后及时整合删除。")

    if iso_mounted:
        add_issue("WARN", "虚拟机", f"共 {len(iso_mounted)} 台虚拟机", "仍挂载 ISO 光盘镜像",
                  "挂载 ISO 可能影响 vMotion 迁移：" + ", ".join(iso_mounted[:8]) + ("..." if len(iso_mounted) > 8 else ""),
                  "建议在业务空闲时断开不必要的虚拟光驱 ISO 挂载。")
    if tools_issues:
        add_issue("WARN", "虚拟机", f"共 {len(tools_issues)} 台开机虚拟机", "VMware Tools 未安装或未运行",
                  "涉及：" + ", ".join(x["vm"] for x in tools_issues[:8]) + ("..." if len(tools_issues) > 8 else ""),
                  "建议安装/修复 VMware Tools 以确保时间同步、正常关机与性能监控。")

    issues.sort(key=lambda x: -SEVERITY_ORDER.get(x["severity"], 0))
    fail_cnt = sum(1 for x in issues if x["severity"] == "FAIL")
    warn_cnt = sum(1 for x in issues if x["severity"] == "WARN")
    overall = "FAIL" if fail_cnt > 0 else ("WARN" if warn_cnt > 0 else "PASS")

    return {
        "vcenter": data.get("vcenter", {}),
        "collected_at": data.get("collected_at", ""),
        "perf_window_days": data.get("perf_window_days", 30),
        "overall_status": overall,
        "summary_counts": {
            "clusters": len(cluster_reports),
            "hosts": len(host_reports),
            "hosts_connected": sum(1 for h in host_reports if (h["connection_state"] or "").lower() == "connected"),
            "datastores": len(ds_reports),
            "vms_total": vm_total,
            "vms_powered_on": vm_on,
            "vms_powered_off": vm_off,
            "vcls_vm_count": vcls_vm_count,
            "fail_count": fail_cnt,
            "warn_count": warn_cnt,
            "old_snapshot_count": len(old_snaps),
            "vm_alert_count": len(vm_alerts),
            "iso_mounted_count": len(iso_mounted),
            "tools_issue_count": len(tools_issues),
        },
        "issues": issues,
        "clusters": cluster_reports,
        "hosts": host_reports,
        "datastores": ds_reports,
        "vm_highlights": {
            "vm_alerts": vm_alerts[:30],
            "old_snapshots": old_snaps[:30],
            "iso_mounted": iso_mounted[:30],
            "tools_issues": tools_issues[:30],
            "orphaned_vms": orphaned_vms[:30],
        },
    }


def main():
    ap = argparse.ArgumentParser(description="VMware 确定性巡检规则引擎")
    ap.add_argument("--data", required=True, help="vmware_api.py 生成的 inspect_data.json")
    ap.add_argument("--thresholds", default=str(Path(__file__).resolve().parent.parent / "config" / "thresholds.json"))
    ap.add_argument("--out", default="findings.json", help="输出 findings.json 路径")
    args = ap.parse_args()

    data = json.loads(Path(args.data).read_text(encoding="utf-8"))
    th = json.loads(Path(args.thresholds).read_text(encoding="utf-8"))
    findings = evaluate(data, th)

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(findings, ensure_ascii=False, indent=2), encoding="utf-8")
    sc = findings["summary_counts"]
    print(f"规则引擎核查完成：总体评级={findings['overall_status']} | 严重(FAIL)={sc['fail_count']} | 关注(WARN)={sc['warn_count']} -> {out.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
