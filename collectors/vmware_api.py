# -*- coding: utf-8 -*-
"""
VMware vCenter 全量只读巡检数据采集器（基于 pyVmomi，跨 Windows / Ubuntu Linux）

严格只读：仅调用 vSphere API 查询属性与性能统计，绝不修改任何 vCenter / ESXi / VM 配置。
兼容版本：vSphere 6.5 / 6.7 / 7.0 / 8.0。

采集维度：
  1. vCenter 基本信息（版本、Build、API 类型）
  2. 群集（Cluster）：HA/DRS 状态、EVC 模式、主机数、总 CPU/内存容量与已用、已触发警报
  3. 主机（ESXi Host）：型号/版本/Build、连接与电源状态、维护模式、运行时长(Uptime)、
     NTP 服务与服务器、硬件传感器非正常项、已触发警报、物理网卡链路与 vSwitch 上行冗余、
     存储多路径死路径统计、近 N 天（默认 30 天）CPU / 内存(已消耗%) / 网络 / 存储延迟统计
  4. 数据存储（Datastore）：类型、容量/已用/剩余 GB、使用率%、可访问性、挂载主机数
  5. 虚拟机（VM）：电源状态、宿主机/群集、OS、IP、vCPU/内存、VMware Tools 状态、
     已用/置备空间、快照明细（名称、创建时间、存在天数）、是否挂载 ISO、是否孤立/不可访问

用法示例：
  python collectors/vmware_api.py --vc 192.168.10.10 --out output/2026-01-01/inspect_data.json
  python collectors/vmware_api.py --vc 192.168.10.10 --days 30 --out output/inspect_data.json
"""
import argparse
import atexit
import datetime
import getpass
import json
import os
import ssl
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

from pyVim.connect import Disconnect, SmartConnect
from pyVmomi import vim


def log(msg: str):
    print(time.strftime("%H:%M:%S"), msg, flush=True)


def normalize_host(vc: str) -> tuple[str, int]:
    """从 https://192.168.10.10:443 或 192.168.10.10 提取 (host, port)。"""
    raw = vc.strip()
    if "://" not in raw:
        raw = f"https://{raw}"
    p = urlparse(raw)
    return p.hostname or raw, p.port or 443


def get_all_objs(content, vimtype):
    container = content.viewManager.CreateContainerView(content.rootFolder, [vimtype], True)
    try:
        return list(container.view)
    finally:
        container.Destroy()


def extract_triggered_alarms(entity) -> list[dict]:
    """只提取直接触发在当前对象自身的警报（排除从子主机/子虚拟机冒泡上来的重复警报）。"""
    out = []
    try:
        for state in getattr(entity, "triggeredAlarmState", None) or []:
            # vSphere 中群集的 triggeredAlarmState 会包含下属主机/虚拟机的冒泡警报，过滤掉非本对象的警报
            src_entity = getattr(state, "entity", None)
            if src_entity is not None and src_entity != entity:
                continue
            status = str(getattr(state, "overallStatus", ""))
            if status.lower() == "green":
                continue
            alarm_name = ""
            try:
                alarm_name = state.alarm.info.name
            except Exception:
                alarm_name = str(getattr(state, "key", ""))
            t = getattr(state, "time", None)
            out.append({
                "alarm": alarm_name,
                "status": status,
                "time": t.isoformat() if t else "",
                "acknowledged": bool(getattr(state, "acknowledged", False)),
            })
    except Exception:
        pass
    return out


def build_counter_map(perf_mgr) -> dict[str, int]:
    """映射 'group.name.rollup' -> counterId，如 'cpu.usage.average' -> 2。"""
    cmap = {}
    for c in getattr(perf_mgr, "perfCounter", None) or []:
        key = f"{c.groupInfo.key}.{c.nameInfo.key}.{c.rollupType}"
        cmap[key] = c.key
    return cmap


def query_host_perf(perf_mgr, host, cmap: dict[str, int], days: int = 30) -> dict:
    """查询单台主机近 N 天的 CPU / 内存 / 网络 / 存储延迟统计（均值、最大值、P95）。"""
    wanted = {
        "cpu_usage_pct": ("cpu.usage.average", 0.01),            # 原始单位 0.01%
        "mem_usage_pct": ("mem.usage.average", 0.01),            # 原始单位 0.01%
        "net_usage_kbps": ("net.usage.average", 1.0),            # KBps
        "ds_read_lat_ms": ("datastore.totalReadLatency.average", 1.0),
        "ds_write_lat_ms": ("datastore.totalWriteLatency.average", 1.0),
    }
    metric_ids = []
    id_to_field = {}
    for field, (ckey, scale) in wanted.items():
        cid = cmap.get(ckey)
        if cid is not None:
            # 空 instance 表示主机汇总值；datastore 延迟用 '*' 汇总全部存储
            inst = "*" if field.startswith("ds_") else ""
            metric_ids.append(vim.PerformanceManager.MetricId(counterId=cid, instance=inst))
            id_to_field[cid] = (field, scale)

    result = {k: {"avg": None, "max": None, "p95": None, "samples": 0} for k in wanted}
    if not metric_ids:
        return result

    end_time = datetime.datetime.now(datetime.timezone.utc)
    start_time = end_time - datetime.timedelta(days=days)
    # 30 天历史统计在 vCenter 里通常使用 7200 秒（2 小时）粒度；若失败则回退到不指定 intervalId
    for interval in (7200, 1800, None):
        try:
            spec_kwargs = dict(
                entity=host,
                metricId=metric_ids,
                startTime=start_time,
                endTime=end_time,
            )
            if interval is not None:
                spec_kwargs["intervalId"] = interval
            qspec = vim.PerformanceManager.QuerySpec(**spec_kwargs)
            stats = perf_mgr.QueryPerf(querySpec=[qspec])
            if not stats or not stats[0].value:
                continue
            buckets: dict[str, list[float]] = {k: [] for k in wanted}
            for series in stats[0].value:
                cid = series.id.counterId
                if cid not in id_to_field:
                    continue
                field, scale = id_to_field[cid]
                for v in series.value:
                    if v is not None and v >= 0:
                        buckets[field].append(round(float(v) * scale, 2))
            has_any = False
            for field, vals in buckets.items():
                if vals:
                    has_any = True
                    vals_sorted = sorted(vals)
                    p95_idx = min(len(vals_sorted) - 1, int(len(vals_sorted) * 0.95))
                    result[field] = {
                        "avg": round(sum(vals_sorted) / len(vals_sorted), 2),
                        "max": round(vals_sorted[-1], 2),
                        "p95": round(vals_sorted[p95_idx], 2),
                        "samples": len(vals_sorted),
                    }
            if has_any:
                return result
        except Exception:
            continue
    return result


def collect_host_hardware_health(host) -> list[dict]:
    """提取硬件运行状况中非 Green/Unknown 的传感器告警。"""
    alerts = []
    try:
        hsr = host.runtime.healthSystemRuntime
        if not hsr:
            return alerts
        # 1) SystemHealthInfo -> numericSensorInfo
        shi = getattr(hsr, "systemHealthInfo", None)
        if shi and getattr(shi, "numericSensorInfo", None):
            for s in shi.numericSensorInfo:
                st = getattr(getattr(s, "healthState", None), "key", "") or ""
                if st.lower() in ("yellow", "red"):
                    alerts.append({
                        "name": str(getattr(s, "name", "")),
                        "sensor_type": str(getattr(s, "sensorType", "")),
                        "status": st,
                        "summary": str(getattr(getattr(s, "healthState", None), "summary", "")),
                    })
        # 2) HardwareStatusInfo -> cpu/memory/storage status
        hsi = getattr(hsr, "hardwareStatusInfo", None)
        if hsi:
            for attr in ("cpuStatusInfo", "memoryStatusInfo", "storageStatusInfo"):
                for item in getattr(hsi, attr, None) or []:
                    st = getattr(getattr(item, "status", None), "key", "") or ""
                    if st.lower() in ("yellow", "red"):
                        alerts.append({
                            "name": str(getattr(item, "name", "")),
                            "sensor_type": attr,
                            "status": st,
                            "summary": str(getattr(getattr(item, "status", None), "summary", "")),
                        })
    except Exception:
        pass
    return alerts


def collect_host_ntp(host) -> dict:
    info = {"protocol": "ntp", "running": None, "policy": "", "servers": []}
    try:
        cfg = host.config
        dt = getattr(cfg, "dateTimeInfo", None) if cfg else None
        if dt:
            proto = getattr(dt, "systemClockProtocol", None)
            if proto:
                info["protocol"] = str(proto).lower()
            if getattr(dt, "ntpConfig", None):
                info["servers"] = list(dt.ntpConfig.server or [])
        svc_key = "ptpd" if info["protocol"] == "ptp" else "ntpd"
        if cfg and getattr(cfg, "service", None):
            for svc in cfg.service.service or []:
                if svc.key == svc_key:
                    info["running"] = bool(svc.running)
                    info["policy"] = str(svc.policy)
                    break
    except Exception:
        pass
    return info


def collect_host_network(host) -> dict:
    pnics = []
    vswitches = []
    vmks = []
    try:
        net = host.config.network
        if not net:
            return {"pnics": pnics, "vswitches": vswitches, "vmkernels": vmks}
        for p in net.pnic or []:
            link = getattr(p, "linkSpeed", None)
            pnics.append({
                "device": p.device,
                "mac": getattr(p, "mac", ""),
                "link_up": link is not None and getattr(link, "speedMb", 0) > 0,
                "speed_mb": getattr(link, "speedMb", 0) if link else 0,
                "duplex": getattr(link, "duplex", False) if link else False,
            })
        for vs in net.vswitch or []:
            active_pnics = list(getattr(vs, "pnic", None) or [])
            vswitches.append({
                "name": vs.name,
                "mtu": getattr(vs, "mtu", 1500),
                "uplink_count": len(active_pnics),
                "uplinks": [p.split("-")[-1] if "-" in p else p for p in active_pnics],
                "portgroups": len(getattr(vs, "portgroup", None) or []),
            })
        for vmk in net.vnic or []:
            ip_cfg = getattr(getattr(vmk, "spec", None), "ip", None)
            vmks.append({
                "device": vmk.device,
                "portgroup": getattr(vmk, "portgroup", ""),
                "ip": getattr(ip_cfg, "ipAddress", "") if ip_cfg else "",
                "subnet": getattr(ip_cfg, "subnetMask", "") if ip_cfg else "",
                "mtu": getattr(getattr(vmk, "spec", None), "mtu", 1500),
            })
    except Exception:
        pass
    return {"pnics": pnics, "vswitches": vswitches, "vmkernels": vmks}


def collect_host_storage_paths(host) -> dict:
    total, active, dead, standby = 0, 0, 0, 0
    try:
        mp = host.config.storageDevice.multipathInfo
        if mp and mp.lun:
            for lun in mp.lun:
                for path in lun.path or []:
                    total += 1
                    st = str(getattr(path, "pathState", "")).lower()
                    if st == "active":
                        active += 1
                    elif st == "dead":
                        dead += 1
                    elif st == "standby":
                        standby += 1
    except Exception:
        pass
    return {"total": total, "active": active, "dead": dead, "standby": standby}


def collect_vm_snapshots(vm) -> list[dict]:
    snaps = []
    if not getattr(vm, "snapshot", None) or not getattr(vm.snapshot, "rootSnapshotList", None):
        return snaps
    now = datetime.datetime.now(datetime.timezone.utc)

    def _walk(nodes):
        for n in nodes or []:
            ct = getattr(n, "createTime", None)
            age_days = None
            if ct:
                if ct.tzinfo is None:
                    ct = ct.replace(tzinfo=datetime.timezone.utc)
                age_days = round((now - ct).total_seconds() / 86400.0, 1)
            snaps.append({
                "name": str(getattr(n, "name", "")),
                "description": str(getattr(n, "description", ""))[:120],
                "create_time": ct.isoformat() if ct else "",
                "age_days": age_days,
            })
            _walk(getattr(n, "childSnapshotList", None))

    _walk(vm.snapshot.rootSnapshotList)
    return snaps


def is_vcls_system_vm(vm) -> bool:
    """识别 vSphere 7.0 U1 / 8.0 自动创建的 vCLS 群集系统代理虚拟机，避免巡检误报。"""
    try:
        name = getattr(vm, "name", "") or ""
        if name.startswith("vCLS-"):
            return True
        mb = getattr(getattr(vm, "config", None), "managedBy", None)
        if mb:
            ext = (getattr(mb, "extensionKey", "") or "").lower()
            mtype = (getattr(mb, "type", "") or "").lower()
            if "vcls" in ext or "cluster-agent" in mtype:
                return True
    except Exception:
        pass
    return False


def has_mounted_iso(vm) -> bool:
    try:
        for dev in vm.config.hardware.device or []:
            if isinstance(dev, vim.vm.device.VirtualCdrom):
                backing = getattr(dev, "backing", None)
                if isinstance(backing, vim.vm.device.VirtualCdrom.IsoBackingInfo):
                    if getattr(dev.connectable, "connected", False):
                        return True
    except Exception:
        pass
    return False


def collect_vcenter(vc_url: str, user: str, pwd: str, days: int = 30, skip_perf: bool = False) -> dict:
    host, port = normalize_host(vc_url)
    log(f"正在通过 pyVmomi 连接 vCenter：{host}:{port}（严格只读）……")
    ctx = ssl._create_unverified_context()
    si = SmartConnect(host=host, user=user, pwd=pwd, port=port, sslContext=ctx)
    atexit.register(Disconnect, si)

    content = si.RetrieveContent()
    about = content.about
    perf_mgr = content.perfManager
    cmap = build_counter_map(perf_mgr) if not skip_perf else {}

    data = {
        "schema_version": "1.0",
        "collected_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "perf_window_days": days,
        "vcenter": {
            "address": host,
            "full_name": getattr(about, "fullName", ""),
            "version": getattr(about, "version", ""),
            "build": getattr(about, "build", ""),
            "api_version": getattr(about, "apiVersion", ""),
        },
        "clusters": [],
        "hosts": [],
        "datastores": [],
        "vms": [],
    }

    # 1. Clusters
    log("采集群集（Clusters）信息……")
    clusters = get_all_objs(content, vim.ClusterComputeResource)
    for cl in sorted(clusters, key=lambda x: x.name):
        cfg = getattr(cl, "configuration", None)
        das = getattr(cfg, "dasConfig", None)
        drs = getattr(cfg, "drsConfig", None)
        summary = getattr(cl, "summary", None)
        data["clusters"].append({
            "name": cl.name,
            "overall_status": str(getattr(cl, "overallStatus", "")),
            "num_hosts": getattr(summary, "numHosts", 0) if summary else 0,
            "num_effective_hosts": getattr(summary, "numEffectiveHosts", 0) if summary else 0,
            "total_cpu_mhz": getattr(summary, "totalCpu", 0) if summary else 0,
            "effective_cpu_mhz": getattr(summary, "effectiveCpu", 0) if summary else 0,
            "total_mem_gb": round((getattr(summary, "totalMemory", 0) or 0) / (1024 ** 3), 2) if summary else 0,
            "effective_mem_gb": round((getattr(summary, "effectiveMemory", 0) or 0) / 1024, 2) if summary else 0,
            "ha_enabled": bool(getattr(das, "enabled", False)) if das else False,
            "drs_enabled": bool(getattr(drs, "enabled", False)) if drs else False,
            "drs_behavior": str(getattr(drs, "defaultVmBehavior", "")) if drs else "",
            "evc_mode": str(getattr(summary, "currentEvcModeKey", "") or "已禁用") if summary else "",
            "alarms": extract_triggered_alarms(cl),
        })

    # 2. Hosts
    log("采集 ESXi 主机（Hosts）及性能统计……")
    hosts = get_all_objs(content, vim.HostSystem)
    now_utc = datetime.datetime.now(datetime.timezone.utc)
    for idx, h in enumerate(sorted(hosts, key=lambda x: x.name), 1):
        log(f"  [{idx}/{len(hosts)}] {h.name}")
        summary = h.summary
        hw = summary.hardware
        qs = summary.quickStats
        cfg_prod = getattr(getattr(summary, "config", None), "product", None)
        rt = h.runtime

        cluster_name = ""
        try:
            if isinstance(h.parent, vim.ClusterComputeResource):
                cluster_name = h.parent.name
        except Exception:
            pass

        boot_time = getattr(rt, "bootTime", None)
        uptime_days = None
        if boot_time:
            if boot_time.tzinfo is None:
                boot_time = boot_time.replace(tzinfo=datetime.timezone.utc)
            uptime_days = round((now_utc - boot_time).total_seconds() / 86400.0, 1)

        total_cpu_mhz = (hw.numCpuCores * hw.cpuMhz) if (hw and hw.numCpuCores and hw.cpuMhz) else 0
        used_cpu_mhz = (qs.overallCpuUsage or 0) if qs else 0
        total_mem_gb = round((hw.memorySize or 0) / (1024 ** 3), 2) if hw else 0
        used_mem_gb = round((qs.overallMemoryUsage or 0) / 1024.0, 2) if qs else 0

        perf = {}
        if not skip_perf and str(getattr(rt, "connectionState", "")).lower() == "connected":
            perf = query_host_perf(perf_mgr, h, cmap, days=days)

        data["hosts"].append({
            "name": h.name,
            "cluster": cluster_name or "未分组",
            "overall_status": str(getattr(h, "overallStatus", "")),
            "connection_state": str(getattr(rt, "connectionState", "")),
            "power_state": str(getattr(rt, "powerState", "")),
            "in_maintenance_mode": bool(getattr(rt, "inMaintenanceMode", False)),
            "vendor": getattr(hw, "vendor", "") if hw else "",
            "model": getattr(hw, "model", "") if hw else "",
            "cpu_model": getattr(hw, "cpuModel", "") if hw else "",
            "cpu_pkgs": getattr(hw, "numCpuPkgs", 0) if hw else 0,
            "cpu_cores": getattr(hw, "numCpuCores", 0) if hw else 0,
            "cpu_threads": getattr(hw, "numCpuThreads", 0) if hw else 0,
            "version": getattr(cfg_prod, "version", "") if cfg_prod else "",
            "build": getattr(cfg_prod, "build", "") if cfg_prod else "",
            "uptime_days": uptime_days,
            "cpu_total_mhz": total_cpu_mhz,
            "cpu_used_mhz": used_cpu_mhz,
            "cpu_current_pct": round(used_cpu_mhz * 100.0 / total_cpu_mhz, 1) if total_cpu_mhz else None,
            "mem_total_gb": total_mem_gb,
            "mem_used_gb": used_mem_gb,
            "mem_current_pct": round(used_mem_gb * 100.0 / total_mem_gb, 1) if total_mem_gb else None,
            "vm_count": len(getattr(h, "vm", None) or []),
            "ntp": collect_host_ntp(h),
            "hardware_alerts": collect_host_hardware_health(h),
            "alarms": extract_triggered_alarms(h),
            "network": collect_host_network(h),
            "storage_paths": collect_host_storage_paths(h),
            "perf_period": perf,
        })

    # 3. Datastores
    log("采集数据存储（Datastores）信息……")
    for ds in sorted(get_all_objs(content, vim.Datastore), key=lambda x: x.name):
        s = ds.summary
        cap_gb = round((s.capacity or 0) / (1024 ** 3), 2)
        free_gb = round((s.freeSpace or 0) / (1024 ** 3), 2)
        used_gb = round(cap_gb - free_gb, 2)
        used_pct = round(used_gb * 100.0 / cap_gb, 1) if cap_gb > 0 else 0.0
        data["datastores"].append({
            "name": ds.name,
            "type": getattr(s, "type", ""),
            "accessible": bool(getattr(s, "accessible", False)),
            "maintenance_mode": str(getattr(s, "maintenanceMode", "")),
            "capacity_gb": cap_gb,
            "used_gb": used_gb,
            "free_gb": free_gb,
            "used_pct": used_pct,
            "host_mounts": len(getattr(ds, "host", None) or []),
            "vm_count": len(getattr(ds, "vm", None) or []),
            "alarms": extract_triggered_alarms(ds),
        })

    # 4. VMs
    log("采集虚拟机（VMs）状态、Tools、快照与异常项……")
    for vm in sorted(get_all_objs(content, vim.VirtualMachine), key=lambda x: x.name):
        if getattr(getattr(vm, "config", None), "template", False):
            continue
        s = vm.summary
        cfg = s.config
        rt = s.runtime
        guest = s.guest
        st = s.storage
        host_name, cl_name = "", ""
        try:
            if rt.host:
                host_name = rt.host.name
                if isinstance(rt.host.parent, vim.ClusterComputeResource):
                    cl_name = rt.host.parent.name
        except Exception:
            pass
        snaps = collect_vm_snapshots(vm)
        data["vms"].append({
            "name": vm.name,
            "is_system_vm": is_vcls_system_vm(vm),
            "host": host_name,
            "cluster": cl_name or "未分组",
            "power_state": str(getattr(rt, "powerState", "")),
            "connection_state": str(getattr(rt, "connectionState", "")),
            "overall_status": str(getattr(vm, "overallStatus", "")),
            "guest_os": getattr(cfg, "guestFullName", "") if cfg else "",
            "ip": getattr(guest, "ipAddress", "") if guest else "",
            "tools_status": str(getattr(guest, "toolsStatus", "")) if guest else "",
            "num_cpu": getattr(cfg, "numCpu", 0) if cfg else 0,
            "memory_gb": round((getattr(cfg, "memorySizeMB", 0) or 0) / 1024.0, 1) if cfg else 0,
            "used_gb": round((getattr(st, "committed", 0) or 0) / (1024 ** 3), 2) if st else 0,
            "uncommitted_gb": round((getattr(st, "uncommitted", 0) or 0) / (1024 ** 3), 2) if st else 0,
            "mounted_iso": has_mounted_iso(vm),
            "snapshots": snaps,
            "alarms": extract_triggered_alarms(vm),
        })

    log(f"采集完成：{len(data['clusters'])} 群集 / {len(data['hosts'])} 主机 / {len(data['datastores'])} 存储 / {len(data['vms'])} 虚拟机")
    return data


def main():
    ap = argparse.ArgumentParser(description="VMware vCenter 全量只读数据采集器（pyVmomi）")
    ap.add_argument("--vc", required=True, help="vCenter IP 或 URL，如 192.168.10.10")
    ap.add_argument("--user", help="vCenter 只读用户名（也可用环境变量 VC_USER）")
    ap.add_argument("--days", type=int, default=30, help="拉取性能历史的天数（默认 30 天）")
    ap.add_argument("--skip-perf", action="store_true", help="跳过 30 天性能历史查询（提速用）")
    ap.add_argument("--out", default="inspect_data.json", help="输出 JSON 文件路径")
    args = ap.parse_args()

    user = args.user or os.environ.get("VC_USER") or input("vCenter 用户名（建议只读账号）：").strip()
    pwd = os.environ.get("VC_PASS") or getpass.getpass("vCenter 密码（输入时不显示）：")

    data = collect_vcenter(args.vc, user, pwd, days=args.days, skip_perf=args.skip_perf)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    log(f"数据已保存：{out.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
