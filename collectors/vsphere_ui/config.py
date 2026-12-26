# -*- coding: utf-8 -*-
"""vSphere 截图配置树、文案别名、严格只读黑名单与路径工具。"""
import copy
import re
import time
from pathlib import Path

# ---- 界面文字（换语言/版本时改这里）----
L = dict(
    search_ph="搜索",
    nav_hosts="主机和群集",
    tab_summary="摘要",
    tab_monitor="监控",
    tab_config="配置",
    tab_perms="权限",
    tab_hosts="主机",
    tab_vms="虚拟机",
    tab_datastores="数据存储",
    tab_networks="网络",
    tab_updates="更新",
    cfg_system="系统",
    cfg_time="时间配置",
    perf_group="性能",
    perf_overview="概览",
    perf_adv="高级",
    hw_health="硬件运行状况",
    legend="性能图表图例",
    recent_tasks="近期任务",
    p_month="最近一个月",
    p_realtime="实时",
    chart_opts="图表选项",
    mem_counter="已消耗的主机",
    ok_btn="确定",
    cancel_btn="取消",
)

# 不同 vSphere 版本间常见中文翻译别名映射
ALIASES = {
    "问题与警报": ["问题与警报", "问题和警报"],
    "已触发的警报": ["已触发的警报", "触发的警报"],
    "所有问题": ["所有问题", "当前问题"],
    "VMkernel 适配器": ["VMkernel 适配器", "VMkernel适配器"],
    "TCP/IP 配置": ["TCP/IP 配置", "TCP/IP 堆栈", "TCP/IP配置"],
    "I/O 筛选器": ["I/O 筛选器", "I/O筛选器"],
    "PCI 设备": ["PCI 设备", "PCI设备"],
    "虚拟机启动/关机": ["虚拟机启动/关机", "虚拟机启动 / 关机"],
    "交换文件位置": ["交换文件位置", "虚拟机交换文件位置"],
    "主机缓存配置": ["主机缓存配置", "主机缓存"],
    "硬件运行状况": ["硬件运行状况", "硬件状态"],
    "时间配置": ["时间配置", "时间设置"],
    "置备增长": ["置备增长", "存储置备"],
}

# 性能高级“查看”下拉框候选文案（先精确，再包含）
VIEWS = {
    "cpu": ["CPU 使用情况 (%)", "CPU 使用情况", "CPU"],
    "mem": ["内存 使用情况 (%)", "内存 使用情况", "内存"],
    "net": ["网络"],
    "ds": ["数据存储"],
}

# 严格只读黑名单：任何包含这些词的按钮/控件一律拒绝点击（登录与图表选项白名单除外）
DANGEROUS_KEYWORDS = (
    "编辑", "添加", "新建", "创建", "删除", "移除", "卸载", "安装",
    "重新扫描", "刷新存储", "迁移", "关闭电源", "关机", "重启", "重新引导",
    "进入维护模式", "退出维护模式", "维护模式", "断开连接", "重新连接",
    "重置", "更改", "修改", "应用", "保存", "修复", "暂存", "修正",
    "启动服务", "停止服务", "挂起", "恢复", "清除", "导出", "导入",
    "操作", "Actions", "Edit", "Add", "Remove", "Delete", "Rescan", "Reboot",
)

DEFAULT_SETTLE = 2.2

# ---- 默认日常巡检配置树（主机 8 张核心图 + 群集 3 张核心图，兼容现有客户 Word 报告）----
ROUTINE_CONFIG = {
    "_说明": "vCenter 日常巡检截图配置树（主机 8 张核心图 + 群集 3 张核心图：摘要/数据存储/主机）。",
    "全局设置": {
        "默认自动滚动分段": True,
        "单页最大滚动屏数": 8,
        "详情遍历最大行数": 30,
    },
    "摘要": {"enabled": True, "expand_all": True, "scroll": True},
    "监控": {
        "_auto_discover_extra": False,
        "问题与警报": {"所有问题": False, "已触发的警报": False},
        "性能": {
            "概览": {"enabled": False, "period": "最近一个月", "scroll": True},
            "高级_CPU_最近一个月": True,
            "高级_内存_最近一个月": True,
            "高级_网络_最近一个月": True,
            "高级_数据存储_实时": True,
        },
        "任务和事件": {
            "任务": {"enabled": False, "scroll": False},
            "事件": {"enabled": False, "scroll": False},
        },
        "硬件运行状况": True,
    },
    "配置": {
        "_auto_discover_extra": False,
        "存储": {
            "存储适配器": {
                "enabled": False,
                "drill_down": True,
                "detail_tabs": ["属性", "设备", "路径", "目标", "网络端口绑定", "高级选项"],
            },
            "存储设备": {
                "enabled": False,
                "drill_down": True,
                "detail_tabs": ["属性", "路径", "分区详情"],
            },
            "主机缓存配置": {"enabled": False, "drill_down": False},
            "协议端点": {"enabled": False, "drill_down": True},
            "I/O 筛选器": {"enabled": False, "drill_down": False},
        },
        "网络": {
            "虚拟交换机": {"enabled": False, "expand_all": True, "drill_down": True, "scroll": True},
            "VMkernel 适配器": {
                "enabled": False,
                "drill_down": True,
                "detail_tabs": ["全部", "属性", "IP 设置", "策略", "服务", "TCP/IP 堆栈"],
            },
            "物理适配器": {
                "enabled": False,
                "drill_down": True,
                "detail_tabs": ["属性", "CDP", "LLDP"],
            },
            "TCP/IP 配置": {"enabled": False, "drill_down": True},
        },
        "虚拟机": {
            "虚拟机启动/关机": {"enabled": False, "drill_down": False},
            "代理虚拟机设置": {"enabled": False, "drill_down": False},
            "默认虚拟机兼容性": {"enabled": False, "drill_down": False},
            "交换文件位置": {"enabled": False, "drill_down": False},
        },
        "系统": {
            "许可": {"enabled": False, "drill_down": False},
            "主机配置文件": {"enabled": False, "drill_down": False},
            "时间配置": True,
            "身份验证服务": {"enabled": False, "drill_down": False},
            "证书": {"enabled": False, "drill_down": False},
            "电源管理": {"enabled": False, "drill_down": False},
            "高级系统设置": {"enabled": False, "drill_down": False, "scroll": True, "max_scrolls": 3},
            "系统资源预留": {"enabled": False, "drill_down": False},
            "防火墙": {"enabled": False, "drill_down": False, "scroll": True},
            "服务": {"enabled": False, "drill_down": False, "scroll": True},
            "安全配置文件": {"enabled": False, "drill_down": False, "scroll": True},
            "系统交换": {"enabled": False, "drill_down": False},
            "软件包": {"enabled": False, "drill_down": False, "scroll": True, "max_scrolls": 3},
        },
        "硬件": {
            "处理器": {"enabled": False, "drill_down": False},
            "内存": {"enabled": False, "drill_down": False},
            "PCI 设备": {"enabled": False, "drill_down": False},
            "电源管理": {"enabled": False, "drill_down": False},
        },
        "更多": {
            "警报定义": {
                "enabled": False,
                "drill_down": False,
                "expand_rows": True,
                "paginate": True,
                "scroll": True,
                "max_scrolls": 12,
            },
        },
    },
    "权限": {"enabled": False, "scroll": True},
    "虚拟机": {"enabled": True, "scroll": True},
    "数据存储": {"enabled": False, "scroll": True},
    "网络": {"enabled": False, "scroll": True},
    "更新": {"enabled": False, "scroll": True},
    "群集": {
        "_说明": "群集（Cluster）级别的截图配置；日常默认开启 摘要/数据存储/主机 3 项，保存在 <群集名>/_群集/ 下。",
        "摘要": {"enabled": True, "expand_all": True, "scroll": True},
        "监控": {
            "_auto_discover_extra": False,
            "问题与警报": {"所有问题": False, "已触发的警报": False},
            "性能": {
                "概览": {"enabled": False, "period": "最近一个月", "scroll": True},
                "高级_CPU_最近一个月": False,
                "高级_内存_最近一个月": False,
            },
            "任务和事件": {
                "任务": {"enabled": False, "scroll": False},
                "事件": {"enabled": False, "scroll": False},
            },
            "vSphere HA": {
                "摘要": False,
                "检测信号": False,
                "配置问题": False,
                "处于 APD 或 PDL 状况的数据存储": False,
            },
            "资源分配": {"CPU": False, "内存": False, "存储": False},
            "利用率": False,
            "存储概览": False,
            "安全": False,
            "云原生存储": {"容器卷": False},
        },
        "配置": {
            "_auto_discover_extra": False,
            "服务": {
                "vSphere DRS": {"enabled": False, "scroll": True},
                "vSphere 可用性": {"enabled": False, "scroll": True},
            },
            "配置": {
                "快速入门": {"enabled": False, "scroll": True},
                "常规": {"enabled": False, "scroll": True},
                "许可": {"enabled": False, "scroll": True},
                "VMware EVC": {"enabled": False, "scroll": True},
                "虚拟机/主机组": {"enabled": False, "drill_down": True, "scroll": True},
                "虚拟机/主机规则": {"enabled": False, "drill_down": True, "scroll": True},
                "虚拟机替代项": {"enabled": False, "scroll": True},
                "主机选项": {"enabled": False, "scroll": True},
                "主机配置文件": {"enabled": False, "scroll": True},
                "I/O 筛选器": {"enabled": False, "scroll": True},
            },
            "更多": {
                "警报定义": {
                    "enabled": False,
                    "expand_rows": True,
                    "paginate": True,
                    "scroll": True,
                    "max_scrolls": 12,
                },
                "已调度任务": {"enabled": False, "scroll": True},
            },
            "vSAN": {"服务": {"enabled": False, "scroll": True}},
        },
        "权限": {"enabled": False, "scroll": True},
        "主机": {"enabled": True, "scroll": True},
        "虚拟机": {"enabled": False, "scroll": True},
        "数据存储": {"enabled": True, "scroll": True},
        "网络": {"enabled": False, "scroll": True},
        "更新": {"enabled": False, "scroll": True},
    },
}


def log(msg: str):
    print(time.strftime("%H:%M:%S"), msg, flush=True)


def sanitize_filename(name: str, max_len: int = 60) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", (name or "").strip())
    s = re.sub(r"\s+", "_", s).strip("._")
    return s[:max_len].rstrip("._") or "unnamed"


def is_dangerous_text(text: str) -> bool:
    t = (text or "").strip()
    return bool(t) and any(kw in t for kw in DANGEROUS_KEYWORDS)


def build_full_config() -> dict:
    """把配置树里的所有选项都设为 True（事件/任务仍强制不滚动）。"""
    cfg = copy.deepcopy(ROUTINE_CONFIG)
    cfg["_说明"] = "vCenter 主机与群集全量深度巡检配置树（全部标签页全开 + 配置详情逐行展开 + 事件仅首屏）。"

    def _enable_all(node, parent_key=""):
        if not isinstance(node, dict):
            return
        if "enabled" in node:
            node["enabled"] = True
        for k, v in list(node.items()):
            if k in ("_说明", "全局设置"):
                continue
            if k == "_auto_discover_extra":
                node[k] = True
            elif isinstance(v, bool):
                if k == "scroll" and parent_key in ("事件", "任务"):
                    node[k] = False
                elif k not in ("drill_down", "expand_all", "expand_rows", "paginate", "scroll", "enabled"):
                    node[k] = True
            elif isinstance(v, dict):
                _enable_all(v, k)

    _enable_all(cfg)
    return cfg


def node_opts(node, default_scroll=True, default_max_scrolls=8, default_max_rows=30) -> dict:
    base = {
        "enabled": False,
        "expand_all": False,
        "expand_rows": False,
        "paginate": False,
        "drill_down": False,
        "scroll": default_scroll,
        "max_scrolls": default_max_scrolls,
        "max_rows": default_max_rows,
        "detail_tabs": None,
        "period": None,
    }
    if isinstance(node, bool):
        base["enabled"] = node
    elif isinstance(node, dict):
        base["enabled"] = bool(node.get("enabled", False))
        base["expand_all"] = bool(node.get("expand_all", False))
        base["expand_rows"] = bool(node.get("expand_rows", False))
        base["paginate"] = bool(node.get("paginate", False))
        base["drill_down"] = bool(node.get("drill_down", False))
        base["scroll"] = bool(node.get("scroll", default_scroll))
        base["max_scrolls"] = int(node.get("max_scrolls", default_max_scrolls))
        base["max_rows"] = int(node.get("max_rows", default_max_rows))
        base["detail_tabs"] = node.get("detail_tabs")
        base["period"] = node.get("period")
    return base


def any_enabled(node) -> bool:
    if isinstance(node, bool):
        return node
    if isinstance(node, dict):
        if "enabled" in node:
            return bool(node["enabled"])
        for k, v in node.items():
            if k.startswith("_"):
                if k == "_auto_discover_extra" and v:
                    return True
                continue
            if any_enabled(v):
                return True
    return False
