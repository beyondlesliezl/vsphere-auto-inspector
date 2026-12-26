# -*- coding: utf-8 -*-
"""
单客户 4-Sheet 中文 Excel 巡检控制台：模板生成、容错解析与 vCenter 只读清单同步。

工作表结构：
  1. 01_基本信息 : 客户名、vCenter地址、只读账密、截图模式、浏览器模式、是否启用大模型等
  2. 02_目标清单 : 群集与主机清单（支持 --sync 自动从 vCenter 只读拉取并增量保留人工勾选）
  3. 03_截图选项 : 仅“截图模式=自定义”时生效，按 是/否 自由勾选顶层标签、子菜单与详情钻取
  4. 04_告警阈值 : 中文阈值表，直接替代 config/thresholds.json
"""
import copy
import datetime
import getpass
import json
import os
import ssl
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT_DIR = Path(__file__).resolve().parent
COLLECTORS_DIR = ROOT_DIR / "collectors"
if str(COLLECTORS_DIR) not in sys.path:
    sys.path.insert(0, str(COLLECTORS_DIR))

from vsphere_ui.config import ROUTINE_CONFIG, build_full_config  # noqa: E402

SHEET_BASIC = "01_基本信息"
SHEET_TARGETS = "02_目标清单"
SHEET_SHOTS = "03_截图选项"
SHEET_THRESHOLDS = "04_告警阈值"

DEFAULT_THRESHOLDS_PATH = ROOT_DIR / "config" / "thresholds.json"

# 04_告警阈值 中文字段定义：(模块, 检查项说明, 单位, 内部键名, 类型)
THRESHOLD_META = [
    ("主机", "CPU近月均值-关注阈值", "%", "host.cpu_avg_warn_pct", "num"),
    ("主机", "CPU近月均值-严重阈值", "%", "host.cpu_avg_fail_pct", "num"),
    ("主机", "CPU近月峰值-关注阈值", "%", "host.cpu_max_warn_pct", "num"),
    ("主机", "内存近月均值-关注阈值", "%", "host.mem_avg_warn_pct", "num"),
    ("主机", "内存近月均值-严重阈值", "%", "host.mem_avg_fail_pct", "num"),
    ("主机", "内存近月峰值-关注阈值", "%", "host.mem_max_warn_pct", "num"),
    ("主机", "连续运行时长-提醒天数（0表示不报警）", "天", "host.uptime_warn_days", "num"),
    ("主机", "要求NTP/PTP时间同步服务运行", "是/否", "host.require_ntp_running", "bool"),
    ("主机", "要求虚拟交换机双上行链路冗余", "是/否", "host.require_dual_uplink", "bool"),
    ("存储", "数据存储使用率-关注阈值", "%", "datastore.used_warn_pct", "num"),
    ("存储", "数据存储使用率-严重阈值", "%", "datastore.used_fail_pct", "num"),
    ("存储", "数据存储剩余空间-关注下限", "GB", "datastore.free_warn_gb", "num"),
    ("存储", "存储读写延迟-关注阈值", "ms", "datastore.latency_warn_ms", "num"),
    ("存储", "存储读写延迟-严重阈值", "ms", "datastore.latency_fail_ms", "num"),
    ("虚拟机", "长期快照-关注天数", "天", "vm.snapshot_warn_days", "num"),
    ("虚拟机", "长期快照-严重天数", "天", "vm.snapshot_fail_days", "num"),
    ("虚拟机", "快照占用空间-关注阈值", "GB", "vm.snapshot_warn_gb", "num"),
    ("虚拟机", "检查开机虚拟机 VMware Tools 状态", "是/否", "vm.check_vmtools", "bool"),
    ("虚拟机", "检查虚拟机是否仍挂载 ISO 光盘", "是/否", "vm.check_mounted_iso", "bool"),
    ("群集", "群集未开启 vSphere HA 时提示关注", "是/否", "cluster.warn_ha_disabled", "bool"),
    ("群集", "群集未开启 vSphere DRS 时提示关注", "是/否", "cluster.warn_drs_disabled", "bool"),
]

HDR_FILL = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
MUTED_FONT = Font(color="64748B", size=9)
OFFLINE_TAG = "vCenter中已不存在"
REPORT_MODE_AUTO = "自动（有Word模板则填Word）"


def _clean_str(val) -> str:
    return str(val).strip() if val is not None else ""


def parse_bool(val, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    s = _clean_str(val).lower()
    if not s:
        return default
    if s in ("是", "y", "yes", "true", "1", "开启", "on", "√"):
        return True
    if s in ("否", "n", "no", "false", "0", "关闭", "off", "×"):
        return False
    return default


def bool_cn(flag: bool) -> str:
    return "是" if flag else "否"


def _style_header(ws, widths: list[int]):
    ws.freeze_panes = "A2"
    for col_idx, w in enumerate(widths, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = w


def _flatten_shot_rows(cfg: dict) -> list[list[str]]:
    """将配置树展开为 03_截图选项 的扁平表格行：[适用范围, 顶层标签, 分组, 子项名称, 是否截取, 钻取详情, 自动滚动]。"""
    rows = []

    def _emit_scope(scope_label: str, scope_cfg: dict):
        for top_key, top_val in scope_cfg.items():
            if top_key.startswith("_") or top_key in ("全局设置", "群集"):
                continue
            if isinstance(top_val, dict) and "enabled" in top_val:
                rows.append([
                    scope_label, top_key, "", top_key,
                    bool_cn(bool(top_val.get("enabled", False))),
                    bool_cn(bool(top_val.get("drill_down", False))),
                    bool_cn(bool(top_val.get("scroll", True))),
                ])
            elif isinstance(top_val, dict):
                for grp_key, grp_val in top_val.items():
                    if grp_key.startswith("_"):
                        continue
                    if isinstance(grp_val, dict) and "enabled" not in grp_val:
                        for item_key, item_val in grp_val.items():
                            if item_key.startswith("_"):
                                continue
                            if isinstance(item_val, bool):
                                rows.append([scope_label, top_key, grp_key, item_key, bool_cn(item_val), "否", "是"])
                            elif isinstance(item_val, dict):
                                rows.append([
                                    scope_label, top_key, grp_key, item_key,
                                    bool_cn(bool(item_val.get("enabled", False))),
                                    bool_cn(bool(item_val.get("drill_down", False))),
                                    bool_cn(bool(item_val.get("scroll", True))),
                                ])
                    else:
                        if isinstance(grp_val, bool):
                            rows.append([scope_label, top_key, "", grp_key, bool_cn(grp_val), "否", "是"])
                        elif isinstance(grp_val, dict):
                            rows.append([
                                scope_label, top_key, "", grp_key,
                                bool_cn(bool(grp_val.get("enabled", False))),
                                bool_cn(bool(grp_val.get("drill_down", False))),
                                bool_cn(bool(grp_val.get("scroll", True))),
                            ])

    _emit_scope("主机", cfg)
    if isinstance(cfg.get("群集"), dict):
        _emit_scope("群集", cfg["群集"])
    return rows


def _load_default_thresholds(path: Path | None = None) -> dict:
    p = path or DEFAULT_THRESHOLDS_PATH
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))
    return {"host": {}, "datastore": {}, "vm": {}, "cluster": {}}


def _get_nested(d: dict, dotted: str, default=None):
    cur = d
    for part in dotted.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return default
        cur = cur[part]
    return cur


def _set_nested(d: dict, dotted: str, val):
    parts = dotted.split(".")
    cur = d
    for p in parts[:-1]:
        cur = cur.setdefault(p, {})
    cur[parts[-1]] = val


def create_template(out_path: Path, customer_name: str = "示例客户", vc_url: str = "") -> Path:
    """生成带中文说明与下拉菜单校验的标准 4-Sheet Excel 巡检控制台模板。"""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    # ---- Sheet 1: 01_基本信息 ----
    ws1 = wb.active
    ws1.title = SHEET_BASIC
    ws1.append(["配置项", "配置值", "填写说明"])
    basic_rows = [
        ("客户名称", customer_name, "必填，显示在 PDF 报告封面与文件名中"),
        ("vCenter地址", vc_url, "必填，支持 IP 或完整网址，如 https://192.168.10.10"),
        ("只读用户名", "", "建议填 vCenter 只读账号；留空则运行时交互输入"),
        ("只读密码", "", "可留空（留空则运行时无回显输入或读取环境变量 VC_PASS）"),
        ("截图模式", "日常8图", "下拉选择：日常8图 / 自定义 / 全量 / 不截图"),
        ("浏览器模式", "显示窗口", "下拉选择：显示窗口 / 无头后台 / 复用本地Chrome(CDP)"),
        ("启用大模型", "是", "下拉选择：是 / 否（选否时仅用确定性规则引擎生成报告）"),
        ("交换机日志目录", "", "可选，放交换机 CLI .txt 的文件夹路径，留空跳过"),
        ("输出目录", "", "可选，留空默认输出到 output/<客户名称>/<日期>/"),
        ("Word报告模板", "", "可选，客户 Word 模板（或历史报告）路径，支持 .docx/.doc，如 examples/demo_report_template.docx"),
        ("报告输出方式", REPORT_MODE_AUTO, "下拉：自动（有Word模板则填Word）/ 仅填充Word模板 / 仅生成PDF报告 / Word和PDF都生成"),
    ]
    for r in basic_rows:
        ws1.append(list(r))
    _style_header(ws1, [18, 36, 58])

    dv_mode = DataValidation(type="list", formula1='"日常8图,自定义,全量,不截图"', allow_blank=False)
    dv_browser = DataValidation(type="list", formula1='"显示窗口,无头后台,复用本地Chrome(CDP)"', allow_blank=False)
    dv_yn1 = DataValidation(type="list", formula1='"是,否"', allow_blank=False)
    dv_report = DataValidation(
        type="list",
        formula1=f'"{REPORT_MODE_AUTO},仅填充Word模板,仅生成PDF报告,Word和PDF都生成"',
        allow_blank=False,
    )
    ws1.add_data_validation(dv_mode)
    ws1.add_data_validation(dv_browser)
    ws1.add_data_validation(dv_yn1)
    ws1.add_data_validation(dv_report)
    dv_mode.add("B6")
    dv_browser.add("B7")
    dv_yn1.add("B8")
    dv_report.add("B12")

    # ---- Sheet 2: 02_目标清单 ----
    ws2 = wb.create_sheet(SHEET_TARGETS)
    ws2.append(["对象类型", "所属群集", "对象名称", "是否截图", "备注", "Word标题别名(可留空)"])
    _style_header(ws2, [12, 22, 34, 12, 32, 28])
    dv_kind = DataValidation(type="list", formula1='"主机,群集"', allow_blank=True)
    dv_yn2 = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
    ws2.add_data_validation(dv_kind)
    ws2.add_data_validation(dv_yn2)
    dv_kind.add("A2:A500")
    dv_yn2.add("D2:D500")

    # ---- Sheet 3: 03_截图选项 ----
    ws3 = wb.create_sheet(SHEET_SHOTS)
    ws3.append(["适用范围", "顶层标签", "分组", "子项名称", "是否截取", "钻取详情", "自动滚动"])
    for row in _flatten_shot_rows(ROUTINE_CONFIG):
        ws3.append(row)
    _style_header(ws3, [12, 14, 16, 28, 12, 12, 12])
    dv_yn3 = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
    ws3.add_data_validation(dv_yn3)
    dv_yn3.add(f"E2:G{max(ws3.max_row + 50, 200)}")

    # ---- Sheet 4: 04_告警阈值 ----
    ws4 = wb.create_sheet(SHEET_THRESHOLDS)
    ws4.append(["模块", "检查项说明", "阈值", "单位", "内部键名(勿改)"])
    defaults = _load_default_thresholds()
    for mod, desc, unit, dotted, vtype in THRESHOLD_META:
        raw_v = _get_nested(defaults, dotted)
        disp_v = bool_cn(bool(raw_v)) if vtype == "bool" else raw_v
        ws4.append([mod, desc, disp_v, unit, dotted])
        ws4.cell(row=ws4.max_row, column=5).font = MUTED_FONT
    _style_header(ws4, [12, 36, 14, 10, 30])

    wb.save(out_path)
    return out_path


def load_excel_config(xlsx_path: Path, default_thresholds_path: Path | None = None) -> dict:
    """容错解析 4-Sheet Excel 控制台，返回标准化运行配置字典。"""
    xlsx_path = Path(xlsx_path)
    if not xlsx_path.exists():
        raise FileNotFoundError(f"找不到 Excel 配置文件：{xlsx_path}")

    wb = openpyxl.load_workbook(xlsx_path, data_only=True)

    # 1. 解析 01_基本信息
    basic_map = {}
    if SHEET_BASIC in wb.sheetnames:
        ws1 = wb[SHEET_BASIC]
        for row in ws1.iter_rows(min_row=2, values_only=True):
            if not row or not _clean_str(row[0]):
                continue
            basic_map[_clean_str(row[0])] = _clean_str(row[1]) if len(row) > 1 else ""

    shot_mode = basic_map.get("截图模式") or "日常8图"
    browser_mode = basic_map.get("浏览器模式") or "显示窗口"
    basic = {
        "customer_name": basic_map.get("客户名称") or xlsx_path.stem,
        "vc_url": basic_map.get("vCenter地址", ""),
        "vc_user": basic_map.get("只读用户名", ""),
        "vc_pass": basic_map.get("只读密码", ""),
        "shot_mode": shot_mode,
        "browser_mode": browser_mode,
        "use_llm": parse_bool(basic_map.get("启用大模型", "是"), default=True),
        "switch_logs": basic_map.get("交换机日志目录", ""),
        "out_dir": basic_map.get("输出目录", ""),
        "word_template": basic_map.get("Word报告模板", ""),
        "report_mode": basic_map.get("报告输出方式") or REPORT_MODE_AUTO,
    }

    # 2. 解析 02_目标清单
    has_rows = False
    hosts: list[str] = []
    clusters: list[str] = []
    aliases: dict[str, dict[str, str]] = {"hosts": {}, "clusters": {}}
    if SHEET_TARGETS in wb.sheetnames:
        ws2 = wb[SHEET_TARGETS]
        for row in ws2.iter_rows(min_row=2, values_only=True):
            if not row:
                continue
            kind = _clean_str(row[0]) if len(row) > 0 else ""
            name = _clean_str(row[2]) if len(row) > 2 else ""
            flag_raw = row[3] if len(row) > 3 else ""
            alias = _clean_str(row[5]) if len(row) > 5 else ""
            if not kind and not name:
                continue
            if not name:
                continue
            has_rows = True
            is_cluster = ("群集" in kind or kind.lower() == "cluster")
            if alias:
                aliases["clusters" if is_cluster else "hosts"][name] = alias
            if not parse_bool(flag_raw, default=False):
                continue
            if is_cluster:
                if name not in clusters:
                    clusters.append(name)
            else:
                if name not in hosts:
                    hosts.append(name)

    # 3. 解析 03_截图选项 -> 组装 shot_config
    if shot_mode == "全量":
        shot_config = build_full_config()
    elif shot_mode == "自定义" and SHEET_SHOTS in wb.sheetnames:
        shot_config = copy.deepcopy(ROUTINE_CONFIG)
        # 自定义模式下先将所有开关清零，再严格按 Sheet 3 勾选开启
        _reset_all_enabled(shot_config)
        ws3 = wb[SHEET_SHOTS]
        for row in ws3.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 5:
                continue
            scope = _clean_str(row[0])
            top = _clean_str(row[1])
            grp = _clean_str(row[2])
            item = _clean_str(row[3])
            if not top and not item:
                continue
            enabled = parse_bool(row[4], default=False)
            drill = parse_bool(row[5], default=False) if len(row) > 5 else False
            scroll = parse_bool(row[6], default=True) if len(row) > 6 else True
            if item == "事件":
                scroll = False
            target_scope = shot_config["群集"] if ("群集" in scope) else shot_config
            _apply_shot_row(target_scope, top, grp, item, enabled, drill, scroll)
    else:
        shot_config = copy.deepcopy(ROUTINE_CONFIG)

    # 4. 解析 04_告警阈值
    thresholds = _load_default_thresholds(default_thresholds_path)
    meta_by_key = {m[3]: m[4] for m in THRESHOLD_META}
    if SHEET_THRESHOLDS in wb.sheetnames:
        ws4 = wb[SHEET_THRESHOLDS]
        for row in ws4.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 5:
                continue
            raw_val = row[2]
            dotted = _clean_str(row[4])
            if not dotted or dotted not in meta_by_key:
                continue
            vtype = meta_by_key[dotted]
            if vtype == "bool":
                if _clean_str(raw_val) != "":
                    _set_nested(thresholds, dotted, parse_bool(raw_val, default=bool(_get_nested(thresholds, dotted, False))))
            else:
                if raw_val is None or _clean_str(raw_val) == "":
                    continue
                try:
                    num = float(raw_val)
                    _set_nested(thresholds, dotted, int(num) if num.is_integer() else num)
                except (ValueError, TypeError):
                    print(f"警告：04_告警阈值 中 {dotted} 的值 {raw_val!r} 不是有效数字，已回退默认值。", flush=True)

    return {
        "basic": basic,
        "targets": {"has_rows": has_rows, "hosts": hosts, "clusters": clusters, "aliases": aliases},
        "shot_config": shot_config,
        "thresholds": thresholds,
    }


def _reset_all_enabled(node):
    if not isinstance(node, dict):
        return
    if "enabled" in node:
        node["enabled"] = False
    for k, v in list(node.items()):
        if k in ("_说明", "全局设置"):
            continue
        if k == "_auto_discover_extra":
            node[k] = False
        elif isinstance(v, bool) and k not in ("drill_down", "expand_all", "expand_rows", "paginate", "scroll", "enabled"):
            node[k] = False
        elif isinstance(v, dict):
            _reset_all_enabled(v)


def _apply_shot_row(scope_cfg: dict, top: str, grp: str, item: str, enabled: bool, drill: bool, scroll: bool):
    if top not in scope_cfg:
        return
    top_node = scope_cfg[top]
    if isinstance(top_node, dict) and "enabled" in top_node:
        top_node["enabled"] = enabled
        top_node["scroll"] = scroll
        return
    if not isinstance(top_node, dict):
        return
    container = top_node.get(grp) if grp else top_node
    if not isinstance(container, dict) or item not in container:
        return
    cur = container[item]
    if isinstance(cur, bool):
        container[item] = enabled
    elif isinstance(cur, dict):
        cur["enabled"] = enabled
        if "drill_down" in cur:
            cur["drill_down"] = drill
        cur["scroll"] = scroll


def merge_inventory_rows(existing_rows: list[dict], live_clusters: list[str],
                         live_hosts: list[tuple[str, str]]) -> list[dict]:
    """增量合并已有目标清单与 vCenter 实时清单：保留人工勾选与备注，新对象默认“是”，下线对象标明并设“否”。"""
    existing_map = {(r["kind"], r["name"]): r for r in existing_rows}
    live_keys: set[tuple[str, str]] = set()
    merged: list[dict] = []

    for cl_name in sorted(set(live_clusters)):
        key = ("群集", cl_name)
        live_keys.add(key)
        prev = existing_map.get(key)
        merged.append({
            "kind": "群集",
            "cluster": cl_name,
            "name": cl_name,
            "enabled": prev["enabled"] if prev else "是",  # 日常仅截群集3张核心图，新群集默认开启
            "note": prev["note"] if prev else "",
            "alias": prev.get("alias", "") if prev else "",
        })

    for cl_name, h_name in sorted(live_hosts, key=lambda x: (x[0], x[1])):
        key = ("主机", h_name)
        live_keys.add(key)
        prev = existing_map.get(key)
        merged.append({
            "kind": "主机",
            "cluster": cl_name or "未分组",
            "name": h_name,
            "enabled": prev["enabled"] if prev else "是",
            "note": prev["note"] if prev else "",
            "alias": prev.get("alias", "") if prev else "",
        })

    # 保留已下线记录并在备注标出，不静默删除
    for row in existing_rows:
        key = (row["kind"], row["name"])
        if key not in live_keys:
            note = row["note"]
            if OFFLINE_TAG not in note:
                note = f"{note}；{OFFLINE_TAG}" if note else OFFLINE_TAG
            merged.append({
                "kind": row["kind"],
                "cluster": row["cluster"],
                "name": row["name"],
                "enabled": "否",
                "note": note,
                "alias": row.get("alias", ""),
            })

    return merged


def fetch_live_inventory(vc_url: str, user: str, pwd: str) -> tuple[list[str], list[tuple[str, str]]]:
    """通过 pyVmomi 严格只读拉取 vCenter 下的全部群集名与 (群集名, 主机名) 列表。"""
    import atexit
    from pyVim.connect import Disconnect, SmartConnect
    from pyVmomi import vim
    from vmware_api import get_all_objs, normalize_host

    host, port = normalize_host(vc_url)
    ctx = ssl._create_unverified_context()
    si = SmartConnect(host=host, user=user, pwd=pwd, port=port, sslContext=ctx)
    atexit.register(Disconnect, si)
    content = si.RetrieveContent()

    clusters = [c.name for c in get_all_objs(content, vim.ClusterComputeResource)]
    hosts = []
    for h in get_all_objs(content, vim.HostSystem):
        cl_name = h.parent.name if isinstance(getattr(h, "parent", None), vim.ClusterComputeResource) else "未分组"
        hosts.append((cl_name, h.name))
    return clusters, hosts


def sync_inventory_to_excel(xlsx_path: Path,
                            live_clusters: list[str] | None = None,
                            live_hosts: list[tuple[str, str]] | None = None) -> Path:
    """从 vCenter 拉取真实群集/主机清单并增量合并写回 02_目标清单；若文件被占用自动另存副本。"""
    xlsx_path = Path(xlsx_path)
    cfg = load_excel_config(xlsx_path)
    if live_clusters is None or live_hosts is None:
        vc_url = cfg["basic"]["vc_url"]
        if not vc_url:
            raise ValueError("01_基本信息 中未填写 vCenter地址，无法执行同步。")
        user = cfg["basic"]["vc_user"] or os.environ.get("VC_USER") or input("vCenter 只读用户名：").strip()
        pwd = cfg["basic"]["vc_pass"] or os.environ.get("VC_PASS") or getpass.getpass("vCenter 密码（输入时不显示）：")
        live_clusters, live_hosts = fetch_live_inventory(vc_url, user, pwd)

    wb = openpyxl.load_workbook(xlsx_path)
    ws2 = wb[SHEET_TARGETS]
    existing_rows = []
    for row in ws2.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        kind = _clean_str(row[0]) if len(row) > 0 else ""
        cl = _clean_str(row[1]) if len(row) > 1 else ""
        name = _clean_str(row[2]) if len(row) > 2 else ""
        en = _clean_str(row[3]) if len(row) > 3 else ""
        note = _clean_str(row[4]) if len(row) > 4 else ""
        alias = _clean_str(row[5]) if len(row) > 5 else ""
        if not name:
            continue
        existing_rows.append({
            "kind": "群集" if ("群集" in kind or kind.lower() == "cluster") else "主机",
            "cluster": cl,
            "name": name,
            "enabled": bool_cn(parse_bool(en, default=True)),
            "note": note,
            "alias": alias,
        })

    # 兼容旧版 5 列目标清单：同步时自动补齐第 6 列标题
    if not _clean_str(ws2.cell(row=1, column=6).value):
        hdr6 = ws2.cell(row=1, column=6, value="Word标题别名(可留空)")
        hdr6.fill = HDR_FILL
        hdr6.font = HDR_FONT
        hdr6.alignment = Alignment(horizontal="center", vertical="center")
        ws2.column_dimensions["F"].width = 28

    merged = merge_inventory_rows(existing_rows, live_clusters, live_hosts)
    if ws2.max_row > 1:
        ws2.delete_rows(2, ws2.max_row - 1)
    for r in merged:
        ws2.append([r["kind"], r["cluster"], r["name"], r["enabled"], r["note"], r.get("alias", "")])

    try:
        wb.save(xlsx_path)
        return xlsx_path
    except PermissionError:
        ts = datetime.datetime.now().strftime("%H%M%S")
        alt = xlsx_path.with_name(f"{xlsx_path.stem}_{ts}{xlsx_path.suffix}")
        print(f"提示：{xlsx_path.name} 正被 Excel/WPS 打开占用，已自动另存同步结果为：{alt.name}", flush=True)
        wb.save(alt)
        return alt
