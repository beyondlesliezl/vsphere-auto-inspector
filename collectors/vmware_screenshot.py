# -*- coding: utf-8 -*-
"""
vCenter 主机与群集巡检批量截图 CLI 入口（重构模块化版 · 严格只读）

架构分层（collectors/vsphere_ui/）：
  - config.py    : 配置树模板、别名表、只读黑名单与路径清理
  - session.py   : 多站点独立 Cookie 持久化、--cdp auto 本地 Chrome 复用、无头模式
  - tree.py      : 跨版本清单树引擎（自动识别 6.5/6.7/7.0 Kendo 树与 7.0U3/8.0 Clarity CDK 树）
  - ui.py        : 严格只读页面交互、智能等待、弹窗自愈恢复、滚动分段与表格详情钻取
  - workflows.py : 统一 Host/Cluster 执行引擎、失败自动重试与方案 B 双份归档

用法示例：
  python collectors/vmware_screenshot.py --vc https://192.168.10.10 --list
  python collectors/vmware_screenshot.py --vc https://192.168.10.10 --only 192.168.10.11 --out output/shots
  python collectors/vmware_screenshot.py --vc https://192.168.10.10 --cdp auto --only-clusters Cluster-Prod --out output/shots
  python collectors/vmware_screenshot.py --vc https://192.168.10.10 --all --headless
"""
import argparse
import copy
import datetime
import json
import sys
import traceback
from pathlib import Path

# 确保直接以脚本方式运行时可导入同级 vsphere_ui 包
THIS_DIR = Path(__file__).resolve().parent
if str(THIS_DIR) not in sys.path:
    sys.path.insert(0, str(THIS_DIR))

from vsphere_ui.config import DEFAULT_SETTLE, ROUTINE_CONFIG, any_enabled, build_full_config, log
from vsphere_ui.session import SessionManager, open_vcenter_browser, resolve_session_path
from vsphere_ui.tree import InventoryTree
from vsphere_ui.ui import VSphereUI
from vsphere_ui.workflows import InspectionWorkflow


def load_config(args) -> dict:
    if args.all:
        log("模式：全量深度巡检（--all，全部群集与主机标签页全开 + 配置详情钻取）")
        return build_full_config()
    if args.config:
        p = Path(args.config)
        if not p.exists():
            sys.exit(f"找不到配置文件：{p}")
        log(f"模式：自定义配置树（{p}）")
        return json.loads(p.read_text(encoding="utf-8"))
    log("模式：默认日常巡检（原有 8 张核心图；可用 --config 或 --all 切换）")
    return copy.deepcopy(ROUTINE_CONFIG)


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="vCenter 主机与群集巡检批量截图（模块化跨版本只读版）")
    ap.add_argument("--vc", help="vCenter 地址，如 https://192.168.10.10")
    ap.add_argument("--only", help="只跑指定主机，多台用逗号分隔")
    ap.add_argument("--clusters", action="store_true", help="同时截取群集（Cluster）配置与监控")
    ap.add_argument("--no-clusters", action="store_true", help="强制跳过群集截图（即便 --all 开启）")
    ap.add_argument("--clusters-only", action="store_true", help="只截群集，不截主机")
    ap.add_argument("--only-clusters", help="只跑指定群集（如 Cluster-Prod,Cluster-DR），未传 --only 时跳过主机")
    ap.add_argument("--list", action="store_true", help="只列出识别到的群集和主机，不截图")
    ap.add_argument("--pattern", default="", help="按正则过滤主机名（--clusters-only 时过滤群集名）")
    ap.add_argument("--out", default="巡检截图", help="输出根目录")
    ap.add_argument("--force", action="store_true", help="强制覆盖已存在的截图")

    # 配置树控制
    ap.add_argument("--config", help="指定 JSON 配置文件路径")
    ap.add_argument("--all", action="store_true", help="一键全量模式")
    ap.add_argument("--init-config", metavar="PATH", help="生成日常巡检 JSON 配置模板并退出")
    ap.add_argument("--init-full-config", metavar="PATH", help="生成全量深度巡检 JSON 配置模板并退出")

    # 多站点会话 & 直连本地 Chrome
    ap.add_argument("--cdp", help="直连本机 Chrome：传 auto 读取 DevToolsActivePort，或传 http://127.0.0.1:9222")
    ap.add_argument("--storage-state", help="自定义 Cookie 文件路径（默认按站点 IP 存于 .sessions/）")
    ap.add_argument("--no-session", action="store_true", help="不读取也不保存 Cookie 会话")
    ap.add_argument("--reset-session", action="store_true", help="忽略旧 Cookie，强制重新登录并刷新保存")

    # 稳定性与显示参数
    ap.add_argument("--retries", type=int, default=1, help="单步失败自愈后的自动重试次数（默认 1）")
    ap.add_argument("--settle", type=float, default=DEFAULT_SETTLE, help="每步等待秒数（默认 2.2）")
    ap.add_argument("--width", type=int, default=2000)
    ap.add_argument("--height", type=int, default=1700)
    ap.add_argument("--no-crop", action="store_true", help="不裁剪，截整个窗口（排查用）")
    ap.add_argument("--crop-left", type=int, default=290)
    ap.add_argument("--crop-top", type=int, default=60)
    ap.add_argument("--crop-bottom", type=int, default=130)
    ap.add_argument("--channel", default="chrome", help="chrome=用本机 Chrome；留空则用 Playwright 自带 Chromium")
    ap.add_argument("--headless", action="store_true", help="无头模式运行（适合 Ubuntu Linux 服务器）")
    ap.add_argument("--verbose", action="store_true")
    return ap


def main(argv=None) -> int:
    ap = build_parser()
    args = ap.parse_args(argv)

    if args.init_config:
        p = Path(args.init_config)
        p.write_text(json.dumps(ROUTINE_CONFIG, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已生成日常巡检配置模板：{p.resolve()}")
        return 0
    if args.init_full_config:
        p = Path(args.init_full_config)
        p.write_text(json.dumps(build_full_config(), ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已生成全量巡检配置模板：{p.resolve()}")
        return 0
    if not args.vc:
        ap.error("必须提供 --vc 参数（例如 --vc https://192.168.10.10）")

    cfg = load_config(args)
    if (args.clusters or args.clusters_only or args.only_clusters) and not any_enabled(cfg.get("群集", {})):
        cfg["群集"] = build_full_config()["群集"]
        log("已自动启用全量「群集」截图配置树。")

    session_path = None if args.no_session else resolve_session_path(args.vc, args.storage_state, THIS_DIR)
    outdir = Path(args.out) / datetime.date.today().isoformat()
    outdir.mkdir(parents=True, exist_ok=True)

    with open_vcenter_browser(args, session_path) as (page, ctx, _attached_cdp):
        sess = SessionManager(page, ctx, args.vc, session_path, args)
        log("检查登录状态……")
        sess.ensure_logged_in()

        tree = InventoryTree(page, settle_sec=args.settle)
        tree.open_hosts_view()

        clusters = tree.list_clusters(args.pattern if (args.clusters_only or args.only_clusters) else "")
        hosts = tree.list_hosts(args.pattern)
        log(f"识别到 {len(clusters)} 个群集，{len(hosts)} 台主机")

        if args.list:
            print("=== 群集（Clusters）===")
            for cl in clusters:
                print(f"   [群集] {cl['name']}")
            print("=== 主机（Hosts）===")
            for h in hosts:
                print(f"   [{h['cluster'] or '未分组'}] {h['name']}")
            return 0

        run_clusters = any_enabled(cfg.get("群集", {})) and not args.no_clusters
        if args.only_clusters:
            want_cl = [x.strip() for x in args.only_clusters.split(",") if x.strip()]
            clusters = [cl for cl in clusters if cl["name"] in want_cl]
            if not clusters:
                log("--only-clusters 指定的群集不在清单里，请先用 --list 确认名字")

        run_hosts = not args.clusters_only and not (args.only_clusters and not args.only)
        if args.only:
            want = [x.strip() for x in args.only.split(",") if x.strip()]
            hosts = [h for h in hosts if h["name"] in want]
            if not hosts:
                log("--only 指定的主机不在清单里，请先用 --list 确认名字")

        g = cfg.get("全局设置", {})
        ui = VSphereUI(page, outdir, args, default_max_rows=int(g.get("详情遍历最大行数", 30)))
        wf = InspectionWorkflow(tree, ui, outdir, cfg, args)

        failed = []
        if run_clusters and clusters:
            for i, cl in enumerate(clusters, 1):
                log(f"[群集 {i}/{len(clusters)}] {cl['name']}")
                try:
                    if not wf.run_cluster(cl):
                        failed.append(f"群集:{cl['name']}")
                except Exception as e:
                    log(f"  群集 {cl['name']} 整体失败：{e}")
                    ui.recover_ui()
                    failed.append(f"群集:{cl['name']}")
                    if args.verbose:
                        traceback.print_exc()

        if run_hosts and hosts:
            for i, h in enumerate(hosts, 1):
                log(f"[主机 {i}/{len(hosts)}] [{h['cluster']}] {h['name']}")
                try:
                    if not wf.run_host(h):
                        failed.append(h["name"])
                except Exception as e:
                    log(f"  主机 {h['name']} 整体失败：{e}")
                    ui.recover_ui()
                    failed.append(h["name"])
                    if args.verbose:
                        traceback.print_exc()

        sess.save()
        log(f"完成。图片在：{outdir.resolve()}")
        if failed:
            log("有失败项的对象：" + ", ".join(failed) + "  （重新运行会自动跳过已截好的图）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
