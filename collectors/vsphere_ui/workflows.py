# -*- coding: utf-8 -*-
"""
主机（Host）与群集（Cluster）巡检工作流引擎：
  - 统一 StepRunner：断点续传跳过、出错自动关闭残留弹窗（recover_ui）、瞬时超时自动重试 1 次
  - 复用监控/配置导航逻辑（消除主机与群集重复代码）
  - 方案 B 目录结构：原有 8 张主机图留在根目录兼容 Word 替换，同时自动镜像归档到分类子目录
"""
import shutil
import traceback
from pathlib import Path

from .config import ALIASES, L, VIEWS, any_enabled, is_dangerous_text, log, node_opts, sanitize_filename
from .tree import InventoryTree
from .ui import VSphereUI


class StepRunner:
    """负责单个主机或群集下的所有截图步骤执行、失败自愈与重试。"""

    def __init__(self, ui: VSphereUI, target_dir: Path, force: bool = False,
                 verbose: bool = False, retries: int = 1):
        self.ui = ui
        self.target_dir = target_dir
        self.force = force
        self.verbose = verbose
        self.retries = max(0, retries)
        self.results: list[bool] = []

    def run(self, step_label: str, check_path: Path, fn, on_retry_reset=None) -> bool:
        if check_path.exists() and not self.force:
            log(f"    - 已存在，跳过 {step_label}")
            self.results.append(True)
            return True

        last_err = None
        for attempt in range(self.retries + 1):
            try:
                fn()
                self.results.append(True)
                return True
            except Exception as e:
                last_err = e
                # 每次失败先立即执行自愈恢复（关闭任何残留弹窗，避免影响重试或后续步骤）
                self.ui.recover_ui()
                if on_retry_reset:
                    on_retry_reset()
                if attempt < self.retries:
                    log(f"    ! {step_label} 第 {attempt + 1} 次尝试失败（{e}），自愈后重试……")
                    self.ui.settle(1.0)
                    continue

        log(f"    ✗ {step_label} 失败：{last_err}")
        try:
            err_name = f"_错误_{sanitize_filename(step_label)}.png"
            self.ui.page.screenshot(path=str(self.target_dir / err_name))
        except Exception:
            pass
        if self.verbose:
            traceback.print_exc()
        self.results.append(False)
        return False

    @property
    def all_ok(self) -> bool:
        return all(self.results)


class InspectionWorkflow:
    def __init__(self, tree: InventoryTree, ui: VSphereUI, outdir: Path, cfg: dict, args):
        self.tree = tree
        self.ui = ui
        self.outdir = outdir
        self.cfg = cfg
        self.args = args
        g = cfg.get("全局设置", {})
        self.default_scroll = bool(g.get("默认自动滚动分段", True))
        self.default_max_scrolls = int(g.get("单页最大滚动屏数", 8))
        self.default_max_rows = int(g.get("详情遍历最大行数", 30))

    # ==================== 主机（Host）巡检 ====================
    def run_host(self, h: dict) -> bool:
        host = h["name"]
        host_dir = self.outdir / sanitize_filename(h["cluster"] or "未分组") / sanitize_filename(host)
        host_dir.mkdir(parents=True, exist_ok=True)
        self.tree.select_host(host)

        runner = StepRunner(self.ui, host_dir, force=self.args.force,
                            verbose=self.args.verbose, retries=self.args.retries)

        # 1. 摘要（原 01_摘要.png + 镜像至 摘要/）
        sum_opts = node_opts(self.cfg.get("摘要", False), self.default_scroll, self.default_max_scrolls)
        if sum_opts["enabled"]:
            def _do_summary():
                if not self.ui.click_top_tab(L["tab_summary"]):
                    self.ui.click_text(L["tab_summary"])
                if sum_opts["expand_all"]:
                    self.ui.expand_summary_cards()
                self.ui.shot_scrolled(
                    host_dir, "01_摘要",
                    scroll=sum_opts["scroll"], max_scrolls=sum_opts["max_scrolls"],
                    mirror_dir=host_dir / "摘要",
                )
            runner.run("01_摘要", host_dir / "01_摘要.png", _do_summary)

        # 2. 虚拟机（原 02_虚拟机.png + 镜像至 虚拟机/）
        vm_opts = node_opts(self.cfg.get("虚拟机", False), self.default_scroll, self.default_max_scrolls)
        if vm_opts["enabled"]:
            def _do_vms():
                if not self.ui.click_top_tab(L["tab_vms"]):
                    self.ui.click_text(L["tab_vms"])
                self.ui.wait_loading_done(timeout=8)
                self.ui.shot_scrolled(
                    host_dir, "02_虚拟机",
                    scroll=vm_opts["scroll"], max_scrolls=vm_opts["max_scrolls"],
                    mirror_dir=host_dir / "虚拟机",
                )
            runner.run("02_虚拟机", host_dir / "02_虚拟机.png", _do_vms)

        # 3. 监控
        mon_cfg = self.cfg.get("监控", {})
        if any_enabled(mon_cfg):
            self._run_monitor(host_dir, mon_cfg, runner, is_cluster=False)

        # 4. 配置
        cfg_cfg = self.cfg.get("配置", {})
        if any_enabled(cfg_cfg):
            self._run_configure(host_dir, cfg_cfg, runner, is_cluster=False)

        # 5~8. 其余顶层标签页
        self._run_flat_top_tabs(
            host_dir, self.cfg, runner,
            [("权限", L["tab_perms"]), ("数据存储", L["tab_datastores"]),
             ("网络", L["tab_networks"]), ("更新", L["tab_updates"])],
            prefix="",
        )
        return runner.all_ok

    # ==================== 群集（Cluster）巡检 ====================
    def run_cluster(self, cl: dict) -> bool:
        cl_name = cl["name"]
        cl_cfg = self.cfg.get("群集", {})
        if not any_enabled(cl_cfg):
            return True

        cl_dir = self.outdir / sanitize_filename(cl_name) / "_群集"
        cl_dir.mkdir(parents=True, exist_ok=True)
        self.tree.select_cluster(cl_name)

        runner = StepRunner(self.ui, cl_dir, force=self.args.force,
                            verbose=self.args.verbose, retries=self.args.retries)

        # 1. 群集摘要
        sum_opts = node_opts(cl_cfg.get("摘要", False), self.default_scroll, self.default_max_scrolls)
        if sum_opts["enabled"]:
            sum_dir = cl_dir / "摘要"
            def _do_cl_summary():
                if not self.ui.click_top_tab(L["tab_summary"]):
                    self.ui.click_text(L["tab_summary"])
                if sum_opts["expand_all"]:
                    self.ui.expand_summary_cards()
                self.ui.shot_scrolled(sum_dir, "摘要", scroll=sum_opts["scroll"], max_scrolls=sum_opts["max_scrolls"])
            runner.run("群集/摘要", sum_dir / "摘要.png", _do_cl_summary)

        # 2. 群集监控
        mon_cfg = cl_cfg.get("监控", {})
        if any_enabled(mon_cfg):
            self._run_monitor(cl_dir, mon_cfg, runner, is_cluster=True)

        # 3. 群集配置
        cfg_cfg = cl_cfg.get("配置", {})
        if any_enabled(cfg_cfg):
            self._run_configure(cl_dir, cfg_cfg, runner, is_cluster=True)

        # 4~9. 群集其余顶层标签页
        self._run_flat_top_tabs(
            cl_dir, cl_cfg, runner,
            [("权限", L["tab_perms"]), ("主机", L["tab_hosts"]), ("虚拟机", L["tab_vms"]),
             ("数据存储", L["tab_datastores"]), ("网络", L["tab_networks"]), ("更新", L["tab_updates"])],
            prefix="群集/",
        )
        return runner.all_ok

    # ==================== 共享子引擎：顶层平铺页 / 监控 / 配置 ====================
    def _run_flat_top_tabs(self, base_dir: Path, scope_cfg: dict, runner: StepRunner,
                           tabs: list[tuple[str, str]], prefix: str):
        for tab_key, tab_label in tabs:
            t_opts = node_opts(scope_cfg.get(tab_key, False), self.default_scroll, self.default_max_scrolls)
            if not t_opts["enabled"]:
                continue
            sub_dir = base_dir / tab_key
            def _do_top(tl=tab_label, sd=sub_dir, tk=tab_key, to=t_opts):
                if not self.ui.click_top_tab(tl):
                    log(f"    - 当前版本无顶层标签「{tl}」，跳过")
                    return
                self.ui.wait_loading_done(timeout=8)
                self.ui.shot_scrolled(sd, tk, scroll=to["scroll"], max_scrolls=to["max_scrolls"])
            runner.run(f"{prefix}{tab_key}", sub_dir / f"{tab_key}.png", _do_top)

    def _run_monitor(self, base_dir: Path, mon_cfg: dict, runner: StepRunner, is_cluster: bool):
        mon_dir = base_dir / "监控"
        prefix = "群集/" if is_cluster else ""
        visited_pairs: set[tuple[str, str]] = set()
        state = {"in_mon": False, "in_perf_adv": False}

        def reset_state():
            state["in_mon"] = False
            state["in_perf_adv"] = False

        def ensure_mon():
            if not state["in_mon"]:
                if not self.ui.click_top_tab(L["tab_monitor"]):
                    self.ui.click_text(L["tab_monitor"])
                self.ui.wait_subnav_ready()
                state["in_mon"] = True
                state["in_perf_adv"] = False

        def goto_perf_adv():
            ensure_mon()
            if not state["in_perf_adv"]:
                if not self.ui.click_subnav(L["perf_group"], L["perf_adv"]):
                    self.ui.click_text(L["perf_adv"])
                self.ui.wait_loading_done(timeout=12)
                self.ui.wait_main_select("", timeout=15)
                state["in_perf_adv"] = True
                visited_pairs.add((L["perf_group"], L["perf_adv"]))

        # ---- 性能 -> 高级 ----
        perf_cfg = mon_cfg.get("性能", {}) if isinstance(mon_cfg.get("性能"), dict) else {}
        if not is_cluster:
            adv_specs = [
                ("高级_CPU_最近一个月", "cpu", L["p_month"], "04_CPU使用情况", None, True),
                ("高级_内存_最近一个月", "mem", L["p_month"], "05_内存使用情况",
                 lambda: self.ui.enable_counter(L["mem_counter"]), True),
                ("高级_网络_最近一个月", "net", L["p_month"], "06_网络使用情况", None, True),
                ("高级_数据存储_实时", "ds", L["p_realtime"], "07_数据存储情况", None, True),
            ]
        else:
            adv_specs = [
                ("高级_CPU_最近一个月", "cpu", L["p_month"], "高级_CPU_最近一个月", None, False),
                ("高级_内存_最近一个月", "mem", L["p_month"], "高级_内存_最近一个月", None, False),
            ]

        for cfg_key, view_key, period, out_name, extra, root_compat in adv_specs:
            if not node_opts(perf_cfg.get(cfg_key, False))["enabled"]:
                continue
            target_dir = base_dir if root_compat else (mon_dir / "性能")
            mirror_dir = (mon_dir / "性能") if root_compat else None
            step_lbl = out_name if root_compat else f"{prefix}监控/性能/{out_name}"

            def _do_adv(vk=view_key, pd=period, td=target_dir, md=mirror_dir, on=out_name, ex=extra):
                goto_perf_adv()
                self.ui.pick(VIEWS[vk], wait_timeout=15)
                self.ui.wait_loading_done(timeout=10)
                self.ui.pick([pd], wait_timeout=15)
                self.ui.wait_loading_done(timeout=10)
                self.ui.pick_optional(VIEWS[vk], wait_timeout=8)
                self.ui.wait_loading_done(timeout=10)
                if ex and self.ui.page.locator(f":visible:text-is('{L['chart_opts']}')").count() > 0:
                    ex()
                self.ui.wait_chart()
                out_path = td / f"{on}.png"
                self.ui.raw_shot(out_path)
                if md is not None:
                    md.mkdir(parents=True, exist_ok=True)
                    try:
                        shutil.copy2(out_path, md / out_path.name)
                    except Exception:
                        pass

            runner.run(step_lbl, target_dir / f"{out_name}.png", _do_adv, on_retry_reset=reset_state)

        # ---- 性能 -> 概览（自动等待下拉框并切至最近一个月） ----
        ov_opts = node_opts(perf_cfg.get("概览", False), self.default_scroll, self.default_max_scrolls)
        if ov_opts["enabled"]:
            period = ov_opts.get("period") or L["p_month"]
            out_dir = mon_dir / "性能"
            fname = f"概览_{sanitize_filename(period)}"
            def _do_ov():
                ensure_mon()
                state["in_perf_adv"] = False
                if not self.ui.click_subnav(L["perf_group"], L["perf_overview"]):
                    raise RuntimeError("找不到 性能 -> 概览")
                visited_pairs.add((L["perf_group"], L["perf_overview"]))
                self.ui.wait_loading_done(timeout=12)
                self.ui.wait_main_select(period, timeout=15)
                picked = self.ui.pick_optional([period], wait_timeout=15)
                if picked:
                    log(f"      性能概览已切换时间范围：{picked}")
                self.ui.wait_loading_done(timeout=12)
                self.ui.settle(2.5)
                self.ui.shot_scrolled(out_dir, fname, scroll=ov_opts["scroll"], max_scrolls=ov_opts["max_scrolls"])
            runner.run(f"{prefix}监控/性能/概览", out_dir / f"{fname}.png", _do_ov, on_retry_reset=reset_state)

        # ---- 主机硬件运行状况（兼容 08_硬件状态.png + 镜像至 监控/） ----
        if not is_cluster:
            hw_opts = node_opts(mon_cfg.get("硬件运行状况", False), self.default_scroll, self.default_max_scrolls)
            if hw_opts["enabled"]:
                def _do_hw():
                    ensure_mon()
                    state["in_perf_adv"] = False
                    if not self.ui.click_subnav("", L["hw_health"]):
                        self.ui.click_text(L["hw_health"])
                    visited_pairs.add(("", L["hw_health"]))
                    self.ui.wait_loading_done(timeout=10)
                    self.ui.settle(2)
                    self.ui.shot_scrolled(
                        base_dir, "08_硬件状态",
                        scroll=hw_opts["scroll"], max_scrolls=hw_opts["max_scrolls"],
                        mirror_dir=mon_dir,
                    )
                runner.run("08_硬件状态", base_dir / "08_硬件状态.png", _do_hw, on_retry_reset=reset_state)

        # ---- 监控下其余分组与单页 ----
        skip_keys = {"_auto_discover_extra", "性能"} | (set() if is_cluster else {"硬件运行状况"})
        for key, val in mon_cfg.items():
            if key in skip_keys or key.startswith("_"):
                continue
            if isinstance(val, dict) and "enabled" not in val:
                for sub_name, sub_val in val.items():
                    s_opts = node_opts(sub_val, self.default_scroll, self.default_max_scrolls)
                    if not s_opts["enabled"]:
                        continue
                    if sub_name == "事件":
                        s_opts["scroll"] = False
                    out_dir = mon_dir / sanitize_filename(key)
                    fname = sanitize_filename(sub_name)
                    def _do_sub(g=key, it=sub_name, od=out_dir, fn=fname, so=s_opts):
                        ensure_mon()
                        state["in_perf_adv"] = False
                        if not self.ui.click_subnav(g, it):
                            log(f"    - 监控菜单无「{g}/{it}」，跳过")
                            return
                        visited_pairs.add((g, it))
                        self.ui.wait_loading_done(timeout=8)
                        self.ui.shot_scrolled(od, fn, scroll=so["scroll"], max_scrolls=so["max_scrolls"])
                    runner.run(f"{prefix}监控/{key}/{sub_name}", out_dir / f"{fname}.png", _do_sub, on_retry_reset=reset_state)
            else:
                s_opts = node_opts(val, self.default_scroll, self.default_max_scrolls)
                if not s_opts["enabled"]:
                    continue
                fname = sanitize_filename(key)
                def _do_flat(it=key, fn=fname, so=s_opts):
                    ensure_mon()
                    state["in_perf_adv"] = False
                    if not self.ui.click_subnav("", it):
                        log(f"    - 监控菜单无「{it}」，跳过")
                        return
                    visited_pairs.add(("", it))
                    self.ui.wait_loading_done(timeout=8)
                    self.ui.shot_scrolled(mon_dir, fn, scroll=so["scroll"], max_scrolls=so["max_scrolls"])
                runner.run(f"{prefix}监控/{key}", mon_dir / f"{fname}.png", _do_flat, on_retry_reset=reset_state)

        # ---- 自动发现其余未列出监控子项 ----
        if mon_cfg.get("_auto_discover_extra"):
            ensure_mon()
            for entry in self.ui.discover_subnav_items():
                grp, it = entry["group"], entry["item"]
                already = any(
                    (vg == grp or not vg or not grp) and (it == vi or it in ALIASES.get(vi, [vi]))
                    for vg, vi in visited_pairs
                )
                if already or is_dangerous_text(it):
                    continue
                out_dir = mon_dir / sanitize_filename(grp) if grp else mon_dir
                fname = sanitize_filename(it)
                allow_scroll = False if "事件" in it else self.default_scroll
                def _do_extra(g=grp, i=it, od=out_dir, fn=fname, sc=allow_scroll):
                    ensure_mon()
                    if self.ui.click_subnav(g, i):
                        self.ui.wait_loading_done(timeout=8)
                        self.ui.shot_scrolled(od, fn, scroll=sc, max_scrolls=self.default_max_scrolls)
                runner.run(f"{prefix}监控/{grp or '其他'}/{it}", out_dir / f"{fname}.png", _do_extra, on_retry_reset=reset_state)

    def _run_configure(self, base_dir: Path, cfg_cfg: dict, runner: StepRunner, is_cluster: bool):
        cfg_dir = base_dir / "配置"
        prefix = "群集/" if is_cluster else ""
        visited_pairs: set[tuple[str, str]] = set()
        state = {"in_cfg": False}

        def reset_state():
            state["in_cfg"] = False

        def ensure_cfg():
            if not state["in_cfg"]:
                if not self.ui.click_top_tab(L["tab_config"]):
                    self.ui.click_text(L["tab_config"])
                self.ui.wait_subnav_ready()
                state["in_cfg"] = True

        for grp_name, grp_val in cfg_cfg.items():
            if grp_name.startswith("_") or not isinstance(grp_val, dict):
                continue
            for item_name, item_val in grp_val.items():
                opts = node_opts(item_val, self.default_scroll, self.default_max_scrolls, self.default_max_rows)
                if not opts["enabled"]:
                    continue

                # 兼容主机原 03_时间配置.png + 镜像至 配置/系统/
                if not is_cluster and grp_name == "系统" and item_name == "时间配置":
                    def _do_time():
                        ensure_cfg()
                        if not self.ui.click_subnav(L["cfg_system"], L["cfg_time"]):
                            raise RuntimeError("找不到 系统 -> 时间配置")
                        visited_pairs.add(("系统", "时间配置"))
                        self.ui.wait_loading_done(timeout=8)
                        self.ui.settle(1.5)
                        self.ui.shot_scrolled(
                            base_dir, "03_时间配置",
                            scroll=opts["scroll"], max_scrolls=opts["max_scrolls"],
                            mirror_dir=cfg_dir / "系统",
                        )
                    runner.run("03_时间配置", base_dir / "03_时间配置.png", _do_time, on_retry_reset=reset_state)
                    continue

                grp_dir = cfg_dir / sanitize_filename(grp_name)
                safe_item = sanitize_filename(item_name)
                check_path = (grp_dir / safe_item / "00_总览.png") if opts["drill_down"] else (grp_dir / f"{safe_item}.png")

                def _do_item(g=grp_name, it=item_name, gd=grp_dir, op=opts):
                    ensure_cfg()
                    if not self.ui.click_subnav(g, it):
                        log(f"    - 配置菜单无「{g}/{it}」，跳过")
                        return
                    visited_pairs.add((g, it))
                    self.ui.capture_with_drilldown(gd, it, op)

                runner.run(f"{prefix}配置/{grp_name}/{item_name}", check_path, _do_item, on_retry_reset=reset_state)

        # ---- 自动发现其余未列出配置子项 ----
        if cfg_cfg.get("_auto_discover_extra"):
            ensure_cfg()
            for entry in self.ui.discover_subnav_items():
                grp, it = entry["group"], entry["item"]
                already = any(
                    (vg == grp or not vg) and (it == vi or it in ALIASES.get(vi, [vi]))
                    for vg, vi in visited_pairs
                )
                if already or is_dangerous_text(it):
                    continue
                grp_dir = cfg_dir / sanitize_filename(grp or "其他")
                safe_item = sanitize_filename(it)
                extra_opts = {
                    "enabled": True, "expand_all": False, "drill_down": True,
                    "scroll": self.default_scroll, "max_scrolls": self.default_max_scrolls,
                    "max_rows": self.default_max_rows, "detail_tabs": None,
                }
                def _do_extra(g=grp, i=it, gd=grp_dir, op=extra_opts):
                    ensure_cfg()
                    if self.ui.click_subnav(g, i):
                        self.ui.capture_with_drilldown(gd, i, op)
                runner.run(f"{prefix}配置/{grp or '其他'}/{it}", grp_dir / safe_item / "00_总览.png", _do_extra, on_retry_reset=reset_state)
