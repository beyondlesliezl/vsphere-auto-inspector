# -*- coding: utf-8 -*-
"""
vSphere 跨版本只读页面交互与截图引擎（兼容 6.5 / 6.7 / 7.0 / 8.0）：
  - 严格只读安全检查（DANGEROUS_KEYWORDS 黑名单）
  - 自愈恢复（recover_ui：步骤出错自动关弹窗、复位滚动条，绝不连累后续步骤）
  - 顶层标签、左侧子导航（.vui-toc-tabs + clr-vertical-nav）与自动发现
  - 智能等待（加载遮罩、下拉框渲染、详情面板异步加载）
  - 摘要卡片全展开 + 虚拟交换机两级展开 + 表格逐行钻取详情 + 智能滚动分段截图
"""
import shutil
import time
from pathlib import Path

from .config import ALIASES, DANGEROUS_KEYWORDS, L, is_dangerous_text, log, sanitize_filename


class VSphereUI:
    def __init__(self, page, outdir: Path, args, default_max_rows: int = 30):
        self.page = page
        self.outdir = outdir
        self.args = args
        self.default_max_rows = default_max_rows

    # ---------- 等待与自愈恢复 ----------
    def settle(self, sec: float | None = None):
        time.sleep(self.args.settle if sec is None else sec)

    def recover_ui(self):
        """异常自愈：关闭任何残留弹窗/遮罩并复位滚动条，确保不会阻挡后续步骤。"""
        try:
            cancel_btn = self.page.locator(
                f".modal-footer button:visible:text-is('{L['cancel_btn']}'), "
                f".clr-modal button:visible:text-is('{L['cancel_btn']}'), "
                f"[role=dialog] button:visible:text-is('{L['cancel_btn']}')"
            ).first
            if cancel_btn.count() > 0:
                cancel_btn.click()
                time.sleep(0.6)
                return
        except Exception:
            pass
        try:
            if self.page.locator(".modal-dialog:visible, .clr-modal:visible, .k-window:visible, [role=dialog]:visible").count() > 0:
                self.page.keyboard.press("Escape")
                time.sleep(0.5)
        except Exception:
            pass

    def _safe_check_locator(self, loc, label_hint: str = ""):
        try:
            txt = (loc.inner_text(timeout=1000) or "").strip()
        except Exception:
            txt = label_hint
        try:
            aria = (loc.get_attribute("aria-label", timeout=500) or "").strip()
        except Exception:
            aria = ""
        combined = f"{txt} {aria}".strip()
        if is_dangerous_text(combined):
            raise RuntimeError(f"[只读安全拦截] 拒绝点击潜在写操作控件：{combined!r}")

    def click_text(self, label: str, timeout: int = 20000):
        candidates = ALIASES.get(label, [label])
        last_err = None
        for cand in candidates:
            try:
                loc = self.page.locator(f":visible:text-is('{cand}')").first
                loc.wait_for(state="visible", timeout=timeout)
                self._safe_check_locator(loc, cand)
                loc.click()
                self.settle()
                return cand
            except Exception as e:
                last_err = e
        raise RuntimeError(f"找不到可点击项 {candidates}：{last_err}")

    def clip(self) -> dict:
        """只截右侧主内容区（不含左侧清单树、顶部栏、底部近期任务）。"""
        pg = self.page
        vp = pg.viewport_size or pg.evaluate("() => ({width: window.innerWidth, height: window.innerHeight})")
        a = self.args
        try:
            tb = pg.locator(".inventory-tree:visible, [role=tree]:visible").first.bounding_box()
            left = tb["x"] + tb["width"] + 2
        except Exception:
            left = a.crop_left
        try:
            sb = pg.locator(f"input[placeholder*='{L['search_ph']}']:visible").first.bounding_box()
            top = sb["y"] + sb["height"] + 12
        except Exception:
            top = a.crop_top
        try:
            rt = pg.locator(f":visible:text-is('{L['recent_tasks']}')").first.bounding_box()
            bottom = rt["y"] - 2
        except Exception:
            bottom = vp["height"] - a.crop_bottom
        return {
            "x": max(0, left),
            "y": max(0, top),
            "width": max(200, vp["width"] - left),
            "height": max(200, bottom - top),
        }

    def wait_loading_done(self, timeout: float = 12.0):
        """等待右侧主内容区内的加载动画与“正在加载...”消失。"""
        rect = self.clip()
        deadline = time.time() + timeout
        while time.time() < deadline:
            busy = self.page.evaluate("""(rect) => {
                const spinners = [...document.querySelectorAll('.spinner, clr-spinner, .clr-spinner, .k-loading-image, .k-loading-mask')];
                if (spinners.some(s => s.offsetParent && s.getBoundingClientRect().left >= rect.x - 10)) return true;
                return [...document.querySelectorAll('div, span, p')].some(n => {
                    if (!n.offsetParent || n.children.length > 0) return false;
                    const r = n.getBoundingClientRect();
                    if (r.left < rect.x - 10 || r.top < rect.y - 10) return false;
                    const t = (n.textContent || '').trim();
                    return t === '正在加载...' || t === '正在加载' || t === 'Loading...';
                });
            }""", rect)
            if not busy:
                return
            time.sleep(0.4)

    # ---------- 顶层标签页 & 左侧子导航栏 ----------
    def click_top_tab(self, tab_label: str) -> bool:
        rect = self.clip()
        box = self.page.evaluate("""([label, rect]) => {
            const containers = document.querySelectorAll(
                'ul.nav.nav-tabs, [role="tablist"], clr-tabs, .clr-tabs, .vui-tabs, .object-tabs'
            );
            for (const c of containers) {
                if (!c.offsetParent) continue;
                const cr = c.getBoundingClientRect();
                if (cr.left < Math.max(150, rect.x - 40)) continue;
                if (cr.top > rect.y + 180) continue;
                for (const el of c.querySelectorAll('a, button, [role="tab"]')) {
                    if (!el.offsetParent) continue;
                    if ((el.textContent || '').trim() === label) {
                        const r = el.getBoundingClientRect();
                        return {x: r.left + r.width / 2, y: r.top + r.height / 2};
                    }
                }
            }
            return null;
        }""", [tab_label, rect])
        if box:
            self.page.mouse.click(box["x"], box["y"])
            self.settle()
            return True
        return False

    def wait_subnav_ready(self, timeout: int = 10000):
        try:
            self.page.locator(
                ".vui-toc-tabs li a:visible, clr-vertical-nav a:visible, "
                "clr-vertical-nav button.nav-link:visible, .clr-vertical-nav a:visible"
            ).first.wait_for(state="visible", timeout=timeout)
        except Exception:
            pass
        self.settle(0.8)

    def click_subnav(self, group_label: str, item_label: str) -> bool:
        """在监控/配置左侧子导航栏中，严格按「分组名 + 子项名」点击（兼容 6.x .vui-toc-tabs 与 7/8 clr-vertical-nav）。"""
        grp_cands = ALIASES.get(group_label, [group_label]) if group_label else [""]
        item_cands = ALIASES.get(item_label, [item_label])
        rect = self.clip()

        # 先尝试展开可能折叠的 Clarity 分组
        if grp_cands[0]:
            self.page.evaluate("""([grpCands, rect]) => {
                const nav = [...document.querySelectorAll('clr-vertical-nav, .clr-vertical-nav')]
                    .find(n => n.offsetParent && n.getBoundingClientRect().left >= rect.x - 30);
                if (!nav) return;
                for (const grp of nav.querySelectorAll('.nav-group, clr-vertical-nav-group')) {
                    const hdr = grp.querySelector('.nav-group-trigger, .nav-group-text');
                    const gt = hdr ? (hdr.textContent || '').trim().split('\\n')[0].trim() : '';
                    if (grpCands.includes(gt)) {
                        const btn = grp.querySelector('button.nav-group-trigger[aria-expanded="false"]');
                        if (btn) btn.click();
                    }
                }
            }""", [grp_cands, rect])

        box = self.page.evaluate("""([grpCands, itemCands, rect, blocked]) => {
            const pickBox = (el) => {
                el.scrollIntoView({block: 'nearest'});
                const r = el.getBoundingClientRect();
                return (r.width > 0 && r.height > 0) ? {x: r.left + r.width / 2, y: r.top + r.height / 2} : null;
            };

            // 1) vSphere 6.5 / 6.7 .vui-toc-tabs
            const toc = document.querySelector('.vui-toc-tabs');
            if (toc && toc.offsetParent) {
                for (const ul of toc.querySelectorAll('ul')) {
                    const prev = ul.previousElementSibling;
                    const gTitle = prev ? (prev.textContent || '').trim() : '';
                    if (grpCands[0] && !grpCands.includes(gTitle)) continue;
                    for (const a of ul.querySelectorAll('li a')) {
                        const t = (a.textContent || '').trim();
                        if (itemCands.includes(t) && !blocked.some(kw => t.includes(kw))) {
                            const b = pickBox(a);
                            if (b) return b;
                        }
                    }
                }
                for (const a of toc.querySelectorAll('li a')) {
                    const t = (a.textContent || '').trim();
                    if (itemCands.includes(t) && !blocked.some(kw => t.includes(kw))) {
                        const b = pickBox(a);
                        if (b) return b;
                    }
                }
            }

            // 2) vSphere 7 / 8 Clarity clr-vertical-nav
            const clrNav = [...document.querySelectorAll('clr-vertical-nav, .clr-vertical-nav')]
                .find(n => n.offsetParent && n.getBoundingClientRect().left >= rect.x - 30);
            if (clrNav) {
                // 优先按分组匹配，避免 系统->电源管理 与 硬件->电源管理 冲突
                if (grpCands[0]) {
                    for (const grp of clrNav.querySelectorAll('.nav-group, clr-vertical-nav-group')) {
                        const hdr = grp.querySelector('.nav-group-trigger, .nav-group-text');
                        const gt = hdr ? (hdr.textContent || '').trim().split('\\n')[0].trim() : '';
                        if (!grpCands.includes(gt)) continue;
                        for (const a of grp.querySelectorAll('a.nav-link, button.nav-link, a')) {
                            if (!a.offsetParent) continue;
                            const t = (a.textContent || '').trim();
                            if (itemCands.includes(t) && !blocked.some(kw => t.includes(kw))) {
                                const b = pickBox(a);
                                if (b) return b;
                            }
                        }
                    }
                }
                for (const a of clrNav.querySelectorAll('a.nav-link, button.nav-link, a')) {
                    if (!a.offsetParent) continue;
                    const t = (a.textContent || '').trim();
                    if (itemCands.includes(t) && !blocked.some(kw => t.includes(kw))) {
                        const b = pickBox(a);
                        if (b) return b;
                    }
                }
            }
            return null;
        }""", [grp_cands, item_cands, rect, list(DANGEROUS_KEYWORDS)])

        if box:
            self.page.mouse.click(box["x"], box["y"])
            self.settle()
            return True
        return False

    def discover_subnav_items(self) -> list[dict]:
        rect = self.clip()
        return self.page.evaluate("""(rect) => {
            const out = [];
            const seen = new Set();
            const add = (group, item) => {
                const key = group + '::' + item;
                if (item && !seen.has(key)) {
                    seen.add(key);
                    out.push({group, item});
                }
            };
            const toc = document.querySelector('.vui-toc-tabs');
            if (toc && toc.offsetParent) {
                toc.querySelectorAll('ul').forEach(ul => {
                    const prev = ul.previousElementSibling;
                    const grp = (prev && prev.classList.contains('toc-tabs-title')) ? prev.textContent.trim() : '';
                    ul.querySelectorAll('li a').forEach(a => {
                        if (a.offsetParent) add(grp, (a.textContent || '').trim());
                    });
                });
                return out;
            }
            const clrNav = [...document.querySelectorAll('clr-vertical-nav, .clr-vertical-nav')]
                .find(n => n.offsetParent && n.getBoundingClientRect().left >= rect.x - 30);
            if (clrNav) {
                clrNav.querySelectorAll('button.nav-group-trigger[aria-expanded="false"]').forEach(b => b.click());
                clrNav.querySelectorAll('a.nav-link, button.nav-link').forEach(a => {
                    if (!a.offsetParent) return;
                    let grp = '';
                    const gEl = a.closest('.nav-group, clr-vertical-nav-group');
                    if (gEl) {
                        const hdr = gEl.querySelector('.nav-group-text, .nav-group-trigger');
                        if (hdr) grp = (hdr.textContent || '').trim().split('\\n')[0].trim();
                    }
                    add(grp, (a.textContent || '').trim());
                });
            }
            return out;
        }""", rect) or []

    # ---------- 只读下拉框 & 性能图表弹窗 ----------
    def wait_main_select(self, keyword: str = "", timeout: float = 15.0) -> bool:
        rect = self.clip()
        deadline = time.time() + timeout
        while time.time() < deadline:
            for sel in self.page.locator("select:visible").all():
                try:
                    box = sel.bounding_box()
                    if box and (box["x"] < rect["x"] - 10 or box["y"] > rect["y"] + rect["height"] + 10):
                        continue
                    if not keyword:
                        return True
                    opts = [o.strip() for o in sel.locator("option").all_text_contents()]
                    if any(keyword in o for o in opts):
                        return True
                except Exception:
                    continue
            time.sleep(0.5)
        return False

    def pick(self, candidates: list[str], wait_timeout: float = 15.0) -> str:
        rect = self.clip()
        deadline = time.time() + wait_timeout
        seen = []
        while True:
            seen = []
            for sel in self.page.locator("select:visible").all():
                try:
                    box = sel.bounding_box()
                    if box and (box["x"] < rect["x"] - 10 or box["y"] > rect["y"] + rect["height"] + 10):
                        continue
                except Exception:
                    pass
                opts = [o.strip() for o in sel.locator("option").all_text_contents()]
                seen.append(opts)
                for exact in (True, False):
                    for cand in candidates:
                        for o in opts:
                            if (o == cand) if exact else (cand in o):
                                cur = sel.evaluate("s => s.options[s.selectedIndex] ? s.options[s.selectedIndex].textContent.trim() : ''")
                                if cur != o:
                                    sel.select_option(label=o)
                                    self.settle()
                                return o
            if time.time() >= deadline:
                break
            time.sleep(0.5)
        raise RuntimeError(f"找不到下拉项 {candidates}；主内容区下拉项有：{seen}")

    def pick_optional(self, candidates: list[str], wait_timeout: float = 10.0) -> str | None:
        try:
            return self.pick(candidates, wait_timeout=wait_timeout)
        except Exception as e:
            log(f"      (提示) 未匹配到下拉项 {candidates}：{e}")
            return None

    def enable_counter(self, label: str):
        """打开“图表选项”并勾选计数器（兼容 6.x Kendo tr[role=row] 与 8.0 Clarity clr-dg-row）。"""
        self.click_text(L["chart_opts"])
        try:
            row_loc = self.page.locator(
                ".modal-dialog clr-dg-row:visible, .clr-modal clr-dg-row:visible, "
                "clr-dg-row:visible, tr[role=row]:visible, [role=dialog] [role=row]:visible"
            ).first
            row_loc.wait_for(state="visible", timeout=15000)

            res = self.page.evaluate("""(lab) => {
                const scope = document.querySelector('.modal-dialog, .clr-modal, .k-window, [role="dialog"]') || document;
                const rows = [...scope.querySelectorAll('clr-dg-row, tr[role="row"], [role="row"]')]
                    .filter(r => r.offsetParent && (r.textContent || '').includes(lab));
                if (!rows.length) return {status: 'norow'};
                const row = rows[0];
                row.scrollIntoView({block: 'nearest'});
                const cb = row.querySelector('input[type="checkbox"]');
                if (!cb) return {status: 'nocb'};
                if (cb.checked) return {status: 'ok'};
                const lbl = row.querySelector('clr-checkbox-wrapper label, .clr-checkbox-wrapper label, label');
                if (lbl && lbl.offsetParent) lbl.click();
                else cb.click();
                if (!cb.checked) cb.click();
                if (cb.checked) return {status: 'ok'};
                const target = lbl || cb;
                const r = target.getBoundingClientRect();
                return {status: 'need_mouse', x: r.left + r.width / 2, y: r.top + r.height / 2};
            }""", label)

            if res.get("status") == "need_mouse":
                self.page.mouse.click(res["x"], res["y"])
                time.sleep(0.4)
            elif res.get("status") != "ok":
                raise RuntimeError(f"图表选项里未能勾选“{label}”（结果：{res}）")

            ok_btn = self.page.locator(
                f".modal-footer button:visible:text-is('{L['ok_btn']}'), "
                f".clr-modal button:visible:text-is('{L['ok_btn']}'), "
                f"button:visible:text-is('{L['ok_btn']}')"
            ).first
            ok_btn.wait_for(state="visible", timeout=5000)
            ok_btn.click()
            self.settle()
        except Exception:
            self.recover_ui()
            raise

    def wait_chart(self):
        try:
            self.page.locator(f":visible:text-is('{L['legend']}')").first.wait_for(timeout=25000)
        except Exception:
            pass
        self.settle(2.5)

    # ---------- 截图 & 自动滚动分段 ----------
    def raw_shot(self, out_path: Path):
        out_path.parent.mkdir(parents=True, exist_ok=True)
        if self.args.no_crop:
            self.page.screenshot(path=str(out_path))
        else:
            self.page.screenshot(path=str(out_path), clip=self.clip())
        log(f"    ✓ {out_path.relative_to(self.outdir)}")

    def _scroll_main(self, clip_rect: dict, action: str, target_top: int = 0) -> dict:
        return self.page.evaluate("""([rect, action, targetTop]) => {
            const isScrollable = (el) => {
                if (!el || !el.offsetParent) return false;
                if (el.scrollHeight <= el.clientHeight + 25 || el.clientHeight < 150) return false;
                const st = getComputedStyle(el);
                if (!/(auto|scroll)/.test(st.overflowY)) return false;
                const r = el.getBoundingClientRect();
                if (r.width < 280 || r.left < rect.x - 40) return false;
                if (el.matches('.vui-toc-tabs, clr-vertical-nav, .clr-vertical-nav, nav')) return false;
                return true;
            };
            const preferred = [
                '.virtual-switches-container', '.outer-tab-content', '.vui-tab-content',
                '.k-grid-content', '.datagrid-table-wrapper', '.content-area'
            ];
            let cands = [];
            for (const sel of preferred) {
                for (const el of document.querySelectorAll(sel)) {
                    if (isScrollable(el)) {
                        const r = el.getBoundingClientRect();
                        cands.push({el, area: r.width * r.height});
                    }
                }
            }
            if (!cands.length) {
                for (const el of document.querySelectorAll('div, section, main')) {
                    if (isScrollable(el)) {
                        const r = el.getBoundingClientRect();
                        cands.push({el, area: r.width * r.height});
                    }
                }
            }
            if (!cands.length) return {found: false};
            cands.sort((a, b) => b.area - a.area);
            const el = cands[0].el;
            if (action === 'reset') el.scrollTop = 0;
            else if (action === 'set') el.scrollTop = targetTop;
            return {found: true, scrollTop: el.scrollTop, scrollHeight: el.scrollHeight, clientHeight: el.clientHeight};
        }""", [clip_rect, action, target_top])

    def shot_scrolled(self, target_dir: Path, name: str, scroll: bool = True,
                      max_scrolls: int = 8, mirror_dir: Path | None = None) -> list[Path]:
        target_dir.mkdir(parents=True, exist_ok=True)
        saved = []
        base_path = target_dir / f"{name}.png"
        if not scroll or max_scrolls <= 1:
            self.raw_shot(base_path)
            saved.append(base_path)
        else:
            rect = self.clip()
            info = self._scroll_main(rect, "reset")
            if not info.get("found"):
                self.raw_shot(base_path)
                saved.append(base_path)
            else:
                time.sleep(0.3)
                self.raw_shot(base_path)
                saved.append(base_path)

                prev_top, ch, sh = info["scrollTop"], info["clientHeight"], info["scrollHeight"]
                step_px = max(150, int(ch * 0.85))
                for idx in range(2, max_scrolls + 1):
                    if prev_top + ch >= sh - 10:
                        break
                    res = self._scroll_main(rect, "set", min(prev_top + step_px, sh))
                    cur_top = res.get("scrollTop", prev_top)
                    if cur_top <= prev_top + 10:
                        break
                    time.sleep(0.6)
                    p_idx = target_dir / f"{name}_p{idx}.png"
                    self.raw_shot(p_idx)
                    saved.append(p_idx)
                    prev_top, sh = cur_top, res.get("scrollHeight", sh)
                self._scroll_main(rect, "reset")

        if mirror_dir is not None:
            mirror_dir.mkdir(parents=True, exist_ok=True)
            for sp in saved:
                try:
                    shutil.copy2(sp, mirror_dir / sp.name)
                except Exception:
                    pass
        return saved

    # ---------- 摘要卡片 & 配置面板展开 ----------
    def expand_summary_cards(self):
        """自动展开摘要页的折叠卡片与 Clarity stack-block（兼容 6.x/7.x/8.0）。"""
        total = self.page.evaluate("""() => {
            let count = 0;
            document.querySelectorAll('.vx-portlet.collapsed > .portlet-titlebar').forEach(hdr => {
                if (hdr.offsetParent) { hdr.scrollIntoView({block: 'nearest'}); hdr.click(); count++; }
            });
            return count;
        }""")
        if total:
            time.sleep(0.7)

        rect = self.clip()
        for _ in range(4):
            n = self.page.evaluate("""([rect, blocked]) => {
                let count = 0;
                const targets = [
                    ...document.querySelectorAll('clr-stack-block.stack-block-expandable:not(.stack-block-expanded) > dt.stack-block-label'),
                    ...document.querySelectorAll('clr-stack-block.stack-block-expandable:not(.stack-block-expanded) button.stack-block-label'),
                    ...document.querySelectorAll('.vx-portlets button[aria-expanded="false"], .card button[aria-expanded="false"]')
                ];
                for (const el of targets) {
                    if (!el.offsetParent) continue;
                    const r = el.getBoundingClientRect();
                    if (r.left < rect.x - 10) continue;
                    if (el.closest('.dropdown, clr-dropdown, .btn-group, .vui-action-bar')) continue;
                    const txt = (el.textContent || '').trim();
                    if (blocked.some(kw => txt.includes(kw))) continue;
                    el.scrollIntoView({block: 'nearest'});
                    el.click();
                    count++;
                }
                return count;
            }""", [rect, list(DANGEROUS_KEYWORDS)])
            total += n
            if not n:
                break
            time.sleep(0.7)

        if total:
            log(f"      已自动展开 {total} 个摘要折叠项")
            self.settle(0.8)

    def expand_configure_panels(self):
        """逐个展开配置页内的折叠面板（虚拟交换机两级折叠 + Clarity 手风琴 + stack-block）。"""
        rect = self.clip()
        total = 0
        for _ in range(35):
            box = self.page.evaluate("""([rect, blocked]) => {
                const sels = [
                    'expandable-section clr-icon.expandable-section-arrow[dir="right"]',
                    'expandable-section cds-icon.expandable-section-arrow[direction="right"]',
                    'div.vsphere-icon-caret_collapsed',
                    'clr-accordion-panel button.clr-accordion-header-button[aria-expanded="false"]',
                    'clr-stack-block.stack-block-expandable:not(.stack-block-expanded) > dt.stack-block-label',
                    'button.expand-button[aria-expanded="false"]'
                ];
                for (const sel of sels) {
                    for (const el of document.querySelectorAll(sel)) {
                        const r = el.getBoundingClientRect();
                        if (r.width === 0 || r.height === 0 || r.left < rect.x + 120) continue;
                        const target = el.closest('.expandable-section-header') || el;
                        const txt = (target.textContent || '').trim();
                        if (blocked.some(kw => txt.includes(kw))) continue;
                        target.scrollIntoView({block: 'nearest'});
                        const tr = target.getBoundingClientRect();
                        return {x: tr.left + Math.min(16, tr.width / 2), y: tr.top + tr.height / 2};
                    }
                }
                return null;
            }""", [rect, list(DANGEROUS_KEYWORDS)])
            if not box:
                break
            self.page.mouse.click(box["x"], box["y"])
            total += 1
            time.sleep(0.75)

        if total:
            log(f"      已自动展开 {total} 个配置折叠项（交换机/拓扑节点）")
            self.settle(0.8)

    # ---------- 主从表格钻取详情（严格只读） ----------
    def _primary_grid_op(self, action: str, row_index: int = -1):
        """统一操作右侧上半部分主表格（list 获取全部行 / box 获取某行首个文本格坐标）。"""
        rect = self.clip()
        return self.page.evaluate("""([rect, action, rowIndex]) => {
            const grids = [...document.querySelectorAll('.k-grid, clr-datagrid, .datagrid-host')].filter(g => {
                if (!g.offsetParent) return false;
                const r = g.getBoundingClientRect();
                return r.left >= rect.x + 120 && r.width > 250 && r.height > 40;
            });
            if (!grids.length) return action === 'list' ? [] : null;
            grids.sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top);
            const rows = [...grids[0].querySelectorAll('tbody tr:not(.k-grouping-row), clr-dg-row')].filter(r => r.offsetParent);

            if (action === 'list') {
                return rows.map((r, idx) => {
                    const cells = [...r.querySelectorAll('td, clr-dg-cell')]
                        .map(c => (c.textContent || '').replace(/\\u00a0/g, ' ').trim())
                        .filter(Boolean);
                    return {index: idx, label: cells[0] || ('row_' + (idx + 1))};
                });
            }
            const row = rows[rowIndex];
            if (!row) return null;
            const cells = [...row.querySelectorAll('td, clr-dg-cell')].filter(c =>
                c.offsetParent && !c.querySelector('input[type="checkbox"], button')
                && (c.textContent || '').replace(/\\u00a0/g, ' ').trim().length > 0
            );
            const target = cells[0] || row;
            target.scrollIntoView({block: 'nearest'});
            const r = target.getBoundingClientRect();
            return {x: r.left + Math.min(30, r.width / 2), y: r.top + r.height / 2};
        }""", [rect, action, row_index])

    def _detail_tabs_op(self, action: str, tab_name: str = ""):
        """统一操作下半部分详情子标签栏（list 获取可见子标签 / box 获取目标子标签坐标）。"""
        rect = self.clip()
        return self.page.evaluate("""([rect, action, tabName, blocked]) => {
            const containers = [...document.querySelectorAll(
                '.k-pane ul.nav, [role="tablist"], ul.nav, clr-tabs, .clr-tabs, .vui-tabs, .k-tabstrip-items'
            )].filter(c => {
                if (!c.offsetParent) return false;
                const r = c.getBoundingClientRect();
                return r.left >= rect.x + 120 && r.top > rect.y + 180;
            });
            if (!containers.length) return action === 'list' ? [] : null;
            containers.sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top);

            if (action === 'list') {
                const tabs = [];
                const seen = new Set();
                containers[0].querySelectorAll('a, button, [role="tab"], .k-link').forEach(el => {
                    if (!el.offsetParent) return;
                    const t = (el.textContent || '').trim();
                    if (!t || seen.has(t) || blocked.some(kw => t.includes(kw))) return;
                    seen.add(t);
                    tabs.push(t);
                });
                return tabs;
            }
            if (blocked.some(kw => tabName.includes(kw))) return null;
            for (const c of containers) {
                for (const el of c.querySelectorAll('a, button, [role="tab"], .k-link')) {
                    if (!el.offsetParent) continue;
                    if ((el.textContent || '').trim() === tabName) {
                        el.scrollIntoView({block: 'nearest'});
                        const r = el.getBoundingClientRect();
                        return {x: r.left + r.width / 2, y: r.top + r.height / 2};
                    }
                }
            }
            return null;
        }""", [rect, action, tab_name, list(DANGEROUS_KEYWORDS)])

    def wait_detail_pane_ready(self, timeout: float = 12.0) -> bool:
        rect = self.clip()
        deadline = time.time() + timeout
        time.sleep(0.5)
        while time.time() < deadline:
            ready = self.page.evaluate("""(rect) => {
                const loading = [...document.querySelectorAll('.spinner, clr-spinner, .k-loading-image, .k-loading-mask, div, span')].some(el => {
                    if (!el.offsetParent) return false;
                    const r = el.getBoundingClientRect();
                    if (r.left < rect.x + 100 || r.top < rect.y + 180) return false;
                    if (el.matches('.spinner, clr-spinner, .k-loading-image, .k-loading-mask')) return true;
                    if (el.children.length === 0) {
                        const t = (el.textContent || '').trim();
                        if (t === '正在加载...' || t === '正在加载' || t === 'Loading...') return true;
                    }
                    return false;
                });
                if (loading) return false;
                const panes = [...document.querySelectorAll('.k-pane, .detail-pane, .details-view')].filter(p => {
                    if (!p.offsetParent) return false;
                    const r = p.getBoundingClientRect();
                    return r.left >= rect.x + 100 && r.top > rect.y + 180 && r.height > 80;
                });
                if (!panes.length) return true;
                const bottom = panes[panes.length - 1];
                const hasTabs = bottom.querySelectorAll('ul.nav a, [role="tab"], .k-tabstrip-items .k-link').length > 0;
                const txt = (bottom.innerText || '').replace(/正在加载\\.{0,3}/g, '').trim();
                return hasTabs || txt.length > 45;
            }""", rect)
            if ready:
                time.sleep(0.35)
                return True
            time.sleep(0.4)
        return False

    def expand_datagrid_rows(self, max_clicks: int = 30) -> int:
        """展开 Clarity / Kendo 表格中所有带行内展开箭头（>）的行，如 vSphere 8.0 警报定义详情。"""
        rect = self.clip()
        total = 0
        for _ in range(max_clicks):
            box = self.page.evaluate("""(rect) => {
                // Clarity Datagrid 行展开按钮：button.datagrid-expandable-caret-button
                const btns = [...document.querySelectorAll(
                    'button.datagrid-expandable-caret-button, .datagrid-expandable-caret button, td.k-hierarchy-cell a.k-i-expand'
                )];
                for (const el of btns) {
                    if (!el.offsetParent || el.disabled) continue;
                    const r = el.getBoundingClientRect();
                    if (r.width === 0 || r.height === 0 || r.left < rect.x + 120) continue;
                    if (el.dataset.agyRowExpanded === '1') continue;
                    const aria = el.getAttribute('aria-expanded');
                    const icon = el.querySelector('cds-icon, clr-icon');
                    const dir = icon ? (icon.getAttribute('direction') || icon.getAttribute('dir') || '') : '';
                    const isCollapsed = (aria === 'false') || (dir === 'right') || el.classList.contains('k-i-expand');
                    if (!isCollapsed) continue;
                    el.dataset.agyRowExpanded = '1';
                    el.scrollIntoView({block: 'nearest'});
                    const tr = el.getBoundingClientRect();
                    return {x: tr.left + tr.width / 2, y: tr.top + tr.height / 2};
                }
                return null;
            }""", rect)
            if not box:
                break
            self.page.mouse.click(box["x"], box["y"])
            total += 1
            time.sleep(0.25)
        if total:
            log(f"      已展开 {total} 条表格行内详情")
            self.wait_loading_done(timeout=8)
            self.settle(0.6)
        return total

    def _click_next_datagrid_page(self) -> bool:
        """如果当前表格有分页且存在可用的“下一页”按钮（Clarity pagination-next），点击翻页。"""
        rect = self.clip()
        box = self.page.evaluate("""(rect) => {
            const btns = [...document.querySelectorAll(
                'button.pagination-next:not([disabled]), .pagination-next button:not([disabled])'
            )];
            for (const b of btns) {
                if (!b.offsetParent || b.disabled || b.getAttribute('aria-disabled') === 'true') continue;
                const r = b.getBoundingClientRect();
                if (r.left < rect.x + 120 || r.width === 0 || r.height === 0) continue;
                b.scrollIntoView({block: 'nearest'});
                const tr = b.getBoundingClientRect();
                return {x: tr.left + tr.width / 2, y: tr.top + tr.height / 2};
            }
            return null;
        }""", rect)
        if not box:
            return False
        self.page.mouse.click(box["x"], box["y"])
        self.settle(1.2)
        self.wait_loading_done(timeout=10)
        return True

    def capture_with_drilldown(self, out_dir: Path, item_name: str, opts: dict):
        safe_item = sanitize_filename(item_name)
        if opts.get("expand_all"):
            self.expand_configure_panels()

        self.wait_loading_done(timeout=8)
        if not opts.get("drill_down"):
            # 支持行内展开（如 8.0 警报定义 >）与表格翻页（如 1/3 -> 2/3 -> 3/3）
            if opts.get("expand_rows"):
                self.expand_datagrid_rows(max_clicks=opts.get("max_rows", self.default_max_rows))
            if opts.get("paginate"):
                page_idx = 1
                max_pages = 10
                while page_idx <= max_pages:
                    pname = safe_item if page_idx == 1 else f"{safe_item}_第{page_idx}页"
                    self.shot_scrolled(out_dir, pname, scroll=opts["scroll"], max_scrolls=opts["max_scrolls"])
                    if not self._click_next_datagrid_page():
                        break
                    page_idx += 1
                    if opts.get("expand_rows"):
                        self.expand_datagrid_rows(max_clicks=opts.get("max_rows", self.default_max_rows))
                return
            self.shot_scrolled(out_dir, safe_item, scroll=opts["scroll"], max_scrolls=opts["max_scrolls"])
            return

        item_dir = out_dir / safe_item
        self.shot_scrolled(item_dir, "00_总览", scroll=opts["scroll"], max_scrolls=opts["max_scrolls"])

        rows = self._primary_grid_op("list") or []
        if not rows:
            return
        max_rows = opts.get("max_rows", self.default_max_rows)
        if len(rows) > max_rows:
            log(f"      {item_name} 共 {len(rows)} 行，按上限只钻取前 {max_rows} 行")
            rows = rows[:max_rows]
        else:
            log(f"      {item_name} 识别到 {len(rows)} 行（{[r['label'] for r in rows[:5]]}），开始逐行查看详情……")

        want_tabs = opts.get("detail_tabs")
        for row in rows:
            r_idx = row["index"]
            r_label = sanitize_filename(row["label"], max_len=40)
            box = self._primary_grid_op("box", r_idx)
            if not box:
                continue
            self.page.mouse.click(box["x"], box["y"])
            self.wait_detail_pane_ready(timeout=12)

            avail_tabs = self._detail_tabs_op("list") or []
            if avail_tabs:
                tabs_to_visit = [t for t in avail_tabs if (not want_tabs or t in want_tabs)] or avail_tabs
                for t_idx, tab_name in enumerate(tabs_to_visit, 1):
                    tbox = self._detail_tabs_op("box", tab_name)
                    if tbox:
                        self.page.mouse.click(tbox["x"], tbox["y"])
                        self.wait_detail_pane_ready(timeout=8)
                        self.raw_shot(item_dir / f"{r_idx + 1:02d}_{r_label}_{t_idx:02d}_{sanitize_filename(tab_name)}.png")
            else:
                self.raw_shot(item_dir / f"{r_idx + 1:02d}_{r_label}.png")
