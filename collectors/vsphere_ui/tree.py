# -*- coding: utf-8 -*-
"""
跨版本 vSphere 左侧清单树适配器：
  - vSphere 7.0 U3 / 8.0：Angular CDK 扁平树 + Clarity（cdk-tree-node[role="treeitem"]）
  - vSphere 6.5 / 6.7 / 早期 7.0：Kendo UI 嵌套树（[role=tree] .k-in + .k-sprite）

统一抽象出：open_hosts_view / expand_all / list_hosts / list_clusters / select_host / select_cluster。
"""
import re
import time

from .config import L, log


class InventoryTree:
    def __init__(self, page, settle_sec: float = 2.2):
        self.page = page
        self.settle_sec = settle_sec
        self.engine = "unknown"

    def _settle(self, sec: float | None = None):
        time.sleep(self.settle_sec if sec is None else sec)

    def detect_engine(self) -> str:
        eng = self.page.evaluate("""() => {
            if (document.querySelector('cdk-tree-node[role="treeitem"]')) return 'cdk';
            if (document.querySelector('[role=tree] .k-in')) return 'kendo';
            return 'unknown';
        }""")
        if eng != "unknown" and eng != self.engine:
            self.engine = eng
            label = "Clarity CDK 树 (vSphere 7.0U3/8.0)" if eng == "cdk" else "Kendo 树 (vSphere 6.5/6.7/7.0)"
            log(f"自动识别清单树引擎：{label}")
        return eng

    def open_hosts_view(self):
        tree_loc = self.page.locator("[role=tree]:visible, cdk-tree:visible, .inventory-tree:visible").first
        # 登录后左侧清单树常比顶部搜索框晚 2~6 秒渲染，先静默等待出现
        try:
            tree_loc.wait_for(state="visible", timeout=12000)
        except Exception:
            self._navigate_to_inventory()
            tree_loc.wait_for(state="visible", timeout=30000)

        # vSphere 8.0 清单面板顶部有 4 个视图图标，仅当未选中“主机和群集”时才切换
        hc_icon = self.page.locator(".inventory-tree .vsphere-icon-cluster-24x:visible").first
        if hc_icon.count() > 0:
            try:
                li = hc_icon.locator("xpath=ancestor::li[1]")
                btn = li.locator("button, a").first
                if btn.count() > 0:
                    li_cls = li.get_attribute("class") or ""
                    btn_cls = btn.get_attribute("class") or ""
                    is_active = (
                        btn.get_attribute("aria-selected") == "true"
                        or "active" in btn_cls
                        or "active" in li_cls
                    )
                    if not is_active:
                        btn.click()
                        self._settle(1.5)
            except Exception:
                pass

        # 等待至少一个树节点渲染出来
        try:
            self.page.locator("[role=tree] .k-in, cdk-tree-node[role=treeitem]").first.wait_for(timeout=15000)
        except Exception:
            pass
        self._settle(1.0)
        self.detect_engine()
        self.expand_all()

    def _navigate_to_inventory(self):
        for nav_label in (L["nav_hosts"], "清单"):
            loc = self.page.locator(f":visible:text-is('{nav_label}')").first
            if loc.count() > 0:
                loc.click()
                self._settle()
                return
        menu = self.page.locator(":visible:text-is('菜单')").first
        if menu.count() > 0:
            menu.click()
            self._settle(1.0)
            for nav_label in ("清单", L["nav_hosts"]):
                loc = self.page.locator(f":visible:text-is('{nav_label}')").first
                if loc.count() > 0:
                    loc.click()
                    self._settle()
                    return

    def expand_all(self):
        """状态驱动展开 vCenter / 数据中心 / 群集 / 文件夹节点（跳过主机和虚拟机）。"""
        js_click_next = """() => {
            // 1) Clarity CDK 树 (vSphere 7.0U3 / 8.0)
            const cdkNodes = [...document.querySelectorAll('cdk-tree-node[role="treeitem"]')];
            if (cdkNodes.length) {
                const target = cdkNodes.find(n => {
                    if (n.dataset.agyExpanded === '1') return false;
                    if (n.getAttribute('aria-expanded') !== 'false') return false;
                    const caret = n.querySelector('button.clr-treenode-caret');
                    if (!caret || !caret.offsetParent || caret.disabled) return false;
                    const ic = n.querySelector('span[class*="vsphere-icon-"]');
                    const c = ic ? ic.className : '';
                    if (/vsphere-icon-host|vsphere-icon-vm|vsphere-icon-vapp/.test(c)) return false;
                    return true;
                });
                if (!target) return {clicked: false, count: cdkNodes.length};
                target.dataset.agyExpanded = '1';
                const caret = target.querySelector('button.clr-treenode-caret');
                caret.scrollIntoView({block: 'nearest'});
                caret.click();
                return {clicked: true, count: cdkNodes.length};
            }

            // 2) Kendo 树 (vSphere 6.5 / 6.7 / 7.0)
            const t = document.querySelector('[role=tree]');
            if (!t) return {clicked: false, count: 0};
            const plus = [...t.querySelectorAll('span.k-icon.k-plus')].filter(s => {
                const sp = s.parentElement.querySelector('.k-sprite');
                const c = sp ? sp.className : '';
                return !/vsphere-icon-host|HostSystem|vsphere-icon-vm|ClusterVm/.test(c);
            });
            const total = t.querySelectorAll('.k-in').length;
            if (!plus.length) return {clicked: false, count: total};
            plus[0].click();
            return {clicked: true, count: total};
        }"""

        js_state = """() => {
            const cdkNodes = document.querySelectorAll('cdk-tree-node[role="treeitem"]');
            const scope = document.querySelector('.inventory-tree, [role=tree]') || document;
            const busy = [...scope.querySelectorAll('.spinner, clr-spinner, .k-loading-image')].some(s => s.offsetParent);
            const count = cdkNodes.length || document.querySelectorAll('[role=tree] .k-in').length;
            return {count, busy};
        }"""

        idle_retries = 0
        for _ in range(200):
            res = self.page.evaluate(js_click_next)
            if not res.get("clicked"):
                st = self.page.evaluate(js_state)
                if st.get("busy") or (idle_retries < 4 and st.get("count", 0) <= 2):
                    idle_retries += 1
                    time.sleep(1.2)
                    continue
                break

            idle_retries = 0
            prev_count = res.get("count", 0)
            deadline = time.time() + 5.5
            time.sleep(0.5)
            while time.time() < deadline:
                st = self.page.evaluate(js_state)
                if st.get("count", 0) > prev_count and not st.get("busy"):
                    time.sleep(0.3)
                    break
                time.sleep(0.3)

        self.detect_engine()

    def _scan_inventory(self) -> list[dict]:
        """单次 DOM 扫描，同时返回全部识别到的 cluster 与 host（消除重复 JS）。"""
        return self.page.evaluate("""() => {
            const out = [];
            // 1) Clarity CDK 扁平树 (vSphere 7.0U3 / 8.0)
            const cdkNodes = [...document.querySelectorAll('cdk-tree-node[role="treeitem"]')];
            if (cdkNodes.length) {
                let curCluster = '';
                let curClusterIndent = -1;
                cdkNodes.forEach(n => {
                    const ic = n.querySelector('span[class*="vsphere-icon-"]');
                    const c = ic ? ic.className : '';
                    const link = n.querySelector('.vsc-tree-node-text, .clr-treenode-link') || n;
                    const name = (link.textContent || '').trim();
                    if (!name) return;
                    const pad = parseFloat(getComputedStyle(n).paddingLeft) || 0;
                    const indent = pad > 0 ? pad : (ic ? Math.round(ic.getBoundingClientRect().left) : 0);

                    if (/vsphere-icon-cluster(?![\\w-]*24x)/.test(c) && !/vsphere-icon-host|vsphere-icon-vm/.test(c)) {
                        curCluster = name;
                        curClusterIndent = indent;
                        out.push({kind: 'cluster', name, cluster: ''});
                        return;
                    }
                    if (/vsphere-icon-datacenter|vsphere-icon-vcenter|vsphere-icon-folder/.test(c)) {
                        if (indent <= curClusterIndent) {
                            curCluster = '';
                            curClusterIndent = -1;
                        }
                        return;
                    }
                    if (/vsphere-icon-host/.test(c)) {
                        const cluster = (curCluster && indent > curClusterIndent) ? curCluster : '';
                        out.push({kind: 'host', name, cluster});
                    }
                });
                return out;
            }

            // 2) Kendo 嵌套树 (vSphere 6.5 / 6.7 / 7.0)
            const t = document.querySelector('[role=tree]');
            if (!t) return out;
            t.querySelectorAll('.k-in').forEach(inn => {
                const sp = inn.querySelector('.k-sprite');
                const c = sp ? sp.className : '';
                const name = inn.textContent.trim();
                if (!name) return;

                if (/vsphere-icon-cluster|DcCluster|ClusterComputeResource/.test(c)
                    && !/HostSystem|vsphere-icon-host|ClusterVm|vsphere-icon-vm/.test(c)) {
                    out.push({kind: 'cluster', name, cluster: ''});
                    return;
                }
                if (/vsphere-icon-host|HostSystem/.test(c)) {
                    let cluster = '';
                    let li = inn.closest('li');
                    li = li && li.parentElement ? li.parentElement.closest('li') : null;
                    while (li) {
                        const p = li.querySelector(':scope > div .k-sprite');
                        if (p && /cluster|Cluster/.test(p.className) && !/HostSystem|vm/i.test(p.className)) {
                            cluster = li.querySelector(':scope > div .k-in').textContent.trim();
                            break;
                        }
                        li = li.parentElement ? li.parentElement.closest('li') : null;
                    }
                    out.push({kind: 'host', name, cluster});
                }
            });
            return out;
        }""") or []

    def list_hosts(self, pattern: str = "") -> list[dict]:
        hosts, seen = [], set()
        for item in self._scan_inventory():
            if item["kind"] != "host":
                continue
            if pattern and not re.search(pattern, item["name"]):
                continue
            if item["name"] not in seen:
                seen.add(item["name"])
                hosts.append({"name": item["name"], "cluster": item["cluster"]})
        return hosts

    def list_clusters(self, pattern: str = "") -> list[dict]:
        clusters, seen = [], set()
        for item in self._scan_inventory():
            if item["kind"] != "cluster":
                continue
            if pattern and not re.search(pattern, item["name"]):
                continue
            if item["name"] not in seen:
                seen.add(item["name"])
                clusters.append({"name": item["name"]})
        return clusters

    def _select_node(self, kind: str, target_name: str):
        """在左侧清单树中按类型 + 精确名称定位并用真实鼠标点击选中。"""
        box = self.page.evaluate("""([kind, targetName]) => {
            const isMatchIcon = (c) => {
                if (kind === 'host') return /vsphere-icon-host|HostSystem/.test(c);
                return /vsphere-icon-cluster(?![\\w-]*24x)|DcCluster|ClusterComputeResource/.test(c)
                    && !/HostSystem|vsphere-icon-host|ClusterVm|vsphere-icon-vm/.test(c);
            };

            // 1) Clarity CDK 树
            const cdkNodes = [...document.querySelectorAll('cdk-tree-node[role="treeitem"]')];
            if (cdkNodes.length) {
                for (const n of cdkNodes) {
                    const ic = n.querySelector('span[class*="vsphere-icon-"]');
                    if (!ic || !isMatchIcon(ic.className)) continue;
                    const link = n.querySelector('.vsc-tree-node-text, .clr-treenode-link') || n;
                    if ((link.textContent || '').trim() === targetName) {
                        link.scrollIntoView({block: 'nearest'});
                        const r = link.getBoundingClientRect();
                        return {x: r.left + Math.min(30, r.width / 2), y: r.top + r.height / 2};
                    }
                }
            }

            // 2) Kendo 树
            const t = document.querySelector('[role=tree]');
            if (t) {
                for (const inn of t.querySelectorAll('.k-in')) {
                    const sp = inn.querySelector('.k-sprite');
                    if (!sp || !isMatchIcon(sp.className)) continue;
                    if (inn.textContent.trim() === targetName) {
                        inn.scrollIntoView({block: 'nearest'});
                        const r = inn.getBoundingClientRect();
                        return {x: r.left + Math.min(30, r.width / 2), y: r.top + r.height / 2};
                    }
                }
            }
            return null;
        }""", [kind, target_name])
        if not box:
            raise RuntimeError(f"在清单树中找不到{('主机' if kind == 'host' else '群集')}：{target_name}")
        self.page.mouse.click(box["x"], box["y"])
        self._settle()

    def select_host(self, host_name: str):
        self._select_node("host", host_name)

    def select_cluster(self, cluster_name: str):
        self._select_node("cluster", cluster_name)
