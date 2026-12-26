# -*- coding: utf-8 -*-
"""excel_config.py 单元测试（覆盖全部 Review Focus 边界条件）。"""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from collectors.vsphere_ui.config import ROUTINE_CONFIG  # noqa: E402
from excel_config import (  # noqa: E402
    create_template,
    load_excel_config,
    merge_inventory_rows,
    sync_inventory_to_excel,
)


class TestExcelConfig(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_create_and_load_template_defaults(self):
        xlsx = self.tmp_dir / "DemoCorp.xlsx"
        out = create_template(xlsx, customer_name="DemoCorp", vc_url="https://192.168.10.10")
        self.assertEqual(out, xlsx)
        self.assertTrue(xlsx.exists())

        wb = openpyxl.load_workbook(xlsx)
        self.assertEqual(wb.sheetnames, ["01_基本信息", "02_目标清单", "03_截图选项", "04_告警阈值"])

        cfg = load_excel_config(xlsx)
        self.assertEqual(cfg["basic"]["customer_name"], "DemoCorp")
        self.assertEqual(cfg["basic"]["vc_url"], "https://192.168.10.10")
        self.assertEqual(cfg["basic"]["shot_mode"], "日常8图")
        self.assertEqual(cfg["basic"]["browser_mode"], "显示窗口")
        self.assertTrue(cfg["basic"]["use_llm"])
        self.assertFalse(cfg["targets"]["has_rows"])
        self.assertEqual(cfg["thresholds"]["host"]["cpu_avg_warn_pct"], 70)
        self.assertEqual(cfg["thresholds"]["host"]["uptime_warn_days"], 0)
        self.assertFalse(cfg["thresholds"]["host"]["require_dual_uplink"])

    def test_parse_dirty_inputs_and_custom_shot_config(self):
        xlsx = self.tmp_dir / "dirty.xlsx"
        create_template(xlsx, customer_name=" 客户A ", vc_url=" 192.168.10.20 ")
        wb = openpyxl.load_workbook(xlsx)

        # 改截图模式为 自定义，启用大模型=N
        ws1 = wb["01_基本信息"]
        for row in ws1.iter_rows(min_row=2):
            k = str(row[0].value or "").strip()
            if k == "截图模式":
                row[1].value = " 自定义 "
            elif k == "启用大模型":
                row[1].value = " N "
            elif k == "浏览器模式":
                row[1].value = "无头后台"

        # 目标清单：插入空行、前后空格、多种布尔写法
        ws2 = wb["02_目标清单"]
        ws2.append([None, None, None, None, None])
        ws2.append([" 主机 ", " Cluster-Prod ", " 192.168.10.11 ", " Yes ", "我方管理"])
        ws2.append(["主机", "Cluster-Prod", "192.168.10.12", "否", "第三方"])
        ws2.append(["群集", "Cluster-Prod", " Cluster-Prod ", "1", ""])

        # 自定义截图选项：只留 摘要 + 配置/网络/VMkernel 适配器(钻取=是)
        ws3 = wb["03_截图选项"]
        for row in ws3.iter_rows(min_row=2):
            scope = str(row[0].value or "").strip()
            top = str(row[1].value or "").strip()
            item = str(row[3].value or "").strip()
            if scope == "主机" and top == "摘要":
                row[4].value = "true"
            elif scope == "主机" and item == "VMkernel 适配器":
                row[4].value = " Y "
                row[5].value = "是"
            else:
                row[4].value = "否"
        wb.save(xlsx)

        cfg = load_excel_config(xlsx)
        self.assertEqual(cfg["basic"]["customer_name"], "客户A")
        self.assertEqual(cfg["basic"]["vc_url"], "192.168.10.20")
        self.assertEqual(cfg["basic"]["shot_mode"], "自定义")
        self.assertEqual(cfg["basic"]["browser_mode"], "无头后台")
        self.assertFalse(cfg["basic"]["use_llm"])
        self.assertTrue(cfg["targets"]["has_rows"])
        self.assertEqual(cfg["targets"]["hosts"], ["192.168.10.11"])
        self.assertEqual(cfg["targets"]["clusters"], ["Cluster-Prod"])
        self.assertTrue(cfg["shot_config"]["摘要"]["enabled"])
        self.assertFalse(cfg["shot_config"]["虚拟机"]["enabled"])
        vmk = cfg["shot_config"]["配置"]["网络"]["VMkernel 适配器"]
        self.assertTrue(vmk["enabled"])
        self.assertTrue(vmk["drill_down"])

    def test_all_no_vs_empty_targets(self):
        xlsx = self.tmp_dir / "all_no.xlsx"
        create_template(xlsx)
        wb = openpyxl.load_workbook(xlsx)
        ws2 = wb["02_目标清单"]
        ws2.append(["主机", "Cluster-Prod", "h1", "否", ""])
        ws2.append(["群集", "Cluster-Prod", "Cluster-Prod", "false", ""])
        wb.save(xlsx)

        cfg = load_excel_config(xlsx)
        self.assertTrue(cfg["targets"]["has_rows"])
        self.assertEqual(cfg["targets"]["hosts"], [])
        self.assertEqual(cfg["targets"]["clusters"], [])

    def test_invalid_threshold_fallback(self):
        xlsx = self.tmp_dir / "bad_th.xlsx"
        create_template(xlsx)
        wb = openpyxl.load_workbook(xlsx)
        ws4 = wb["04_告警阈值"]
        for row in ws4.iter_rows(min_row=2):
            key = str(row[4].value or "").strip()
            if key == "host.cpu_avg_warn_pct":
                row[2].value = "abc"
            elif key == "datastore.used_fail_pct":
                row[2].value = 95
            elif key == "vm.check_vmtools":
                row[2].value = "否"
        wb.save(xlsx)

        cfg = load_excel_config(xlsx)
        self.assertEqual(cfg["thresholds"]["host"]["cpu_avg_warn_pct"], 70)
        self.assertEqual(cfg["thresholds"]["datastore"]["used_fail_pct"], 95)
        self.assertFalse(cfg["thresholds"]["vm"]["check_vmtools"])

    def test_merge_inventory_preserves_manual_choices(self):
        existing = [
            {"kind": "群集", "cluster": "Cluster-Prod", "name": "Cluster-Prod", "enabled": "否", "note": "不截群集"},
            {"kind": "主机", "cluster": "Cluster-Prod", "name": "host-a", "enabled": "否", "note": "第三方维护"},
            {"kind": "主机", "cluster": "Cluster-Prod", "name": "host-old", "enabled": "是", "note": "老机器"},
        ]
        merged = merge_inventory_rows(
            existing,
            live_clusters=["Cluster-Prod"],
            live_hosts=[("Cluster-Prod", "host-a"), ("Cluster-Prod", "host-b")],
        )
        by_key = {(r["kind"], r["name"]): r for r in merged}
        self.assertEqual(by_key[("群集", "Cluster-Prod")]["enabled"], "否")
        self.assertEqual(by_key[("群集", "Cluster-Prod")]["note"], "不截群集")
        self.assertEqual(by_key[("主机", "host-a")]["enabled"], "否")
        self.assertEqual(by_key[("主机", "host-a")]["note"], "第三方维护")
        self.assertEqual(by_key[("主机", "host-b")]["enabled"], "是")
        self.assertIn("vCenter中已不存在", by_key[("主机", "host-old")]["note"])
        self.assertEqual(by_key[("主机", "host-old")]["enabled"], "否")

    def test_sync_permission_error_saves_copy(self):
        xlsx = self.tmp_dir / "locked.xlsx"
        create_template(xlsx, customer_name="锁定测试", vc_url="192.168.10.20")

        orig_save = openpyxl.Workbook.save
        calls = {"n": 0}

        def flaky_save(self_wb, filename):
            calls["n"] += 1
            if calls["n"] == 1:
                raise PermissionError("file locked by spreadsheet app")
            return orig_save(self_wb, filename)

        with mock.patch.object(openpyxl.Workbook, "save", flaky_save):
            saved_path = sync_inventory_to_excel(
                xlsx,
                live_clusters=["Cluster-SiteA"],
                live_hosts=[("Cluster-SiteA", "192.168.10.11")],
            )
        self.assertNotEqual(saved_path, xlsx)
        self.assertTrue(saved_path.exists())
        cfg = load_excel_config(saved_path)
        self.assertEqual(cfg["targets"]["hosts"], ["192.168.10.11"])

    def test_routine_config_enables_three_core_cluster_shots(self):
        cl = ROUTINE_CONFIG["群集"]
        self.assertTrue(cl["摘要"]["enabled"])
        self.assertTrue(cl["数据存储"]["enabled"])
        self.assertTrue(cl["主机"]["enabled"])
        self.assertFalse(cl["虚拟机"]["enabled"])
        self.assertFalse(cl["网络"]["enabled"])
        self.assertFalse(cl["权限"]["enabled"])
        self.assertFalse(cl["监控"]["性能"]["高级_CPU_最近一个月"])

    def test_word_template_report_mode_and_alias_roundtrip_plus_legacy_compat(self):
        # 1) 新模板含 Word报告模板、报告输出方式、Word标题别名，且 --sync 保留别名
        xlsx = self.tmp_dir / "demo_site.xlsx"
        create_template(xlsx, customer_name="DemoCorp", vc_url="192.168.10.10")
        wb = openpyxl.load_workbook(xlsx)
        ws1 = wb["01_基本信息"]
        keys = [str(r[0].value or "").strip() for r in ws1.iter_rows(min_row=2)]
        self.assertIn("Word报告模板", keys)
        self.assertIn("报告输出方式", keys)
        for row in ws1.iter_rows(min_row=2):
            if str(row[0].value or "").strip() == "Word报告模板":
                row[1].value = "examples/demo_report_template.docx"
            elif str(row[0].value or "").strip() == "报告输出方式":
                row[1].value = "仅填充Word模板"
        ws2 = wb["02_目标清单"]
        ws2.append(["群集", "Cluster", "Cluster", "是", "", "分部群集检查"])
        ws2.append(["主机", "Cluster", "192.168.10.21", "是", "", ""])
        wb.save(xlsx)

        cfg = load_excel_config(xlsx)
        self.assertEqual(cfg["basic"]["word_template"], "examples/demo_report_template.docx")
        self.assertEqual(cfg["basic"]["report_mode"], "仅填充Word模板")
        self.assertEqual(cfg["targets"]["aliases"]["clusters"].get("Cluster"), "分部群集检查")

        # 同步后别名必须保留，新群集默认启用“是”
        sync_inventory_to_excel(
            xlsx,
            live_clusters=["Cluster", "ClusterNew"],
            live_hosts=[("Cluster", "192.168.10.21")],
        )
        cfg2 = load_excel_config(xlsx)
        self.assertEqual(cfg2["targets"]["aliases"]["clusters"].get("Cluster"), "分部群集检查")
        self.assertIn("ClusterNew", cfg2["targets"]["clusters"])

        # 2) 旧版 4-Sheet Excel（删除新增 2 行和第 6 列）必须向后兼容
        old_xlsx = self.tmp_dir / "legacy_client.xlsx"
        create_template(old_xlsx, customer_name="旧版客户", vc_url="192.168.10.20")
        wb_old = openpyxl.load_workbook(old_xlsx)
        ws1_old = wb_old["01_基本信息"]
        for r_idx in range(ws1_old.max_row, 1, -1):
            if str(ws1_old.cell(r_idx, 1).value or "").strip() in ("Word报告模板", "报告输出方式"):
                ws1_old.delete_rows(r_idx, 1)
        ws2_old = wb_old["02_目标清单"]
        ws2_old.delete_cols(6, 1)
        ws2_old.append(["主机", "Cluster-SiteA", "192.168.10.11", "是", ""])
        wb_old.save(old_xlsx)

        cfg_old = load_excel_config(old_xlsx)
        self.assertEqual(cfg_old["basic"]["word_template"], "")
        self.assertIn("自动", cfg_old["basic"]["report_mode"])
        self.assertEqual(cfg_old["targets"]["aliases"], {"hosts": {}, "clusters": {}})
        self.assertEqual(cfg_old["targets"]["hosts"], ["192.168.10.11"])


if __name__ == "__main__":
    unittest.main()
