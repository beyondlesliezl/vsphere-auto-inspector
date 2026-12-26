# -*- coding: utf-8 -*-
"""run_excel.py 单元测试（参数拼装、离线端到端 PDF 生成与多 vCenter 增量 Word 填图）。"""
import json
import sys
import tempfile
import unittest
from pathlib import Path

import docx
import openpyxl
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import word_report_filler as wrf  # noqa: E402
from excel_config import create_template  # noqa: E402
from run_excel import build_screenshot_argv, main as run_excel_main, resolve_vc_shots_root  # noqa: E402


class TestRunExcel(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _base_cfg(self, mode="日常8图", browser="显示窗口", has_rows=True, hosts=None, clusters=None):
        return {
            "basic": {
                "customer_name": "测试客户",
                "vc_url": "192.168.10.10",
                "vc_user": "ro",
                "vc_pass": "pw",
                "shot_mode": mode,
                "browser_mode": browser,
                "use_llm": False,
                "switch_logs": "",
                "out_dir": "",
            },
            "targets": {
                "has_rows": has_rows,
                "hosts": hosts if hosts is not None else ["host-a.example.local"],
                "clusters": clusters if clusters is not None else [],
            },
            "shot_config": {},
            "thresholds": {},
        }

    def test_skip_screenshot_when_disabled_or_all_no(self):
        shots = self.tmp_dir / "shots"
        self.assertIsNone(build_screenshot_argv(self._base_cfg(mode="不截图"), shots, None))
        self.assertIsNone(build_screenshot_argv(self._base_cfg(has_rows=True, hosts=[], clusters=[]), shots, None))

    def test_argv_modes_and_browser_flags(self):
        shots = self.tmp_dir / "shots"
        # 1) 仅主机 + 无头后台 + 日常8图
        argv = build_screenshot_argv(
            self._base_cfg(mode="日常8图", browser="无头后台", hosts=["h1", "h2"], clusters=[]),
            shots, None, force=True,
        )
        self.assertIn("--vc", argv)
        self.assertIn("https://192.168.10.10", argv)
        self.assertIn("--only", argv)
        self.assertIn("h1,h2", argv)
        self.assertIn("--headless", argv)
        self.assertIn("--force", argv)
        self.assertNotIn("--all", argv)

        # 2) 仅群集 + CDP + 全量
        argv2 = build_screenshot_argv(
            self._base_cfg(mode="全量", browser="复用本地Chrome(CDP)", hosts=[], clusters=["Cluster-A", "Cluster-B"]),
            shots, None,
        )
        self.assertIn("--all", argv2)
        self.assertIn("--cdp", argv2)
        self.assertIn("auto", argv2)
        self.assertIn("--clusters-only", argv2)
        self.assertIn("--only-clusters", argv2)
        self.assertIn("Cluster-A,Cluster-B", argv2)

        # 3) 主机 + 群集 + 自定义
        cfg_file = self.tmp_dir / "custom.json"
        argv3 = build_screenshot_argv(
            self._base_cfg(mode="自定义", hosts=["h1"], clusters=["Cluster-A"]),
            shots, cfg_file,
        )
        self.assertIn("--config", argv3)
        self.assertIn(str(cfg_file), argv3)
        self.assertIn("--only", argv3)
        self.assertIn("--only-clusters", argv3)
        self.assertIn("--clusters", argv3)

        # 4) 全量模式但群集全为否 -> 必须传 --no-clusters 防止误截群集
        argv4 = build_screenshot_argv(
            self._base_cfg(mode="全量", hosts=["h1"], clusters=[]),
            shots, None,
        )
        self.assertIn("--all", argv4)
        self.assertIn("--only", argv4)
        self.assertIn("--no-clusters", argv4)

    def test_e2e_report_only_uses_excel_thresholds(self):
        xlsx = self.tmp_dir / "客户测试.xlsx"
        create_template(xlsx, customer_name="Excel端到端测试", vc_url="192.168.10.10")
        out_dir = self.tmp_dir / "out"

        # 在 Excel 中把启用大模型改为 否，并把存储关注阈值改成 50%，填写输出目录
        wb = openpyxl.load_workbook(xlsx)
        ws1 = wb["01_基本信息"]
        for row in ws1.iter_rows(min_row=2):
            k = str(row[0].value or "").strip()
            if k == "启用大模型":
                row[1].value = "否"
            elif k == "输出目录":
                row[1].value = str(out_dir)
        ws4 = wb["04_告警阈值"]
        for row in ws4.iter_rows(min_row=2):
            if str(row[4].value or "").strip() == "datastore.used_warn_pct":
                row[2].value = 50
        wb.save(xlsx)

        # 构造最小样本数据（存储使用率 60%，按默认 80% 正常，按 Excel 修改的 50% 必须标 WARN）
        sample_data = {
            "vcenter": {"address": "192.168.10.10", "version": "8.0.0", "full_name": "VMware vCenter 8.0"},
            "collected_at": "2026-01-01T10:00:00",
            "perf_window_days": 30,
            "clusters": [],
            "hosts": [{
                "name": "h1", "cluster": "C1", "connection_state": "connected",
                "ntp": {"protocol": "ntp", "running": True, "servers": ["192.168.10.1"]},
                "alarms": [], "hardware_alerts": [], "network": {}, "storage_paths": {}, "perf_period": {},
                "cpu_current_pct": 10.0, "mem_current_pct": 20.0, "mem_total_gb": 128.0, "vm_count": 0,
            }],
            "datastores": [{
                "name": "ds_test", "type": "VMFS", "accessible": True,
                "capacity_gb": 1000.0, "used_gb": 600.0, "free_gb": 400.0, "used_pct": 60.0, "vm_count": 1,
            }],
            "vms": [],
        }
        data_json = self.tmp_dir / "inspect_data.json"
        data_json.write_text(json.dumps(sample_data, ensure_ascii=False), encoding="utf-8")

        rc = run_excel_main([str(xlsx), "--report-only", "--data", str(data_json)])
        self.assertEqual(rc, 0)

        findings = json.loads((out_dir / "findings.json").read_text(encoding="utf-8"))
        self.assertEqual(findings["datastores"][0]["status"], "WARN")
        pdfs = list(out_dir.glob("*.pdf"))
        self.assertEqual(len(pdfs), 1)
        self.assertGreater(pdfs[0].stat().st_size, 5000)

    def test_word_only_and_same_day_dual_vcenter_incremental_chaining(self):
        # 1) 构造双站点共享同一份 Word 报告的干净模板
        tpl = self.tmp_dir / "模板_DemoCorp.docx"
        doc = docx.Document()
        doc.add_heading("cluster检查", level=1)
        doc.add_heading("分部群集检查", level=2)
        for h3 in ("Cluster摘要", "Cluster存储容量", "Cluster上的主机"):
            doc.add_heading(h3, level=3)
            doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        doc.add_heading("主机192.168.10.21（分部机房）", level=2)
        doc.add_heading("主机192.168.10.21摘要信息", level=3)
        doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)

        doc.add_heading("总部群集检查", level=2)
        for h3 in ("Cluster摘要", "Cluster存储容量", "Cluster上的主机"):
            doc.add_heading(h3, level=3)
            doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        doc.add_heading("主机192.168.20.21（总部机房）", level=2)
        doc.add_heading("主机192.168.20.21摘要信息", level=3)
        doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        doc.save(tpl)

        def _png(p: Path, w: int):
            p.parent.mkdir(parents=True, exist_ok=True)
            Image.new("RGB", (w, 200), (40, 120, 200)).save(p, format="PNG")

        out_dir = self.tmp_dir / "demo_out"

        # 2) 验证多 vCenter 截图目录隔离（192.168.10.10 -> shots, 192.168.20.10 -> shots_192.168.20.10）
        s1 = resolve_vc_shots_root(out_dir, "https://192.168.10.10")
        s2 = resolve_vc_shots_root(out_dir, "https://192.168.20.10")
        self.assertNotEqual(s1, s2)
        self.assertEqual(resolve_vc_shots_root(out_dir, "192.168.10.10"), s1)

        # 写入两个独立 vCenter 截图（故意都用名为 Cluster 的群集！）
        _png(s1 / "2026-01-01" / "Cluster" / "_群集" / "摘要" / "摘要.png", 601)
        _png(s1 / "2026-01-01" / "Cluster" / "_群集" / "数据存储" / "数据存储.png", 602)
        _png(s1 / "2026-01-01" / "Cluster" / "_群集" / "主机" / "主机.png", 603)
        _png(s1 / "2026-01-01" / "Cluster" / "192.168.10.21" / "01_摘要.png", 609)

        _png(s2 / "2026-01-01" / "Cluster" / "_群集" / "摘要" / "摘要.png", 701)
        _png(s2 / "2026-01-01" / "Cluster" / "_群集" / "数据存储" / "数据存储.png", 702)
        _png(s2 / "2026-01-01" / "Cluster" / "_群集" / "主机" / "主机.png", 703)
        _png(s2 / "2026-01-01" / "Cluster" / "192.168.20.21" / "01_摘要.png", 715)

        def _make_demo_excel(name: str, vc: str) -> Path:
            xp = self.tmp_dir / name
            create_template(xp, customer_name="DemoCorp", vc_url=vc)
            wb = openpyxl.load_workbook(xp)
            ws1 = wb["01_基本信息"]
            for row in ws1.iter_rows(min_row=2):
                k = str(row[0].value or "").strip()
                if k == "Word报告模板":
                    row[1].value = str(tpl)
                elif k == "输出目录":
                    row[1].value = str(out_dir)
            wb.save(xp)
            return xp

        xl_site_a = _make_demo_excel("DemoCorp_SiteA.xlsx", "192.168.10.10")
        xl_site_b = _make_demo_excel("DemoCorp_SiteB.xlsx", "192.168.20.10")

        # 3) 第 1 批：跑分部 --word-only --shots s1 -> 填 4 处，剩余 4 处占位符
        rc1 = run_excel_main([str(xl_site_a), "--word-only", "--shots", str(s1)])
        self.assertEqual(rc1, 0)
        word_files = list(out_dir.glob("DemoCorp_巡检报告_*.docx"))
        self.assertEqual(len(word_files), 1)
        self.assertEqual(wrf.document_has_vmware_placeholders(word_files[0]), 4)

        # 4) 第 2 批：同日跑总部 --word-only --shots s2 -> 自动增量续填同一份半成品，占位符归零！
        rc2 = run_excel_main([str(xl_site_b), "--word-only", "--shots", str(s2)])
        self.assertEqual(rc2, 0)
        self.assertEqual(wrf.document_has_vmware_placeholders(word_files[0]), 0)
        self.assertEqual(list(out_dir.glob("*.pdf")), [])
        self.assertTrue(word_files[0].with_name(f"{word_files[0].stem}_填图核对清单.txt").exists())


if __name__ == "__main__":
    unittest.main()
