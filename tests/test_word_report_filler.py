# -*- coding: utf-8 -*-
"""word_report_filler.py 单元测试（覆盖全部核心场景与 Review Focus 防护点）。"""
import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest import mock

import docx
from docx.oxml import parse_xml
from docx.shared import Inches
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import word_report_filler as wrf  # noqa: E402

NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
NS_V = "{urn:schemas-microsoft-com:vml}"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _make_png(path: Path, width: int = 400, height: int = 200, color=(30, 100, 200)) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (width, height), color)
    img.save(path, format="PNG")
    return path


def _add_vml_picture(doc: docx.Document, paragraph, img_path: Path):
    """向段落注入老版 Word VML <w:pict><v:shape><v:imagedata> 图片，模拟 .doc 转换产物。"""
    rid, _ = doc.part.get_or_add_image(str(img_path))
    xml = (
        '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:v="urn:schemas-microsoft-com:vml" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<w:pict>'
        '<v:shape style="width:400pt;height:200pt">'
        f'<v:imagedata r:id="{rid}"/>'
        '</v:shape>'
        '</w:pict>'
        '</w:r>'
    )
    paragraph._p.append(parse_xml(xml))
    return rid


def _count_images_in_doc(doc: docx.Document) -> tuple[int, int]:
    a_cnt = sum(len(p._element.findall(f".//{NS_A}blip")) for p in doc.paragraphs)
    v_cnt = sum(len(p._element.findall(f".//{NS_V}imagedata")) for p in doc.paragraphs)
    return a_cnt, v_cnt


def _section_image_sizes(doc: docx.Document, h2_contains: str, h3_contains: str) -> list[tuple[int, int]]:
    """提取指定 H2 -> H3 小节下全部内嵌图片的像素尺寸列表，用于验证插入图片内容与顺序。"""
    in_h2 = False
    in_h3 = False
    sizes: list[tuple[int, int]] = []
    for p in doc.paragraphs:
        st = (p.style.name if p.style else "") or ""
        txt = p.text.strip()
        if "Heading 1" in st or "标题 1" in st:
            in_h2 = False
            in_h3 = False
        elif "Heading 2" in st or "标题 2" in st:
            in_h2 = h2_contains in txt
            in_h3 = False
        elif "Heading 3" in st or "标题 3" in st:
            in_h3 = in_h2 and (h3_contains in txt)
        elif in_h3:
            for blip in p._element.findall(f".//{NS_A}blip"):
                rid = blip.get(f"{NS_R}embed")
                part = doc.part.related_parts[rid]
                with Image.open(BytesIO(part.blob)) as im:
                    sizes.append(im.size)
            for imdata in p._element.findall(f".//{NS_V}imagedata"):
                rid = imdata.get(f"{NS_R}id")
                part = doc.part.related_parts[rid]
                with Image.open(BytesIO(part.blob)) as im:
                    sizes.append(im.size)
    return sizes


class TestWordReportFiller(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self.tmp.name)
        self.dummy_old = _make_png(self.tmp_dir / "_old.png", 300, 150, (120, 120, 120))

    def tearDown(self):
        self.tmp.cleanup()

    def test_collect_paged_shots_natural_order_and_ignores_errors(self):
        d = self.tmp_dir / "host_a"
        _make_png(d / "02_虚拟机.png", 400, 200)
        _make_png(d / "02_虚拟机_p10.png", 410, 200)
        _make_png(d / "02_虚拟机_p2.png", 402, 200)
        _make_png(d / "02_虚拟机_p3.png", 403, 200)
        _make_png(d / "_错误_02_虚拟机.png", 100, 100)
        _make_png(d / "02_虚拟机_备注.png", 100, 100)

        shots = wrf.collect_paged_shots(d, "02_虚拟机")
        names = [p.name for p in shots]
        self.assertEqual(names, ["02_虚拟机.png", "02_虚拟机_p2.png", "02_虚拟机_p3.png", "02_虚拟机_p10.png"])

    def test_ip_boundary_matching_no_prefix_collision(self):
        shots = self.tmp_dir / "shots"
        for host, w in [("192.168.10.1", 501), ("192.168.10.11", 511), ("192.168.10.9", 509)]:
            _make_png(shots / "C1" / host / "01_摘要.png", w, 200)

        doc = docx.Document()
        doc.add_heading("cluster检查", level=1)
        for h2, h3 in [
            ("主机192.168.10.11（分部机房）", "主机192.168.10.11摘要信息"),
            ("主机192.168.10.9（分部机房）", "主机192.168.10.9摘要信息"),
        ]:
            doc.add_heading(h2, level=2)
            doc.add_heading(h3, level=3)
            doc.add_paragraph("检查结果：正常")
            doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        src = self.tmp_dir / "tpl_ip.docx"
        out = self.tmp_dir / "out_ip.docx"
        doc.save(src)

        rep = wrf.fill_word_report(src, [shots], out)
        res = docx.Document(out)
        self.assertEqual(_section_image_sizes(res, "192.168.10.11", "摘要信息"), [(511, 200)])
        self.assertEqual(_section_image_sizes(res, "192.168.10.9", "摘要信息"), [(509, 200)])
        # 192.168.10.1 未出现在 Word 中，必须出现在 extra_hosts
        self.assertIn("192.168.10.1", rep.extra_hosts)

    def test_dual_vcenter_same_cluster_name_disambiguated_by_hosts_and_ignores_netapp(self):
        # 两套独立 vCenter 群集名都叫 "Cluster"，靠下挂主机区分
        s1 = self.tmp_dir / "vc_site_a"
        _make_png(s1 / "Cluster" / "_群集" / "摘要" / "摘要.png", 601, 200)
        _make_png(s1 / "Cluster" / "_群集" / "数据存储" / "数据存储.png", 602, 200)
        _make_png(s1 / "Cluster" / "_群集" / "主机" / "主机.png", 603, 200)
        _make_png(s1 / "Cluster" / "192.168.10.21" / "01_摘要.png", 609, 200)

        s2 = self.tmp_dir / "vc_site_b"
        _make_png(s2 / "Cluster" / "_群集" / "摘要" / "摘要.png", 701, 200)
        _make_png(s2 / "Cluster" / "_群集" / "数据存储" / "数据存储.png", 702, 200)
        _make_png(s2 / "Cluster" / "_群集" / "主机" / "主机.png", 703, 200)
        _make_png(s2 / "Cluster" / "192.168.20.21" / "01_摘要.png", 715, 200)

        doc = docx.Document()
        doc.add_heading("cluster检查", level=1)
        doc.add_heading("主机资源使用情况", level=2)
        doc.add_paragraph("汇总表格说明")

        doc.add_heading("分部群集检查", level=2)
        doc.add_heading("主机资源使用情况", level=3)  # 干扰 H3，绝不能插入图
        doc.add_paragraph("资源汇总表")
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

        # NetApp 含“存储群集”字样干扰 H2
        doc.add_heading("Netapp存储检查", level=1)
        doc.add_heading("总部机房新存储群集NAS-Cluster-01", level=2)
        doc.add_heading("Netapp存储空间状态", level=3)
        p_netapp = doc.add_paragraph()
        p_netapp.add_run().add_picture(str(self.dummy_old), width=Inches(4))

        src = self.tmp_dir / "dual_tpl.docx"
        out = self.tmp_dir / "dual_out.docx"
        doc.save(src)

        rep = wrf.fill_word_report(src, [s1, s2], out)
        res = docx.Document(out)
        self.assertEqual(_section_image_sizes(res, "分部群集检查", "Cluster摘要"), [(601, 200)])
        self.assertEqual(_section_image_sizes(res, "分部群集检查", "Cluster存储容量"), [(602, 200)])
        self.assertEqual(_section_image_sizes(res, "分部群集检查", "Cluster上的主机"), [(603, 200)])
        self.assertEqual(_section_image_sizes(res, "分部群集检查", "主机资源使用情况"), [])
        self.assertEqual(_section_image_sizes(res, "总部群集检查", "Cluster摘要"), [(701, 200)])
        self.assertEqual(_section_image_sizes(res, "总部群集检查", "Cluster存储容量"), [(702, 200)])
        self.assertEqual(_section_image_sizes(res, "总部群集检查", "Cluster上的主机"), [(703, 200)])
        self.assertEqual(_section_image_sizes(res, "192.168.10.21", "摘要信息"), [(609, 200)])
        self.assertEqual(_section_image_sizes(res, "192.168.20.21", "摘要信息"), [(715, 200)])
        # NetApp 保持原图未动
        self.assertEqual(_section_image_sizes(res, "NAS-Cluster-01", "Netapp存储空间状态"), [(300, 150)])
        self.assertEqual(rep.filled_slots, 8)
        self.assertEqual(rep.missing_placeholder_slots, [])

    def test_init_template_cleans_drawingml_and_vml_separates_vmware_vs_manual(self):
        doc = docx.Document()
        doc.add_heading("Arista交换机检查", level=1)
        doc.add_heading("Arista01（192.168.10.2）", level=2)
        doc.add_heading("查看Arista01交换机的uptime", level=3)
        doc.add_paragraph("操作目的：检查运行时间")
        doc.add_paragraph("检查结果：uptime 200天")
        p_sw1 = doc.add_paragraph()
        p_sw1.add_run().add_picture(str(self.dummy_old), width=Inches(4))
        p_sw2 = doc.add_paragraph()
        _add_vml_picture(doc, p_sw2, self.dummy_old)

        doc.add_heading("cluster检查", level=1)
        doc.add_heading("生产群集检查", level=2)
        for h3 in ("Cluster摘要", "Cluster存储容量", "Cluster上的主机"):
            doc.add_heading(h3, level=3)
            doc.add_paragraph("操作目的：检查群集")
            doc.add_paragraph("检查结果：正常")
            p_cl = doc.add_paragraph()
            _add_vml_picture(doc, p_cl, self.dummy_old)

        doc.add_heading("主机192.168.10.11", level=2)
        for h3 in (
            "主机192.168.10.11摘要信息", "主机时间状态", "虚拟机情况",
            "CPU使用情况", "内存使用情况", "网络使用情况", "数据存储情况", "硬件状态检查",
        ):
            doc.add_heading(h3, level=3)
            doc.add_paragraph("操作目的：检查项")
            doc.add_paragraph("检查结果：旧告警信息")
            p_h = doc.add_paragraph()
            p_h.add_run().add_picture(str(self.dummy_old), width=Inches(4))

        doc.add_heading("Netapp存储检查", level=1)
        doc.add_heading("总部机房新存储群集NAS-Cluster-01", level=2)
        doc.add_heading("Netapp存储空间状态", level=3)
        doc.add_paragraph("检查结果：aggr01 剩余 1.5T")
        for _ in range(3):
            p_n = doc.add_paragraph()
            p_n.add_run().add_picture(str(self.dummy_old), width=Inches(4))

        src = self.tmp_dir / "hist.docx"
        tpl = self.tmp_dir / "tpl.docx"
        tpl_clr = self.tmp_dir / "tpl_clr.docx"
        doc.save(src)

        rep = wrf.init_word_template(src, tpl, clear_results=False)
        d_tpl = docx.Document(tpl)
        self.assertEqual(_count_images_in_doc(d_tpl), (0, 0))
        texts = [p.text.strip() for p in d_tpl.paragraphs]
        self.assertEqual(texts.count(wrf.PLACEHOLDER_VMWARE), 11)  # 3 cluster + 8 host
        self.assertEqual(texts.count(wrf.PLACEHOLDER_MANUAL), 2)   # Arista(merged) + NetApp(merged)
        self.assertIn("检查结果：旧告警信息", texts)
        self.assertEqual(rep.removed_images, 16)  # 2 + 3 + 8 + 3

        wrf.init_word_template(src, tpl_clr, clear_results=True)
        d_clr = docx.Document(tpl_clr)
        texts_clr = [p.text.strip() for p in d_clr.paragraphs]
        self.assertNotIn("检查结果：旧告警信息", texts_clr)
        self.assertIn(f"检查结果：{wrf.PLACEHOLDER_RESULT}", texts_clr)

    def test_fill_three_slot_modes_multipage_and_shared_rel_safety(self):
        shots = self.tmp_dir / "shots"
        hdir = shots / "Cluster-Prod" / "host-a"
        _make_png(hdir / "01_摘要.png", 801, 200)
        _make_png(hdir / "02_虚拟机.png", 802, 200)
        _make_png(hdir / "02_虚拟机_p2.png", 822, 200)
        _make_png(hdir / "03_时间配置.png", 803, 200)
        _make_png(hdir / "04_CPU使用情况.png", 804, 200)

        doc = docx.Document()
        # 非 VMware 章节引用同一张 dummy_old（验证共享 rId 安全）
        doc.add_heading("交换机检查", level=1)
        doc.add_heading("SW1", level=2)
        doc.add_heading("交换机版本", level=3)
        doc.add_paragraph().add_run().add_picture(str(self.dummy_old), width=Inches(4))

        doc.add_heading("虚拟群集检查", level=1)
        doc.add_heading("主机host-a使用情况", level=2)
        # Mode 1: 占位符 + 单图
        doc.add_heading("主机host-a摘要信息", level=3)
        doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        # Mode 1: 占位符 + 多页滚动图 (p1 + p2)
        doc.add_heading("虚拟机情况", level=3)
        doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        # Mode 2: 历史旧图原地替换（共享同一张 dummy_old 的 rId！）
        doc.add_heading("主机时间状态", level=3)
        doc.add_paragraph().add_run().add_picture(str(self.dummy_old), width=Inches(4))
        # Mode 3: 全空小节（无占位符、无旧图，仅文字）
        doc.add_heading("CPU使用情况", level=3)
        doc.add_paragraph("检查结果：CPU正常")

        src = self.tmp_dir / "mixed.docx"
        out = self.tmp_dir / "mixed_out.docx"
        doc.save(src)

        rep = wrf.fill_word_report(src, [shots], out)
        res = docx.Document(out)
        self.assertEqual(_section_image_sizes(res, "host-a", "摘要信息"), [(801, 200)])
        self.assertEqual(_section_image_sizes(res, "host-a", "虚拟机情况"), [(802, 200), (822, 200)])
        self.assertEqual(_section_image_sizes(res, "host-a", "主机时间状态"), [(803, 200)])
        self.assertEqual(_section_image_sizes(res, "host-a", "CPU使用情况"), [(804, 200)])
        # 非 VMware 共享旧图完好无损！
        self.assertEqual(_section_image_sizes(res, "SW1", "交换机版本"), [(300, 150)])
        self.assertEqual(rep.inserted_images, 5)
        self.assertEqual(wrf.document_has_vmware_placeholders(out), 0)

    def test_three_bucket_summary_txt_checklist_and_never_overwrite_src(self):
        shots = self.tmp_dir / "shots"
        _make_png(shots / "C1" / "nodeA" / "01_摘要.png", 400, 200)
        _make_png(shots / "C1" / "nodeD" / "01_摘要.png", 400, 200)  # 文档里没有 -> 🔵

        doc = docx.Document()
        doc.add_heading("虚拟群集检查", level=1)
        # Host A: 占位符且有图 -> 成功填入
        doc.add_heading("主机nodeA使用情况", level=2)
        doc.add_heading("主机nodeA摘要信息", level=3)
        doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        # Host B: 占位符但没图 -> 🔴
        doc.add_heading("主机nodeB使用情况", level=2)
        doc.add_heading("主机nodeB摘要信息", level=3)
        doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        # Host C: 已有图片但本批没图 -> 🟡
        doc.add_heading("主机nodeC使用情况", level=2)
        doc.add_heading("主机nodeC摘要信息", level=3)
        doc.add_paragraph().add_run().add_picture(str(self.dummy_old), width=Inches(4))

        src = self.tmp_dir / "tpl_buckets.docx"
        doc.save(src)
        orig_bytes = src.read_bytes()

        # 故意传 out_path == src，验证绝不覆盖源文件
        rep = wrf.fill_word_report(src, [shots], src)
        self.assertEqual(src.read_bytes(), orig_bytes)
        self.assertNotEqual(rep.output_path, src)
        self.assertTrue(rep.output_path.exists())
        self.assertTrue(rep.checklist_path.exists())
        self.assertEqual(rep.checklist_path.parent, rep.output_path.parent)

        self.assertEqual(rep.filled_slots, 1)
        self.assertEqual(len(rep.missing_placeholder_slots), 1)
        self.assertIn("nodeB", rep.missing_placeholder_slots[0])
        self.assertEqual(len(rep.kept_existing_slots), 1)
        self.assertIn("nodeC", rep.kept_existing_slots[0])
        self.assertIn("nodeD", rep.extra_hosts)

        checklist_txt = rep.checklist_path.read_text(encoding="utf-8")
        self.assertIn("nodeB", checklist_txt)
        self.assertIn("nodeC", checklist_txt)
        self.assertIn("nodeD", checklist_txt)

    def test_explicit_cluster_aliases_resolve_clusters_before_hosts(self):
        shots = self.tmp_dir / "shots"
        _make_png(shots / "C_A" / "_群集" / "摘要" / "摘要.png", 510, 200)
        _make_png(shots / "C_B" / "_群集" / "摘要" / "摘要.png", 520, 200)

        doc = docx.Document()
        doc.add_heading("虚拟群集检查", level=1)
        for h2 in ("一区虚拟化状态", "二区虚拟化状态"):
            doc.add_heading(h2, level=2)
            for h3 in ("Cluster摘要", "Cluster存储容量", "Cluster上的主机"):
                doc.add_heading(h3, level=3)
                doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        src = self.tmp_dir / "alias_tpl.docx"
        out = self.tmp_dir / "alias_out.docx"
        doc.save(src)

        aliases = {"clusters": {"C_A": "一区虚拟化状态", "C_B": "二区虚拟化状态"}, "hosts": {}}
        wrf.fill_word_report(src, [shots], out, aliases=aliases)
        res = docx.Document(out)
        self.assertEqual(_section_image_sizes(res, "一区虚拟化状态", "Cluster摘要"), [(510, 200)])
        self.assertEqual(_section_image_sizes(res, "二区虚拟化状态", "Cluster摘要"), [(520, 200)])

    def test_permission_error_on_save_uses_timestamp_fallback(self):
        shots = self.tmp_dir / "shots"
        _make_png(shots / "C1" / "nodeA" / "01_摘要.png", 400, 200)

        doc = docx.Document()
        doc.add_heading("虚拟群集检查", level=1)
        doc.add_heading("主机nodeA使用情况", level=2)
        doc.add_heading("主机nodeA摘要信息", level=3)
        doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        src = self.tmp_dir / "tpl_lock.docx"
        out = self.tmp_dir / "out_lock.docx"
        doc.save(src)

        orig_save = docx.document.Document.save
        calls = {"n": 0}

        def flaky_save(self_doc, path):
            calls["n"] += 1
            if calls["n"] == 1:
                raise PermissionError("Word locked")
            return orig_save(self_doc, path)

        with mock.patch.object(docx.document.Document, "save", flaky_save):
            rep = wrf.fill_word_report(src, [shots], out)
        self.assertNotEqual(rep.output_path, out)
        self.assertTrue(rep.output_path.exists())

    def test_clusters_grouped_before_hosts_prefers_direct_name_over_following_hosts(self):
        # 复现多群集集中置顶排版：3 个群集置顶，其后紧跟的 2 台主机都属于主群集，第 3 个群集绝不能被后续主机抢占
        shots = self.tmp_dir / "shots"
        _make_png(shots / "Cluster-Prod" / "_群集" / "摘要" / "摘要.png", 610, 200)
        _make_png(shots / "Cluster-AMD" / "_群集" / "摘要" / "摘要.png", 620, 200)
        _make_png(shots / "Cluster-DR" / "_群集" / "摘要" / "摘要.png", 630, 200)
        _make_png(shots / "Cluster-Prod" / "host01.example.local" / "01_摘要.png", 640, 200)
        _make_png(shots / "Cluster-Prod" / "host02.example.local" / "01_摘要.png", 650, 200)

        doc = docx.Document()
        doc.add_heading("虚拟群集检查", level=1)
        for cl_h2 in ("Cluster-Prod Cluster状态", "Cluster-AMD Cluster状态", "Cluster-DR Cluster状态"):
            doc.add_heading(cl_h2, level=2)
            for h3 in ("Cluster摘要", "Cluster存储容量", "Cluster上的主机"):
                doc.add_heading(h3, level=3)
                doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)
        for h in ("host01.example.local", "host02.example.local"):
            doc.add_heading(f"主机{h}使用情况", level=2)
            doc.add_heading(f"主机{h}摘要信息", level=3)
            doc.add_paragraph(wrf.PLACEHOLDER_VMWARE)

        src = self.tmp_dir / "grouped_top.docx"
        out = self.tmp_dir / "grouped_top_out.docx"
        doc.save(src)

        wrf.fill_word_report(src, [shots], out)
        res = docx.Document(out)
        self.assertEqual(_section_image_sizes(res, "Cluster-Prod Cluster状态", "Cluster摘要"), [(610, 200)])
        self.assertEqual(_section_image_sizes(res, "Cluster-AMD Cluster状态", "Cluster摘要"), [(620, 200)])
        self.assertEqual(_section_image_sizes(res, "Cluster-DR Cluster状态", "Cluster摘要"), [(630, 200)])

    def test_scheme_b_mirror_subfolders_not_indexed_as_fake_hosts(self):
        shots = self.tmp_dir / "shots" / "2026-01-01"
        hdir = shots / "Cluster-SiteA" / "192.168.10.11"
        _make_png(hdir / "01_摘要.png", 400, 200)
        _make_png(hdir / "03_时间配置.png", 400, 200)
        _make_png(hdir / "08_硬件状态.png", 400, 200)
        # 方案 B 分类镜像目录（监控 / 配置/系统 / 监控/性能）
        _make_png(hdir / "摘要" / "01_摘要.png", 400, 200)
        _make_png(hdir / "监控" / "08_硬件状态.png", 400, 200)
        _make_png(hdir / "监控" / "性能" / "04_CPU使用情况.png", 400, 200)
        _make_png(hdir / "配置" / "系统" / "03_时间配置.png", 400, 200)

        idx = wrf.build_shot_index([self.tmp_dir / "shots"])
        self.assertEqual(list(idx.hosts.keys()), ["192.168.10.11"])
        self.assertEqual([c.name for c in idx.clusters], ["Cluster-SiteA"])


if __name__ == "__main__":
    unittest.main()
