# -*- coding: utf-8 -*-
"""
通用客户 Word 巡检报告清洗与 VMware 自动填图引擎（跨 Windows / Ubuntu Linux）。

核心能力：
  1. 一键洗模板（--init-template）：
     将任意客户历史报告（.doc / .docx）另存为干净的标准 .docx 模板——清空全篇旧图
     （兼容 DrawingML 与老式 VML），VMware 章节原位标红【VMware自动填图】，
     交换机/防火墙/NetApp 等非 VMware 章节原位标红【待手工贴图】，保留标题/表格/检查标准。
  2. 跨客户通用填图：
     - 支持老版二进制 .doc（自动只读转换为临时 .docx，绝不改动原文件）；
     - 同时兼容干净模板占位符、历史报告原地换图（DrawingML/VML）、全空小节三种模式；
     - 单项多页滚动截图（如 02_虚拟机.png + _p2.png + _p3.png）按数字页码顺序全部插入；
     - 四级群集归属推断（Excel 别名 -> 相邻主机反推 -> 非泛型群集名边界匹配 -> 单群集唯一兜底），
       支持单客户多 vCenter 共用同一份 Word 报告（可传多个 --shots 或分步增量续填）；
     - 严格隔离非 VMware 章节（Arista/Centec 交换机、Sophos 防火墙、NetApp 存储群集等）；
     - 输出三栏中文核对清单，同时打印到终端并自动落盘至输出 Word 同级目录 .txt。

独立用法示例：
  python word_report_filler.py --init-template "examples/old_report.doc" --out "examples/demo_report_template.docx"
  python word_report_filler.py --doc "examples/demo_report_template.docx" --shots "output/DemoCorp/2026-01-01/shots" --out "output/DemoCorp_report.docx"
  python word_report_filler.py --doc "examples/demo_report_template.docx" --shots "shots_siteA" --shots "shots_siteB" --out "output/merged_report.docx"
"""
from __future__ import annotations

import argparse
import datetime
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, RGBColor
from docx.text.paragraph import Paragraph
from PIL import Image

PLACEHOLDER_VMWARE = "【VMware自动填图】"
PLACEHOLDER_MANUAL = "【待手工贴图】"
PLACEHOLDER_RESULT = "【待核对】"

NS_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
NS_V = "{urn:schemas-microsoft-com:vml}"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_O = "{urn:schemas-microsoft-com:office:office}"
NS_WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

# 主机 8 项核心小节：[(规范标识, 截图前缀, 关键词别名元组)]
HOST_SECTION_SPECS: list[tuple[str, str, tuple[str, ...]]] = [
    ("01_摘要", "01_摘要", ("摘要信息", "摘要")),
    ("02_虚拟机", "02_虚拟机", ("虚拟机情况", "虚拟机")),
    ("03_时间配置", "03_时间配置", ("时间状态", "时间配置", "ntp")),
    ("04_CPU使用情况", "04_CPU使用情况", ("cpu使用情况", "cpu")),
    ("05_内存使用情况", "05_内存使用情况", ("内存使用情况", "内存")),
    ("06_网络使用情况", "06_网络使用情况", ("网络使用情况", "网络")),
    ("07_数据存储情况", "07_数据存储情况", ("数据存储情况", "数据存储")),
    ("08_硬件状态", "08_硬件状态", ("硬件状态检查", "硬件状态", "硬件运行状况")),
]

# 群集 3 项核心小节：[(规范标识, _群集 下相对路径前缀, 关键词别名元组)]
CLUSTER_SECTION_SPECS: list[tuple[str, str, tuple[str, ...]]] = [
    ("群集摘要", "摘要/摘要", ("cluster摘要", "群集摘要", "摘要")),
    ("群集存储容量", "数据存储/数据存储", ("cluster存储容量", "存储容量", "数据存储")),
    ("群集上的主机", "主机/主机", ("cluster上的主机", "上的主机", "cluster主机", "群集主机", "主机列表")),
]

# 非 VMware 强排除词（命中任意一个即视为非 VMware 章节，绝不自动填图）
NON_VMWARE_KEYWORDS = (
    "netapp", "arista", "centec", "sophos", "huawei", "h3c", "cisco", "ruijie",
    "交换机", "防火墙", "存储群集", "存储检查", "巡检结果", "机房环境",
)

# H3 干扰标题排除词（如汇总表格标题“主机资源使用情况”）
IGNORED_H3_KEYWORDS = (
    "资源使用情况", "主机资源", "存储空间状态", "时间状态检测", "ha状态检查",
)

# 过于泛化的群集名（不能仅凭名称子串去盲配 H2，需优先靠下挂主机反推或别名）
GENERIC_CLUSTER_NAMES = {"cluster", "群集", "未分组", "default", "datacenter"}

# 方案 B 分类镜像子目录名（绝不能被误识别为主机目录）
MIRROR_SUBDIR_NAMES = {
    "摘要", "虚拟机", "监控", "性能", "配置", "系统", "存储", "网络",
    "数据存储", "硬件", "硬件运行状况", "时间配置", "权限", "更新", "更多",
}

_DATE_DIR_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_VML_WIDTH_RE = re.compile(r"width\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*(pt|in|cm|mm|px)", re.I)


# ==================== 数据模型 ====================

@dataclass
class ClusterEntry:
    name: str
    cluster_dir: Path       # <...>/<ClusterName>
    shot_dir: Path | None   # <...>/<ClusterName>/_群集（若存在）
    host_names: list[str] = field(default_factory=list)


@dataclass
class HostEntry:
    name: str
    dir_path: Path
    cluster_entry: ClusterEntry | None = None


@dataclass
class ShotIndex:
    hosts: dict[str, HostEntry] = field(default_factory=dict)  # lower(name) -> HostEntry
    clusters: list[ClusterEntry] = field(default_factory=list)  # 按路径独立存储，允许同名群集并存


@dataclass
class H3Section:
    h3_index: int
    title: str
    paragraphs: list[Paragraph]  # 该 H3 之后、下一个标题之前的正文段落


@dataclass
class H2Section:
    h1_title: str
    h2_index: int
    title: str
    h3_sections: list[H3Section] = field(default_factory=list)
    loose_paragraphs: list[Paragraph] = field(default_factory=list)  # H2 与首个 H3 之间的段落
    kind: str = "other"  # "vmware_cluster" | "vmware_host" | "other"


@dataclass
class TemplateCleanReport:
    source_path: Path
    output_path: Path
    removed_images: int = 0
    vmware_placeholders: int = 0
    manual_placeholders: int = 0
    cleared_results: int = 0
    detected_clusters: list[str] = field(default_factory=list)
    detected_hosts: list[str] = field(default_factory=list)


@dataclass
class FillReport:
    source_path: Path
    output_path: Path
    checklist_path: Path | None = None
    dry_run: bool = False
    filled_clusters: list[str] = field(default_factory=list)
    filled_hosts: list[str] = field(default_factory=list)
    cluster_bindings: list[str] = field(default_factory=list)
    filled_slots: int = 0
    inserted_images: int = 0
    multipage_details: list[str] = field(default_factory=list)
    # 三栏核对清单：
    missing_placeholder_slots: list[str] = field(default_factory=list)  # 🔴 仍为空白/待填占位
    kept_existing_slots: list[str] = field(default_factory=list)        # 🟡 本批未含、保留已有旧图
    extra_clusters: list[str] = field(default_factory=list)             # 🔵 截图有但文档未命中
    extra_hosts: list[str] = field(default_factory=list)                # 🔵 截图有但文档未命中


# ==================== 1. 老版 .doc 只读转换 ====================

def _is_zip_docx(path: Path) -> bool:
    with open(path, "rb") as f:
        magic = f.read(4)
    return magic == b"PK\x03\x04"


def _convert_doc_via_word_com(src_abs: str, dst_abs: str) -> None:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    word = None
    doc_com = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc_com = word.Documents.Open(src_abs, ReadOnly=True)
        doc_com.SaveAs2(dst_abs, FileFormat=16)  # wdFormatXMLDocument (.docx)
    finally:
        if doc_com is not None:
            try:
                doc_com.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _convert_doc_via_libreoffice(src_path: Path, tmp_dir: Path) -> Path:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError(
            "未检测到 LibreOffice (soffice)，无法转换老版 .doc 文件；请安装 LibreOffice 或先在 Word 中另存为 .docx。"
        )
    cmd = [soffice, "--headless", "--convert-to", "docx", "--outdir", str(tmp_dir), str(src_path.resolve())]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    expected = tmp_dir / f"{src_path.stem}.docx"
    if proc.returncode != 0 or not expected.exists():
        raise RuntimeError(f"LibreOffice 转换 .doc 失败：{proc.stderr or proc.stdout}")
    return expected


def ensure_docx_copy(src_path: Path, tmp_dir: Path) -> Path:
    """将源 Word 文件（.docx 或老版 .doc）只读转为 tmp_dir 下的 .docx 副本，绝不修改原文件。"""
    src_path = Path(src_path)
    if not src_path.exists():
        raise FileNotFoundError(f"找不到 Word 文件：{src_path}")
    tmp_dir.mkdir(parents=True, exist_ok=True)
    dst_path = tmp_dir / f"{src_path.stem}.docx"

    if _is_zip_docx(src_path):
        shutil.copy2(src_path, dst_path)
        return dst_path

    # 老版二进制 .doc（OLE2）
    if sys.platform == "win32":
        try:
            _convert_doc_via_word_com(str(src_path.resolve()), str(dst_path.resolve()))
            if dst_path.exists():
                return dst_path
        except Exception as e_com:
            # Windows 若无本机 Word，回退尝试 LibreOffice
            if shutil.which("soffice") or shutil.which("libreoffice"):
                return _convert_doc_via_libreoffice(src_path, tmp_dir)
            raise RuntimeError(
                f"调用 Microsoft Word 转换老版 .doc 失败（{e_com}），且未检测到 LibreOffice。"
                "请确认本机已安装 Word 或先将文件另存为 .docx。"
            ) from e_com
    return _convert_doc_via_libreoffice(src_path, tmp_dir)


# ==================== 2. 截图目录索引与多页自然排序 ====================

def collect_paged_shots(dir_path: Path, prefix: str) -> list[Path]:
    """收集 <prefix>.png 及 <prefix>_p2.png, _p3.png... 按数字页码严格升序排列，自动忽略 _错误_*.png。"""
    if not dir_path or not dir_path.exists():
        return []
    paged: list[tuple[int, Path]] = []
    page_re = re.compile(rf"^{re.escape(prefix)}(?:_p(\d+))?\.png$", re.I)
    for f in dir_path.iterdir():
        if not f.is_file() or f.name.startswith("_"):
            continue
        m = page_re.match(f.name)
        if not m:
            continue
        page_num = int(m.group(1)) if m.group(1) else 1
        paged.append((page_num, f))
    paged.sort(key=lambda pair: (pair[0], pair[1].name.lower()))
    return [p for _, p in paged]


def _resolve_effective_shot_root(root: Path) -> list[Path]:
    """
    兼容多种传入路径：
      - 直接传 <...>/<Cluster>/<Host>/01_摘要.png 的根目录
      - 传包含 YYYY-MM-DD 子目录的上级目录（自动取最新日期目录，避免旧月截图混入）
      - 传包含多个 shots_<vc>/ 子目录的目录
    """
    root = Path(root)
    if not root.exists():
        return []
    subdirs = [d for d in root.iterdir() if d.is_dir()]
    if not subdirs:
        return [root]

    # 如果当前层直接包含主机核心图或 _群集 子目录，直接使用当前层
    if any(f.is_file() and re.match(r"^0[1-8]_.*\.png$", f.name) for f in root.iterdir()):
        return [root]
    for d in subdirs:
        if (d / "_群集").is_dir() or any(
            f.is_file() and re.match(r"^0[1-8]_.*\.png$", f.name) for f in d.iterdir()
        ):
            return [root]

    # 如果所有或部分子目录都是 YYYY-MM-DD 日期目录，优先取最新日期目录
    date_dirs = sorted([d for d in subdirs if _DATE_DIR_RE.match(d.name)], key=lambda p: p.name)
    if date_dirs:
        return [date_dirs[-1]]

    return [root]


def build_shot_index(shot_roots: Iterable[Path]) -> ShotIndex:
    """
    扫描 1 个或多个截图根目录，建立主索引：
      - 每个群集目录独立存储为 ClusterEntry（按目录路径区分，支持多 vCenter 同名 Cluster）
      - 每个主机绑定到精确所属的 ClusterEntry，供相邻主机投票反推群集归属
    """
    idx = ShotIndex()
    cluster_by_path: dict[Path, ClusterEntry] = {}

    def _get_or_create_cluster(cl_dir: Path) -> ClusterEntry:
        resolved = cl_dir.resolve()
        if resolved not in cluster_by_path:
            cl_shot_dir = cl_dir / "_群集"
            entry = ClusterEntry(
                name=cl_dir.name,
                cluster_dir=cl_dir,
                shot_dir=cl_shot_dir if cl_shot_dir.is_dir() else None,
            )
            cluster_by_path[resolved] = entry
            idx.clusters.append(entry)
        return cluster_by_path[resolved]

    effective_roots: list[Path] = []
    for raw_root in shot_roots:
        effective_roots.extend(_resolve_effective_shot_root(Path(raw_root)))

    for root in effective_roots:
        # 1) 先扫描所有 _群集 目录
        for cl_sub in sorted(root.rglob("_群集")):
            if not cl_sub.is_dir():
                continue
            cl_dir = cl_sub.parent
            _get_or_create_cluster(cl_dir)

        # 2) 再扫描所有含 01_~08_ 主机核心图的目录（按路径深度升序，确保先发现真实主机根目录再自动跳过所有镜像子目录）
        seen_host_dirs: set[Path] = set()
        pngs = sorted(root.rglob("0[1-8]_*.png"), key=lambda p: (len(p.parts), str(p)))
        for png in pngs:
            if png.name.startswith("_"):
                continue
            host_dir = png.parent
            host_resolved = host_dir.resolve()
            if host_resolved in seen_host_dirs:
                continue
            # 排除 _群集 内目录、分类镜像子目录，以及任何已识别主机目录的下级子目录
            if "_群集" in host_dir.parts or host_dir.name in MIRROR_SUBDIR_NAMES:
                continue
            if any(anc.resolve() in seen_host_dirs for anc in host_dir.parents):
                continue
            seen_host_dirs.add(host_resolved)

            host_name = host_dir.name
            parent_dir = host_dir.parent
            cl_entry: ClusterEntry | None = None
            if parent_dir.resolve() != root.resolve() and not _DATE_DIR_RE.match(parent_dir.name):
                cl_entry = _get_or_create_cluster(parent_dir)
                if host_name not in cl_entry.host_names:
                    cl_entry.host_names.append(host_name)

            idx.hosts[host_name.lower()] = HostEntry(
                name=host_name,
                dir_path=host_dir,
                cluster_entry=cl_entry,
            )

    return idx


# ==================== 3. 文档结构解析与语义识别 ====================

def heading_level(p: Paragraph) -> int | None:
    name = (p.style.name if p.style else "") or ""
    m = re.match(r"^(?:Heading|标题)\s*(\d+)$", name.strip(), re.I)
    return int(m.group(1)) if m else None


def _contains_any(text: str, keywords: Iterable[str]) -> bool:
    low = (text or "").lower()
    return any(kw.lower() in low for kw in keywords)


def _boundary_match(text: str, token: str) -> bool:
    """使用非字母/数字/点/连字符边界匹配主机名或群集名，杜绝 192.168.10.1 误命中 192.168.10.11。"""
    if not token:
        return False
    pattern = rf"(?<![A-Za-z0-9.\-]){re.escape(token)}(?![A-Za-z0-9.\-])"
    return re.search(pattern, text, re.I) is not None


def match_host_h3_spec(title: str) -> tuple[str, str] | None:
    """将 H3 标题匹配到主机 8 项核心规范：(slot_label, file_prefix)。"""
    t = (title or "").strip()
    if not t or _contains_any(t, NON_VMWARE_KEYWORDS) or _contains_any(t, IGNORED_H3_KEYWORDS):
        return None
    low = t.lower()
    for slot_label, prefix, kws in HOST_SECTION_SPECS:
        for kw in kws:
            if kw in low:
                return slot_label, prefix
    return None


def match_cluster_h3_spec(title: str) -> tuple[str, str] | None:
    """将 H3 标题匹配到群集 3 项核心规范：(slot_label, rel_path_prefix)。"""
    t = (title or "").strip()
    if not t or _contains_any(t, NON_VMWARE_KEYWORDS) or _contains_any(t, IGNORED_H3_KEYWORDS):
        return None
    low = t.lower()
    for slot_label, rel_prefix, kws in CLUSTER_SECTION_SPECS:
        for kw in kws:
            if kw in low:
                return slot_label, rel_prefix
    return None


def parse_doc_sections(doc: docx.Document) -> list[H2Section]:
    """将 Word 文档段落流解析为 H2Section 列表，并自动判定每个 H2 的结构类别。"""
    sections: list[H2Section] = []
    cur_h1 = ""
    cur_h2: H2Section | None = None
    cur_h3: H3Section | None = None

    for idx, p in enumerate(doc.paragraphs):
        lvl = heading_level(p)
        txt = p.text.strip()
        if lvl == 1:
            cur_h1 = txt
            cur_h2 = None
            cur_h3 = None
            continue
        if lvl == 2:
            cur_h2 = H2Section(h1_title=cur_h1, h2_index=idx, title=txt)
            sections.append(cur_h2)
            cur_h3 = None
            continue
        if lvl == 3:
            if cur_h2 is None:
                cur_h2 = H2Section(h1_title=cur_h1, h2_index=idx, title="")
                sections.append(cur_h2)
            cur_h3 = H3Section(h3_index=idx, title=txt, paragraphs=[])
            cur_h2.h3_sections.append(cur_h3)
            continue

        # 正文段落
        if cur_h3 is not None:
            cur_h3.paragraphs.append(p)
        elif cur_h2 is not None:
            cur_h2.loose_paragraphs.append(p)

    # 结构化分类：严格隔离非 VMware 章节
    for sec in sections:
        if _contains_any(sec.h1_title, NON_VMWARE_KEYWORDS) or _contains_any(sec.title, NON_VMWARE_KEYWORDS):
            sec.kind = "other"
            continue

        cluster_hits = {
            spec[0]
            for h3 in sec.h3_sections
            if (spec := match_cluster_h3_spec(h3.title)) is not None
        }
        host_hits = {
            spec[0]
            for h3 in sec.h3_sections
            if (spec := match_host_h3_spec(h3.title)) is not None
        }

        # 排除汇总表标题（如“主机资源使用情况”）
        if _contains_any(sec.title, IGNORED_H3_KEYWORDS) and not host_hits and not cluster_hits:
            sec.kind = "other"
        elif len(cluster_hits) >= 2 and not sec.title.startswith("主机"):
            sec.kind = "vmware_cluster"
        elif len(host_hits) >= 3 or (
            ("主机" in sec.title or "esxi" in sec.title.lower())
            and not _contains_any(sec.title, IGNORED_H3_KEYWORDS)
            and len(host_hits) >= 1
        ):
            sec.kind = "vmware_host"
        else:
            sec.kind = "other"

    return sections


def _match_host_h2(sec: H2Section, shot_index: ShotIndex, host_aliases: dict[str, str]) -> HostEntry | None:
    """将 H2 标题绑定到真实截图目录中的 HostEntry（Tier 1 显式别名 -> Tier 2 长度降序边界正则）。"""
    if sec.kind != "vmware_host":
        return None

    # Tier 1: Excel 显式别名
    for host_name, alias in host_aliases.items():
        alias = (alias or "").strip()
        if not alias:
            continue
        if alias.lower() in sec.title.lower():
            entry = shot_index.hosts.get(host_name.lower())
            if entry is not None:
                return entry

    # Tier 2: 长度降序 + 边界正则
    candidates = sorted(shot_index.hosts.values(), key=lambda e: len(e.name), reverse=True)
    for entry in candidates:
        if _boundary_match(sec.title, entry.name):
            return entry
    return None


def _bind_clusters_four_tier(
    sections: list[H2Section],
    host_bindings: dict[int, HostEntry],
    shot_index: ShotIndex,
    cluster_aliases: dict[str, str],
) -> dict[int, tuple[ClusterEntry, str]]:
    """
    四级级联绑定所有 VMware Cluster H2：
      Tier 1: Excel 显式别名
      Tier 2: 非泛型群集名边界匹配（优先于相邻主机投票，避免多群集集中置顶时被后续主力群集主机抢占）
      Tier 3: 相邻主机归属多数票反推（精准区分中文昵称及双 vCenter 同名 Cluster）
      Tier 4: 文档仅 1 个群集节 且 截图目录仅 1 个群集时的唯一配对兜底
    返回: {h2_index: (ClusterEntry, binding_reason)}
    """
    cluster_h2s = [s for s in sections if s.kind == "vmware_cluster"]
    result: dict[int, tuple[ClusterEntry, str]] = {}
    if not cluster_h2s or not shot_index.clusters:
        return result

    all_clusters = shot_index.clusters
    sec_pos_by_h2 = {s.h2_index: pos for pos, s in enumerate(sections)}

    # ---- Tier 1: Excel 显式别名 ----
    for sec in cluster_h2s:
        for cl_name, alias in cluster_aliases.items():
            alias = (alias or "").strip()
            if not alias or alias.lower() not in sec.title.lower():
                continue
            matches = [c for c in all_clusters if c.name.lower() == cl_name.lower()]
            if len(matches) == 1:
                result[sec.h2_index] = (matches[0], f"Excel别名({alias})")
                break

    # ---- Tier 2: 非泛型群集名边界匹配（按名称长度降序） ----
    non_generic = sorted(
        [c for c in all_clusters if c.name.lower() not in GENERIC_CLUSTER_NAMES],
        key=lambda c: len(c.name),
        reverse=True,
    )
    for sec in cluster_h2s:
        if sec.h2_index in result:
            continue
        for c in non_generic:
            if _boundary_match(sec.title, c.name):
                result[sec.h2_index] = (c, f"名称边界匹配({c.name})")
                break

    # ---- Tier 3: 相邻主机归属多数票反推 ----
    claimed_ids = {id(pair[0]) for pair in result.values()}
    for sec in cluster_h2s:
        if sec.h2_index in result:
            continue
        start_pos = sec_pos_by_h2[sec.h2_index] + 1
        votes: Counter[int] = Counter()  # index into all_clusters -> count
        cl_id_map = {id(c): i for i, c in enumerate(all_clusters)}
        for nxt in sections[start_pos:]:
            if nxt.h1_title != sec.h1_title or nxt.kind == "vmware_cluster":
                break
            if nxt.kind == "vmware_host" and nxt.h2_index in host_bindings:
                he = host_bindings[nxt.h2_index]
                if he.cluster_entry is not None and id(he.cluster_entry) in cl_id_map:
                    if id(he.cluster_entry) not in claimed_ids:
                        votes[cl_id_map[id(he.cluster_entry)]] += 1
        if votes:
            top = votes.most_common(2)
            if len(top) == 1 or top[0][1] > top[1][1]:
                chosen = all_clusters[top[0][0]]
                result[sec.h2_index] = (chosen, f"相邻主机归属反推({top[0][1]}台)")
                claimed_ids.add(id(chosen))

    # ---- Tier 4: 唯一单群集 1 对 1 兜底 ----
    if len(cluster_h2s) == 1 and len(all_clusters) == 1:
        only_sec = cluster_h2s[0]
        if only_sec.h2_index not in result:
            result[only_sec.h2_index] = (all_clusters[0], "单群集唯一自动配对")

    return result


# ==================== 4. XML 图片检测、宽度读取、清理与多页插入 ====================

def _paragraph_has_image(p: Paragraph) -> bool:
    return bool(
        p._p.findall(f".//{NS_A}blip")
        or p._p.findall(f".//{NS_V}imagedata")
        or p._p.findall(f".//{NS_W}drawing")
        or p._p.findall(f".//{NS_W}pict")
    )


def _extract_image_rids_from_element(el) -> set[str]:
    rids: set[str] = set()
    for blip in el.findall(f".//{NS_A}blip"):
        for attr in (f"{NS_R}embed", f"{NS_R}link"):
            v = blip.get(attr)
            if v:
                rids.add(v)
    for im in el.findall(f".//{NS_V}imagedata"):
        for attr in (f"{NS_R}id", f"{NS_O}relid"):
            v = im.get(attr)
            if v:
                rids.add(v)
    return rids


def _collect_all_doc_rids(doc: docx.Document) -> set[str]:
    """扫描整份文档正文及页眉页脚当前仍在被引用的所有图片 rId，确保 drop_rel 绝不误删共享图。"""
    rids = _extract_image_rids_from_element(doc.element.body)
    for sec in doc.sections:
        for hdr_ftr in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if hdr_ftr is not None and hdr_ftr._element is not None:
                rids |= _extract_image_rids_from_element(hdr_ftr._element)
    return rids


def _safe_drop_unused_rids(doc: docx.Document, candidate_rids: set[str]) -> None:
    if not candidate_rids:
        return
    still_used = _collect_all_doc_rids(doc)
    for rid in candidate_rids - still_used:
        try:
            doc.part.drop_rel(rid)
        except Exception:
            pass


def _strip_images_from_paragraph(p: Paragraph) -> tuple[int, set[str]]:
    """移除段落内的全部 DrawingML/VML 图片节点（保留同段文字），返回 (移除图片数, 被移除的 rId 集合)。"""
    removed = 0
    rids: set[str] = set()
    for r_el in list(p._p.findall(f"{NS_W}r")):
        drawings = r_el.findall(f"{NS_W}drawing")
        picts = r_el.findall(f"{NS_W}pict")
        if not drawings and not picts:
            continue
        for node in drawings + picts:
            node_rids = _extract_image_rids_from_element(node)
            rids |= node_rids
            removed += max(1, len(node_rids))
            r_el.remove(node)
        # 如果该 run 移除图片后只剩属性或为空，顺手删掉空 run
        remaining_children = [ch for ch in r_el if ch.tag != f"{NS_W}rPr"]
        if not remaining_children:
            p._p.remove(r_el)
    # 兜底处理罕见直接挂在段落下的 pict/drawing
    for tag in (f"{NS_W}drawing", f"{NS_W}pict"):
        for node in list(p._p.findall(tag)):
            node_rids = _extract_image_rids_from_element(node)
            rids |= node_rids
            removed += max(1, len(node_rids))
            p._p.remove(node)
    return removed, rids


def _remove_paragraph_element(p: Paragraph) -> None:
    parent = p._p.getparent()
    if parent is not None:
        parent.remove(p._p)


def _insert_paragraph_after(anchor_p: Paragraph) -> Paragraph:
    new_p = OxmlElement("w:p")
    anchor_p._p.addnext(new_p)
    return Paragraph(new_p, anchor_p._parent)


def _page_usable_width_emu(doc: docx.Document) -> int:
    try:
        sec = doc.sections[0]
        w = int(sec.page_width) - int(sec.left_margin) - int(sec.right_margin)
        if int(Cm(10.0)) <= w <= int(Cm(22.0)):
            return w
    except Exception:
        pass
    return int(Cm(14.8))


def _extract_existing_width_emu(paragraphs: list[Paragraph], fallback_emu: int) -> int:
    min_emu = int(Cm(11.0))
    max_emu = max(fallback_emu, int(Cm(16.0)))
    for p in paragraphs:
        # 1) DrawingML wp:extent
        ext = p._p.find(f".//{NS_WP}extent")
        if ext is not None and ext.get("cx"):
            try:
                cx = int(ext.get("cx"))
                return max(min_emu, min(cx, max_emu))
            except ValueError:
                pass
        # 2) VML v:shape style="width:..."
        for shape in p._p.findall(f".//{NS_V}shape"):
            style = shape.get("style") or ""
            m = _VML_WIDTH_RE.search(style)
            if m:
                val = float(m.group(1))
                unit = m.group(2).lower()
                mult = {"pt": 12700, "in": 914400, "cm": 360000, "mm": 36000, "px": 9525}[unit]
                cx = int(val * mult)
                return max(min_emu, min(cx, max_emu))
    return fallback_emu


def _set_red_placeholder(p: Paragraph, text: str) -> None:
    p.text = ""
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = RGBColor(0xDC, 0x26, 0x26)


def _add_scaled_picture(p: Paragraph, img_path: Path, target_w_emu: int, max_h_cm: float) -> None:
    with Image.open(img_path) as im:
        px_w, px_h = im.size
    if px_w <= 0 or px_h <= 0:
        px_w, px_h = 1600, 900

    w = target_w_emu
    h = int(w * px_h / px_w)
    max_h_emu = int(Cm(max_h_cm))
    if h > max_h_emu:
        h = max_h_emu
        w = max(1, int(h * px_w / px_h))

    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(img_path), width=Emu(w), height=Emu(h))


def _insert_pictures_into_section(
    doc: docx.Document,
    h3_sec: H3Section,
    shots: list[Path],
    max_h_cm: float,
) -> tuple[int, set[str]]:
    """
    双模式向 H3 小节写入 1..N 张截图（顺序排列）：
      - 模式 1：命中【VMware自动填图】占位符 -> 原位清空并顺次插图
      - 模式 2：存在旧图（DrawingML/VML，含多张连续旧图）-> 移除旧图并原位顺次插图
      - 模式 3：空白小节 -> 在小节最后一个非空段落（或 H3 标题）正下方顺次插图
    返回 (插入图片数, 待检查清理的旧 rId 集合)。
    """
    usable_w = _page_usable_width_emu(doc)
    target_w = _extract_existing_width_emu(h3_sec.paragraphs, usable_w)
    removed_rids: set[str] = set()

    # 查找占位符段落与旧图段落
    ph_paras = [p for p in h3_sec.paragraphs if PLACEHOLDER_VMWARE in p.text]
    img_paras = [p for p in h3_sec.paragraphs if _paragraph_has_image(p)]

    anchor_p: Paragraph | None = None
    if ph_paras:
        anchor_p = ph_paras[0]
        # 清理多余占位符段落（若有）
        for extra_ph in ph_paras[1:]:
            if extra_ph.text.strip() == PLACEHOLDER_VMWARE:
                _remove_paragraph_element(extra_ph)
        # 若同小节混有旧图也一并清理
        for ip in img_paras:
            _, rids = _strip_images_from_paragraph(ip)
            removed_rids |= rids
            if ip is not anchor_p and not ip.text.strip():
                _remove_paragraph_element(ip)
        anchor_p.text = ""
    elif img_paras:
        anchor_p = img_paras[0]
        for idx, ip in enumerate(img_paras):
            _, rids = _strip_images_from_paragraph(ip)
            removed_rids |= rids
            if idx > 0 and not ip.text.strip():
                _remove_paragraph_element(ip)
        # 如果首张旧图所在段落还带文字，则新建紧邻下一段来放新图，避免擦掉文字
        if anchor_p.text.strip():
            anchor_p = _insert_paragraph_after(anchor_p)
    else:
        # 模式 3：全空小节，定位到最后一个非空正文段落（否则 H3 标题自身）之后插图
        non_empty = [p for p in h3_sec.paragraphs if p.text.strip()]
        base_p = non_empty[-1] if non_empty else doc.paragraphs[h3_sec.h3_index]
        anchor_p = _insert_paragraph_after(base_p)

    # 按顺序写入第 1..N 张截图
    cur_p = anchor_p
    for i, shot in enumerate(shots):
        if i > 0:
            cur_p = _insert_paragraph_after(cur_p)
        _add_scaled_picture(cur_p, shot, target_w, max_h_cm)

    return len(shots), removed_rids


def _safe_save_docx(doc: docx.Document, target_path: Path, allow_overwrite: bool = False,
                    forbidden_src: Path | None = None) -> Path:
    """安全存盘：绝不覆盖原模板；遇 Word 文件锁自动追加时间戳另存。"""
    target_path = Path(target_path)
    if target_path.suffix.lower() != ".docx":
        target_path = target_path.with_suffix(".docx")

    if not allow_overwrite and forbidden_src is not None:
        try:
            if target_path.resolve() == forbidden_src.resolve():
                target_path = target_path.with_name(f"{target_path.stem}_已填图.docx")
        except Exception:
            pass

    target_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        doc.save(str(target_path))
        return target_path
    except PermissionError:
        ts = datetime.datetime.now().strftime("%H%M%S")
        fallback = target_path.with_name(f"{target_path.stem}_{ts}.docx")
        print(f"提示：{target_path.name} 正被 Word/WPS 打开占用，已自动另存为：{fallback.name}")
        doc.save(str(fallback))
        return fallback


# ==================== 5. 一键洗模板（--init-template） ====================

def _clear_result_line(p: Paragraph) -> bool:
    """将 '检查结果：xxx' 行清空为 '检查结果：【待核对】'。"""
    t = p.text.strip()
    m = re.match(r"^(检查结果\s*[：:])(.*)$", t)
    if not m:
        return False
    prefix = m.group(1)
    p.text = ""
    p.add_run(prefix)
    run = p.add_run(PLACEHOLDER_RESULT)
    run.bold = True
    run.font.color.rgb = RGBColor(0xDC, 0x26, 0x26)
    return True


def init_word_template(src_path: Path, out_path: Path, clear_results: bool = False) -> TemplateCleanReport:
    """
    将历史客户报告（.doc / .docx）一键清洗为干净的标准 .docx 模板：
      - 清除全篇所有旧图（DrawingML + VML），并安全释放未引用图片关系；
      - VMware 小节原位标记红色【VMware自动填图】，非 VMware 小节标记红色【待手工贴图】；
      - 同一小节连续多张旧图合并为 1 行占位符；
      - 绝不改动原始文件。
    """
    src_path = Path(src_path)
    out_path = Path(out_path)
    if out_path.suffix.lower() != ".docx":
        out_path = out_path.with_suffix(".docx")
    if out_path.resolve() == src_path.resolve():
        out_path = out_path.with_name(f"模板_{src_path.stem}.docx")

    report = TemplateCleanReport(source_path=src_path, output_path=out_path)

    with tempfile.TemporaryDirectory(prefix="wf_tpl_") as tmp_s:
        working_docx = ensure_docx_copy(src_path, Path(tmp_s))
        doc = docx.Document(str(working_docx))
        sections = parse_doc_sections(doc)

        all_removed_rids: set[str] = set()
        handled_para_ids: set[int] = set()

        def _clean_group(paras: list[Paragraph], is_vmware_slot: bool, h3_index: int | None = None):
            img_paras = [p for p in paras if _paragraph_has_image(p)]
            for p in paras:
                handled_para_ids.add(id(p._p))
                if clear_results and _clear_result_line(p):
                    report.cleared_results += 1

            if not img_paras:
                # 历史报告里偶发漏贴某个 VMware 小节图时，洗模板也顺手补齐占位符
                if is_vmware_slot and h3_index is not None:
                    if not any(PLACEHOLDER_VMWARE in p.text for p in paras):
                        non_empty = [p for p in paras if p.text.strip()]
                        base_p = non_empty[-1] if non_empty else doc.paragraphs[h3_index]
                        _set_red_placeholder(_insert_paragraph_after(base_p), PLACEHOLDER_VMWARE)
                        report.vmware_placeholders += 1
                return

            ph_text = PLACEHOLDER_VMWARE if is_vmware_slot else PLACEHOLDER_MANUAL
            for idx, ip in enumerate(img_paras):
                cnt, rids = _strip_images_from_paragraph(ip)
                report.removed_images += cnt
                all_removed_rids.update(rids)
                if idx == 0:
                    if ip.text.strip():
                        ph_p = _insert_paragraph_after(ip)
                        _set_red_placeholder(ph_p, ph_text)
                    else:
                        _set_red_placeholder(ip, ph_text)
                    if is_vmware_slot:
                        report.vmware_placeholders += 1
                    else:
                        report.manual_placeholders += 1
                else:
                    if not ip.text.strip():
                        _remove_paragraph_element(ip)

        for sec in sections:
            if sec.kind == "vmware_cluster":
                report.detected_clusters.append(sec.title)
            elif sec.kind == "vmware_host":
                report.detected_hosts.append(sec.title)

            _clean_group(sec.loose_paragraphs, is_vmware_slot=False)
            for h3 in sec.h3_sections:
                is_vmw = False
                if sec.kind == "vmware_cluster" and match_cluster_h3_spec(h3.title) is not None:
                    is_vmw = True
                elif sec.kind == "vmware_host" and match_host_h3_spec(h3.title) is not None:
                    is_vmw = True
                _clean_group(h3.paragraphs, is_vmware_slot=is_vmw, h3_index=h3.h3_index)

        # 清理不在任何 H2 章节内的残留图片（如封面或 H1 下散落旧图），统一标为【待手工贴图】
        for p in list(doc.paragraphs):
            if id(p._p) in handled_para_ids:
                continue
            if _paragraph_has_image(p):
                cnt, rids = _strip_images_from_paragraph(p)
                report.removed_images += cnt
                all_removed_rids |= rids
                if p.text.strip():
                    _set_red_placeholder(_insert_paragraph_after(p), PLACEHOLDER_MANUAL)
                else:
                    _set_red_placeholder(p, PLACEHOLDER_MANUAL)
                report.manual_placeholders += 1

        _safe_drop_unused_rids(doc, all_removed_rids)
        report.output_path = _safe_save_docx(doc, out_path, allow_overwrite=False, forbidden_src=src_path)

    return report


# ==================== 6. 通用填图主流程与核对清单 ====================

def document_has_vmware_placeholders(doc_path: Path) -> int:
    """快速统计 .docx 中剩余的【VMware自动填图】占位符数量（用于同日多 vCenter 自动增量续填判定）。"""
    doc_path = Path(doc_path)
    if not doc_path.exists() or not _is_zip_docx(doc_path):
        return 0
    try:
        doc = docx.Document(str(doc_path))
        return sum(1 for p in doc.paragraphs if PLACEHOLDER_VMWARE in p.text)
    except Exception:
        return 0


def format_fill_checklist(report: FillReport) -> str:
    """生成三栏分栏中文核对清单文本（用于终端展示及同目录 .txt 落盘）。"""
    lines = [
        "================ Word 填图核对清单 ================",
        f"源模板/文档：{report.source_path}",
        f"输出文档  ：{report.output_path}" + ("  [仅检查模式 --dry-run，未写入]" if report.dry_run else ""),
        f"已成功填入：群集 {len(report.filled_clusters)} 个、主机 {len(report.filled_hosts)} 台，"
        f"共更新 {report.filled_slots} 个小节、插入 {report.inserted_images} 张图片",
    ]
    if report.cluster_bindings:
        lines.append("")
        lines.append("[群集自动匹配详情]")
        for b in report.cluster_bindings:
            lines.append(f"  - {b}")
    if report.multipage_details:
        lines.append("")
        lines.append(f"[多页滚动截图明细] ({len(report.multipage_details)} 项)")
        for m in report.multipage_details:
            lines.append(f"  - {m}")

    lines.append("")
    lines.append(f"[🔴 仍为空白/待填占位（必查漏项）] ({len(report.missing_placeholder_slots)} 项)")
    if report.missing_placeholder_slots:
        for item in report.missing_placeholder_slots:
            lines.append(f"  - {item}")
    else:
        lines.append("  （无！全部 VMware 占位均已填满）")

    lines.append("")
    lines.append(
        f"[🟡 本批未包含、保留文档原有图片（多vCenter增量或旧报告复核）] ({len(report.kept_existing_slots)} 项)"
    )
    if report.kept_existing_slots:
        for item in report.kept_existing_slots:
            lines.append(f"  - {item}")
    else:
        lines.append("  （无）")

    extra_total = len(report.extra_clusters) + len(report.extra_hosts)
    lines.append("")
    lines.append(f"[🔵 有新截图但 Word 模板中未找到对应章节（疑似新增设备）] ({extra_total} 项)")
    if extra_total:
        for c in report.extra_clusters:
            lines.append(f"  - 群集 {c}")
        for h in report.extra_hosts:
            lines.append(f"  - 主机 {h}")
    else:
        lines.append("  （无）")

    lines.append("===================================================")
    return "\n".join(lines) + "\n"


def fill_word_report(
    doc_path: Path,
    shot_roots: list[Path] | Path,
    out_path: Path,
    aliases: dict[str, dict[str, str]] | None = None,
    max_height_cm: float = 17.5,
    dry_run: bool = False,
    allow_overwrite_output: bool = False,
) -> FillReport:
    """
    核心跨客户填图函数：
      - 支持 .doc / .docx 输入；
      - 支持单个或多个 --shots 目录（多 vCenter 合并）；
      - 支持占位符 / 旧图 / 全空小节三模式及多页滚动截图按序插入；
      - 自动输出三栏核对清单并同目录落盘 .txt。
    """
    doc_path = Path(doc_path)
    out_path = Path(out_path)
    roots = [shot_roots] if isinstance(shot_roots, (str, Path)) else list(shot_roots)
    shot_index = build_shot_index([Path(r) for r in roots])

    aliases = aliases or {}
    host_aliases = aliases.get("hosts") or {}
    cluster_aliases = aliases.get("clusters") or {}

    report = FillReport(source_path=doc_path, output_path=out_path, dry_run=dry_run)

    with tempfile.TemporaryDirectory(prefix="wf_fill_") as tmp_s:
        working_docx = ensure_docx_copy(doc_path, Path(tmp_s))
        doc = docx.Document(str(working_docx))
        sections = parse_doc_sections(doc)

        # 1. 先绑定全部已匹配主机 H2（为群集 Tier 2 相邻主机反推提供依据）
        host_bindings: dict[int, HostEntry] = {}
        for sec in sections:
            he = _match_host_h2(sec, shot_index, host_aliases)
            if he is not None:
                host_bindings[sec.h2_index] = he

        # 2. 四级级联绑定全部 VMware Cluster H2
        cluster_bindings = _bind_clusters_four_tier(sections, host_bindings, shot_index, cluster_aliases)

        used_host_keys: set[str] = set()
        used_cluster_ids: set[int] = set()
        all_removed_rids: set[str] = set()

        def _classify_unfilled_slot(label: str, h3: H3Section):
            has_ph = any(PLACEHOLDER_VMWARE in p.text for p in h3.paragraphs)
            has_img = any(_paragraph_has_image(p) for p in h3.paragraphs)
            if has_img and not has_ph:
                report.kept_existing_slots.append(label)
            else:
                report.missing_placeholder_slots.append(label)

        # 3. 逐章节填入截图
        for sec in sections:
            if sec.kind == "vmware_cluster":
                bound = cluster_bindings.get(sec.h2_index)
                if bound is not None:
                    cl_entry, reason = bound
                    used_cluster_ids.add(id(cl_entry))
                    report.cluster_bindings.append(f"{sec.title} -> {cl_entry.name} [{reason}]")
                    filled_any = False
                    for h3 in sec.h3_sections:
                        spec = match_cluster_h3_spec(h3.title)
                        if spec is None:
                            continue
                        slot_label, rel_prefix = spec
                        shots: list[Path] = []
                        if cl_entry.shot_dir is not None:
                            sub_name, file_prefix = rel_prefix.split("/", 1)
                            shots = collect_paged_shots(cl_entry.shot_dir / sub_name, file_prefix)
                        if not shots:
                            _classify_unfilled_slot(f"群集 {sec.title} / {slot_label}", h3)
                            continue
                        filled_any = True
                        report.filled_slots += 1
                        report.inserted_images += len(shots)
                        if len(shots) > 1:
                            report.multipage_details.append(
                                f"群集 {sec.title} / {slot_label} ({len(shots)} 页)"
                            )
                        if not dry_run:
                            _, rids = _insert_pictures_into_section(doc, h3, shots, max_height_cm)
                            all_removed_rids |= rids
                    if filled_any and sec.title not in report.filled_clusters:
                        report.filled_clusters.append(sec.title)
                else:
                    for h3 in sec.h3_sections:
                        spec = match_cluster_h3_spec(h3.title)
                        if spec is not None:
                            _classify_unfilled_slot(f"群集 {sec.title} / {spec[0]}", h3)

            elif sec.kind == "vmware_host":
                he = host_bindings.get(sec.h2_index)
                if he is not None:
                    used_host_keys.add(he.name.lower())
                    filled_any = False
                    for h3 in sec.h3_sections:
                        spec = match_host_h3_spec(h3.title)
                        if spec is None:
                            continue
                        slot_label, prefix = spec
                        shots = collect_paged_shots(he.dir_path, prefix)
                        if not shots:
                            _classify_unfilled_slot(f"主机 {he.name} / {slot_label}", h3)
                            continue
                        filled_any = True
                        report.filled_slots += 1
                        report.inserted_images += len(shots)
                        if len(shots) > 1:
                            report.multipage_details.append(
                                f"主机 {he.name} / {slot_label} ({len(shots)} 页)"
                            )
                        if not dry_run:
                            _, rids = _insert_pictures_into_section(doc, h3, shots, max_height_cm)
                            all_removed_rids |= rids
                    if filled_any and he.name not in report.filled_hosts:
                        report.filled_hosts.append(he.name)
                else:
                    for h3 in sec.h3_sections:
                        spec = match_host_h3_spec(h3.title)
                        if spec is not None:
                            _classify_unfilled_slot(f"{sec.title} / {spec[0]}", h3)

        # 4. 统计截图目录中存在、但 Word 文档未匹配到的新增设备（🔵）
        for cl in shot_index.clusters:
            if cl.shot_dir is not None and id(cl) not in used_cluster_ids:
                # 仅当该群集目录里确实存在至少 1 张群集核心截图时提示
                has_cl_png = any(
                    collect_paged_shots(cl.shot_dir / rel.split("/")[0], rel.split("/")[1])
                    for _, rel, _ in CLUSTER_SECTION_SPECS
                )
                if has_cl_png:
                    report.extra_clusters.append(cl.name)

        for key, he in shot_index.hosts.items():
            if key not in used_host_keys:
                report.extra_hosts.append(he.name)

        # 5. 保存新 Word 及同目录 .txt 核对清单
        if not dry_run:
            _safe_drop_unused_rids(doc, all_removed_rids)
            saved_out = _safe_save_docx(
                doc,
                out_path,
                allow_overwrite=allow_overwrite_output,
                forbidden_src=None if allow_overwrite_output else doc_path,
            )
            report.output_path = saved_out
            checklist_path = saved_out.with_name(f"{saved_out.stem}_填图核对清单.txt")
            checklist_path.write_text(format_fill_checklist(report), encoding="utf-8")
            report.checklist_path = checklist_path

    return report


# ==================== 7. 独立 CLI 入口 ====================

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="通用客户 Word 巡检报告洗模板与 VMware 自动填图工具")
    ap.add_argument("--init-template", metavar="SRC_DOC",
                    help="将历史客户报告（.doc/.docx）一键洗成标准 .docx 模板（清空旧图并插入红字占位符）")
    ap.add_argument("--clear-results", action="store_true",
                    help="配合 --init-template 使用：同时将“检查结果：...”清空为“检查结果：【待核对】”")
    ap.add_argument("--doc", help="客户 Word 模板或历史报告路径（.docx / .doc）")
    ap.add_argument("--shots", action="append", default=[],
                    help="截图目录路径（可重复传多次以合并多个 vCenter 截图目录）")
    ap.add_argument("--out", help="输出 .docx 路径（绝不覆盖源文件）")
    ap.add_argument("--max-height-cm", type=float, default=17.5,
                    help="单张截图最大高度（厘米，默认 17.5）")
    ap.add_argument("--dry-run", action="store_true", help="仅检查匹配情况并打印核对清单，不写文件")
    args = ap.parse_args(argv)

    if args.init_template:
        src = Path(args.init_template)
        out = Path(args.out) if args.out else src.with_name(f"模板_{src.stem}.docx")
        rep = init_word_template(src, out, clear_results=args.clear_results)
        print("================ Word 模板清洗完成 ================")
        print(f"原始报告  ：{rep.source_path.resolve()}")
        print(f"标准模板  ：{rep.output_path.resolve()}")
        print(f"已清除旧图：{rep.removed_images} 张")
        print(f"VMware位  ：{rep.vmware_placeholders} 处（已标红 {PLACEHOLDER_VMWARE}）")
        print(f"手工贴图位：{rep.manual_placeholders} 处（已标红 {PLACEHOLDER_MANUAL}）")
        if args.clear_results:
            print(f"清空结论行：{rep.cleared_results} 处（已标红 {PLACEHOLDER_RESULT}）")
        print(f"识别群集节：{len(rep.detected_clusters)} 个 | 识别主机节：{len(rep.detected_hosts)} 台")
        print("===================================================")
        return 0

    if not args.doc or not args.shots:
        ap.error("填图模式需同时提供 --doc 和至少一个 --shots（或使用 --init-template 清洗模板）。")

    src = Path(args.doc)
    out = Path(args.out) if args.out else src.with_name(f"{src.stem}_已填图.docx")
    rep = fill_word_report(
        src,
        [Path(s) for s in args.shots],
        out,
        max_height_cm=args.max_height_cm,
        dry_run=args.dry_run,
    )
    print(format_fill_checklist(rep))
    if rep.checklist_path:
        print(f"核对清单已保存：{rep.checklist_path.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
