#!/usr/bin/env python3
"""
Reusable Word-native academic figure engine (OOXML ungrouped editable shapes).
Zero <wpg:wgp> groups, zero empty <wps:txbx>, explicit <a:noAutofit/>, exact mm positioning,
built-in journal presets (default: 包装工程), 6-point OOXML audit, and 300-dpi PDF/PNG export.
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

EMU = 36000  # 1 mm = 36000 EMU

WP_NS = (
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
)

AUDIT_NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
}

PRESETS: dict[str, dict] = {
    "packaging_engineering": {
        "label": "《包装工程》学术图版预设（默认）",
        "bg": "FFFFFF",
        "ink": "111111",
        "ink_sub": "444444",
        "border": "222222",
        "border_light": "CCCCCC",
        "accent": "B8322A",        # 朱砂红（克制强调）
        "accent_alt": "243B55",    # 靛蓝（次级分类）
        "accent_tint": "FFF4F2",   # 极浅朱砂高亮（纯白模式可设为 FFFFFF）
        "header_fill": "EFECE6",   # 浅暖灰顶栏（纯白模式可设为 FFFFFF）
        "font_zh_title": "Heiti SC",
        "font_zh_body": "Songti SC",
        "font_en": "Times New Roman",
        "bilingual_caption": True,
    },
    "cn_core_minimal": {
        "label": "中文科技/图学核心期刊预设（黑白靛蓝）",
        "bg": "FFFFFF",
        "ink": "111111",
        "ink_sub": "555555",
        "border": "222222",
        "border_light": "D0D4D9",
        "accent": "1F4E79",        # 深靛蓝
        "accent_alt": "4A6572",
        "accent_tint": "F0F5FA",
        "header_fill": "F2F4F7",
        "font_zh_title": "Heiti SC",
        "font_zh_body": "Songti SC",
        "font_en": "Times New Roman",
        "bilingual_caption": True,
    },
    "en_sci_clean": {
        "label": "英文 SCI / IEEE / ACM 极简预设",
        "bg": "FFFFFF",
        "ink": "111111",
        "ink_sub": "4A4A4A",
        "border": "222222",
        "border_light": "D9D9D9",
        "accent": "1B4F72",        # Steel Blue
        "accent_alt": "922B21",    # Muted Crimson
        "accent_tint": "EBF5FB",
        "header_fill": "F4F6F7",
        "font_zh_title": "Arial",
        "font_zh_body": "Times New Roman",
        "font_en": "Times New Roman",
        "bilingual_caption": False,
    },
}


def xml_esc(s: object) -> str:
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def create_a4_document() -> Document:
    """Create a clean A4 portrait Word document ready for absolute-mm native figures."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(1.5)
    sec.right_margin = Cm(1.5)
    return doc


class WordPageCanvas:
    """Single-page absolute-mm native Word figure builder (zero groups, zero empty txbx)."""

    def __init__(self, doc: Document, base_id: int = 10000, preset: str = "packaging_engineering", new_page: bool = False):
        if new_page:
            doc.add_page_break()
        self.doc = doc
        self.theme = PRESETS[preset]
        self.p_host = doc.add_paragraph()
        self.p_host.paragraph_format.space_before = Pt(0)
        self.p_host.paragraph_format.space_after = Pt(0)
        self.r_host = self.p_host.add_run()
        self.uid = base_id
        self.z = base_id

    def _next(self) -> tuple[int, int]:
        self.uid += 1
        self.z += 1
        return self.uid, self.z

    def shape(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        name: str = "Shape",
        prst: str = "rect",
        adj: int | None = None,
        fill: str | None = "FFFFFF",
        stroke: str | None = "222222",
        stroke_pt: float = 0.75,
        dash: str | None = None,
        lines: list[tuple] | None = None,
        valign: str = "ctr",
        align: str = "center",
        behind: str = "0",
        l_ins: int = 0,
        r_ins: int = 0,
        t_ins: int = 1500,
        b_ins: int = 1500,
    ) -> None:
        """
        Draw an independent editable Word shape at exact page coordinates (mm).
        lines item format: (text, size_pt, bold, hex_color, east_asia_font[, line_pt[, jc]])
        Pass lines=None for pure containers/shapes (strictly omits <wps:txbx>).
        """
        sid, z = self._next()
        xe, ye = int(round(x * EMU)), int(round(y * EMU))
        we, he = max(1, int(round(w * EMU))), max(1, int(round(h * EMU)))
        av_xml = f'<a:avLst><a:gd name="adj" fmla="val {adj}"/></a:avLst>' if adj is not None else "<a:avLst/>"
        fill_xml = "<a:noFill/>" if fill is None else f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
        if stroke is None or stroke_pt <= 0:
            ln_xml = "<a:ln><a:noFill/></a:ln>"
        else:
            w_ln = int(round(stroke_pt * 12700))
            dash_xml = f'<a:prstDash val="{dash}"/>' if dash else ""
            ln_xml = f'<a:ln w="{w_ln}"><a:solidFill><a:srgbClr val="{stroke}"/></a:solidFill>{dash_xml}</a:ln>'

        if lines:
            p_xmls = []
            en_font = self.theme["font_en"]
            for item in lines:
                txt, pt_val, bold, col, efont = item[:5]
                l_pt = item[5] if len(item) > 5 else pt_val * 1.26
                jc = item[6] if len(item) > 6 else align
                sz_hp = int(round(pt_val * 2))
                line_tw = int(round(l_pt * 20))
                b_xml = "<w:b/><w:bCs/>" if bold else ""
                p_xmls.append(
                    f'<w:p><w:pPr><w:snapToGrid w:val="0"/>'
                    f'<w:spacing w:before="0" w:after="0" w:line="{line_tw}" w:lineRule="exact"/>'
                    f'<w:jc w:val="{jc}"/></w:pPr>'
                    f'<w:r><w:rPr><w:rFonts w:ascii="{en_font}" w:hAnsi="{en_font}" w:eastAsia="{efont}"/>'
                    f'{b_xml}<w:color w:val="{col}"/><w:sz w:val="{sz_hp}"/><w:szCs w:val="{sz_hp}"/></w:rPr>'
                    f'<w:t xml:space="preserve">{xml_esc(txt)}</w:t></w:r></w:p>'
                )
            txbx_xml = f'<wps:txbx><w:txbxContent>{"".join(p_xmls)}</w:txbxContent></wps:txbx>'
        else:
            txbx_xml = ""

        body_xml = (
            f'<wps:bodyPr rot="0" vert="horz" wrap="square" '
            f'lIns="{l_ins}" rIns="{r_ins}" tIns="{t_ins}" bIns="{b_ins}" anchor="{valign}" anchorCtr="0">'
            f'<a:noAutofit/></wps:bodyPr>'
        )

        xml = (
            f'<w:drawing {WP_NS}>'
            f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
            f'relativeHeight="{z}" behindDoc="{behind}" locked="0" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page"><wp:posOffset>{xe}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{ye}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{we}" cy="{he}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:wrapNone/>'
            f'<wp:docPr id="{sid}" name="{xml_esc(name)}"/>'
            f'<wp:cNvGraphicFramePr/>'
            f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f'<wps:wsp><wps:cNvPr id="{sid}" name="{xml_esc(name)}"/><wps:cNvSpPr/>'
            f'<wps:spPr>'
            f'<a:xfrm flipH="0" flipV="0" rot="0"><a:off x="0" y="0"/><a:ext cx="{we}" cy="{he}"/></a:xfrm>'
            f'<a:prstGeom prst="{prst}">{av_xml}</a:prstGeom>'
            f'{fill_xml}{ln_xml}'
            f'</wps:spPr>'
            f'{txbx_xml}{body_xml}'
            f'</wps:wsp></a:graphicData></a:graphic>'
            f'</wp:anchor></w:drawing>'
        )
        self.r_host._r.append(parse_xml(xml))

    def line(
        self,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        name: str = "Line",
        stroke: str = "222222",
        stroke_pt: float = 0.85,
        dash: str | None = None,
        head: str | None = None,
        tail: str | None = None,
        behind: str = "0",
    ) -> None:
        """Draw a native Word line/arrow with strictly NO <wps:txbx> (prevents macOS Word stub collapse)."""
        sid, z = self._next()
        x1e, y1e = int(round(x1 * EMU)), int(round(y1 * EMU))
        x2e, y2e = int(round(x2 * EMU)), int(round(y2 * EMU))
        ox, oy = min(x1e, x2e), min(y1e, y2e)
        cx, cy = abs(x2e - x1e), abs(y2e - y1e)
        flip_h = "1" if x2e < x1e else "0"
        flip_v = "1" if y2e < y1e else "0"
        w_ln = int(round(stroke_pt * 12700))
        dash_xml = f'<a:prstDash val="{dash}"/>' if dash else ""
        head_xml = f'<a:headEnd type="{head}" w="med" len="med"/>' if head else ""
        tail_xml = f'<a:tailEnd type="{tail}" w="med" len="med"/>' if tail else ""

        xml = (
            f'<w:drawing {WP_NS}>'
            f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
            f'relativeHeight="{z}" behindDoc="{behind}" locked="0" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page"><wp:posOffset>{ox}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{oy}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:wrapNone/>'
            f'<wp:docPr id="{sid}" name="{xml_esc(name)}"/>'
            f'<wp:cNvGraphicFramePr/>'
            f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f'<wps:wsp><wps:cNvPr id="{sid}" name="{xml_esc(name)}"/><wps:cNvSpPr/>'
            f'<wps:spPr>'
            f'<a:xfrm flipH="{flip_h}" flipV="{flip_v}" rot="0"><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            f'<a:noFill/>'
            f'<a:ln w="{w_ln}"><a:solidFill><a:srgbClr val="{stroke}"/></a:solidFill>{dash_xml}{head_xml}{tail_xml}</a:ln>'
            f'</wps:spPr>'
            f'<wps:bodyPr anchor="ctr" wrap="square" lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></wps:bodyPr>'
            f'</wps:wsp></a:graphicData></a:graphic>'
            f'</wp:anchor></w:drawing>'
        )
        self.r_host._r.append(parse_xml(xml))

    def pic(
        self,
        img_path: str | Path,
        x: float,
        y: float,
        w: float,
        h: float,
        name: str = "Pic",
        border_col: str | None = "333333",
        border_pt: float = 0.6,
    ) -> None:
        """Place an independent picture at exact page coordinates (mm) with optional crisp border."""
        img_path = Path(img_path)
        if not img_path.is_file():
            raise FileNotFoundError(f"Missing image: {img_path}")
        sid, z = self._next()
        tmp_run = self.p_host.add_run()
        tmp_run.add_picture(str(img_path), width=Mm(w), height=Mm(h))
        inline_el = tmp_run._r.find(".//" + qn("wp:inline"))
        graphic_el = inline_el.find(qn("a:graphic"))
        if border_col and border_pt > 0:
            sp_pr = graphic_el.find(".//" + qn("pic:spPr"))
            if sp_pr is not None:
                sp_pr.append(parse_xml(
                    f'<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    f'w="{int(round(border_pt * 12700))}">'
                    f'<a:solidFill><a:srgbClr val="{border_col}"/></a:solidFill></a:ln>'
                ))
        xe, ye = int(round(x * EMU)), int(round(y * EMU))
        we, he = int(round(w * EMU)), int(round(h * EMU))
        anchor_xml = (
            f'<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            f'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
            f'relativeHeight="{z}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page"><wp:posOffset>{xe}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{ye}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{we}" cy="{he}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:wrapNone/>'
            f'<wp:docPr id="{sid}" name="{xml_esc(name)}"/>'
            f'<wp:cNvGraphicFramePr/>'
            f'</wp:anchor></w:drawing>'
        )
        draw_wrap = parse_xml(anchor_xml)
        draw_wrap.find(qn("wp:anchor")).append(graphic_el)
        self.p_host._p.remove(tmp_run._r)
        self.r_host._r.append(draw_wrap)

    def text_above_image_box(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        title: str,
        img_path: str | Path,
        img_w: float,
        img_h: float,
        name: str = "TextImageBox",
        fill: str = "EDEDED",
        stroke: str = "222222",
        stroke_pt: float = 0.85,
        title_pt: float = 8.0,
        img_border_col: str | None = "555555",
        img_border_pt: float = 0.5,
    ) -> None:
        """Render a clean '上文下图' card as an ungrouped outer frame + top title + bottom picture."""
        self.shape(x, y, w, h, name=f"{name}_框", fill=fill, stroke=stroke, stroke_pt=stroke_pt, lines=None, behind="1")
        title_h = max(5.5, h - img_h - 4.0)
        self.shape(
            x + 1.0,
            y + 1.2,
            w - 2.0,
            title_h,
            name=f"{name}_文",
            fill=None,
            stroke=None,
            lines=[(title, title_pt, True, self.theme["ink"], self.theme["font_zh_title"], title_pt * 1.25)],
        )
        ix = x + (w - img_w) / 2.0
        iy = y + title_h + 1.6
        self.pic(img_path, ix, iy, img_w, img_h, name=f"{name}_图", border_col=img_border_col, border_pt=img_border_pt)

    def caption(self, space_before_pt: float, zh_line: str, en_line: str | None = None) -> None:
        """Add centered bottom figure caption obeying journal font/spacing conventions."""
        p_cap = self.doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(space_before_pt)
        p_cap.paragraph_format.space_after = Pt(0)
        p_cap.paragraph_format.line_spacing = 1.25
        if self.theme["bilingual_caption"]:
            rc1 = p_cap.add_run(zh_line + ("\n" if en_line else ""))
            rc1.font.size = Pt(8.5)
            rc1.font.name = self.theme["font_en"]
            rc1._element.rPr.rFonts.set(qn("w:eastAsia"), self.theme["font_zh_body"])
            if en_line:
                rc2 = p_cap.add_run(en_line)
                rc2.font.size = Pt(8.0)
                rc2.font.name = self.theme["font_en"]
        else:
            rc = p_cap.add_run(en_line or zh_line)
            rc.font.size = Pt(8.5)
            rc.font.name = self.theme["font_en"]


def audit_ooxml(
    docx_path: str | Path,
    pages: list[int] | None = None,
    banned_hex_by_page: dict[int, list[str]] | None = None,
) -> dict[int, dict]:
    """
    Run the 6-point macOS Word OOXML anti-deformation audit on specified 1-based pages (default: all pages).
    Raises AssertionError if any rule is violated.
    """
    docx_path = Path(docx_path)
    with zipfile.ZipFile(docx_path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find("w:body", AUDIT_NS)
    ch = list(body)
    brks = [
        i
        for i, el in enumerate(ch)
        if el.tag.endswith("}p")
        and any(b.get(f"{{{AUDIT_NS['w']}}}type") == "page" for b in el.findall(".//w:br", AUDIT_NS))
    ]
    ranges: list[tuple[int, int]] = []
    start = 0
    for b in brks:
        ranges.append((start, b))
        start = b + 1
    ranges.append((start, len(ch)))

    target_pages = pages if pages is not None else list(range(1, len(ranges) + 1))
    report: dict[int, dict] = {}
    for p_num in target_pages:
        a, b = ranges[p_num - 1]
        p_els = ch[a:b]
        anchors = [x for el in p_els for x in el.findall(".//wp:anchor", AUDIT_NS)]
        wpg_cnt = sum(len(el.findall(".//wpg:wgp", AUDIT_NS)) for el in p_els)
        pic_cnt = sum(len(el.findall(".//pic:pic", AUDIT_NS)) for el in p_els)
        empty_txbx = missing_no_autofit = extent_mismatch = line_with_txbx = 0
        for anc in anchors:
            ext = anc.find("wp:extent", AUDIT_NS)
            wsp = anc.find(".//wps:wsp", AUDIT_NS)
            if wsp is None:
                continue
            sp_ext = wsp.find(".//a:xfrm/a:ext", AUDIT_NS)
            if ext is not None and sp_ext is not None:
                if ext.get("cx") != sp_ext.get("cx") or ext.get("cy") != sp_ext.get("cy"):
                    extent_mismatch += 1
            prst_el = wsp.find(".//a:prstGeom", AUDIT_NS)
            prst = prst_el.get("prst") if prst_el is not None else ""
            txbx = wsp.find("wps:txbx", AUDIT_NS)
            body_pr = wsp.find("wps:bodyPr", AUDIT_NS)
            if body_pr is None or body_pr.find("a:noAutofit", AUDIT_NS) is None:
                missing_no_autofit += 1
            if txbx is not None:
                txt = "".join(t.text or "" for t in txbx.findall(".//w:t", AUDIT_NS)).strip()
                if not txt:
                    empty_txbx += 1
                if prst in ("line", "rightArrow", "leftArrow", "straightConnector1", "triangle"):
                    line_with_txbx += 1
        stats = {
            "anchors": len(anchors),
            "pics": pic_cnt,
            "wpg": wpg_cnt,
            "empty_txbx": empty_txbx,
            "line_txbx": line_with_txbx,
            "no_autofit_miss": missing_no_autofit,
            "ext_mismatch": extent_mismatch,
        }
        assert wpg_cnt == 0, f"Page {p_num}: found {wpg_cnt} <wpg:wgp> groups"
        assert empty_txbx == 0, f"Page {p_num}: found {empty_txbx} empty <wps:txbx>"
        assert line_with_txbx == 0, f"Page {p_num}: found {line_with_txbx} lines with <wps:txbx>"
        assert missing_no_autofit == 0, f"Page {p_num}: {missing_no_autofit} shapes missing <a:noAutofit/>"
        assert extent_mismatch == 0, f"Page {p_num}: {extent_mismatch} extent mismatches"

        if banned_hex_by_page and p_num in banned_hex_by_page:
            p_xml = "".join(ET.tostring(el, encoding="unicode") for el in p_els).upper()
            for hx in banned_hex_by_page[p_num]:
                assert hx.upper() not in p_xml, f"Page {p_num}: contains banned color #{hx}"
        report[p_num] = stats
    return report


def find_soffice() -> str:
    candidates = [
        os.environ.get("SOFFICE_BIN"),
        shutil.which("soffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        str(Path.home() / ".cache/codex-runtimes/codex-primary-runtime/dependencies/bin/override/soffice"),
    ]
    for c in candidates:
        if c and Path(c).exists():
            return c
    raise RuntimeError("LibreOffice soffice not found. Install LibreOffice or set SOFFICE_BIN.")


def export_pdf_and_pngs(
    docx_path: str | Path,
    out_dir: str | Path | None = None,
    dpi: int = 300,
    name_map: dict[int, str] | None = None,
) -> tuple[Path, list[Path]]:
    """Convert .docx to PDF via LibreOffice (with macOS fonts) and render 300-dpi local PNGs."""
    import fitz

    docx_path = Path(docx_path).resolve()
    target_dir = Path(out_dir).resolve() if out_dir else docx_path.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    soffice = find_soffice()

    with tempfile.TemporaryDirectory(prefix="word_canvas_pdf_") as tmp:
        tmp_p = Path(tmp)
        fc = tmp_p / "fonts.conf"
        fc.write_text(
            "<fontconfig><dir>/Library/Fonts</dir><dir>/System/Library/Fonts</dir>"
            f"<dir>/System/Library/Fonts/Supplemental</dir><cachedir>{tmp_p}</cachedir></fontconfig>"
        )
        profile = tmp_p / "lo_profile"
        profile.mkdir()
        env = dict(os.environ, FONTCONFIG_FILE=str(fc))
        subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile.as_uri()}",
                "--headless",
                "--norestore",
                "--convert-to",
                "pdf",
                "--outdir",
                str(target_dir),
                str(docx_path),
            ],
            check=True,
            env=env,
            capture_output=True,
            text=True,
        )

    pdf_path = target_dir / docx_path.with_suffix(".pdf").name
    pdoc = fitz.open(str(pdf_path))
    pngs: list[Path] = []
    for idx in range(len(pdoc)):
        fname = (name_map or {}).get(idx + 1, f"{docx_path.stem}_p{idx + 1}.png")
        out_png = target_dir / fname
        pdoc[idx].get_pixmap(dpi=dpi).save(str(out_png))
        pngs.append(out_png)
    return pdf_path, pngs


def _run_self_test(out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = create_a4_document()
    cv = WordPageCanvas(doc, base_id=10000, preset="packaging_engineering", new_page=False)
    t = cv.theme
    cv.shape(20, 20, 170, 32, name="外框", fill=None, stroke=t["border"], stroke_pt=0.85, lines=None, behind="1")
    cv.shape(20, 20, 170, 7, name="顶栏", fill=t["header_fill"], stroke=t["border"], stroke_pt=0.8,
             lines=[("Word 原生手工质感学术图表引擎自检（《包装工程》预设）", 8.5, True, t["ink"], t["font_zh_title"], 10.5)])
    cv.shape(28, 32, 42, 14, name="节点1", fill="FFFFFF", stroke=t["border"], stroke_pt=0.75,
             lines=[("① 文化基因提取", 8.0, True, t["ink"], t["font_zh_title"], 10.0)])
    cv.line(71, 39, 83, 39, name="连接箭1", stroke=t["accent"], stroke_pt=1.05, tail="triangle")
    cv.shape(84, 32, 42, 14, name="节点2", fill="FFFFFF", stroke=t["accent"], stroke_pt=0.85,
             lines=[("② 分层矢量重绘", 8.0, True, t["accent"], t["font_zh_title"], 10.0)])
    cv.line(127, 39, 139, 39, name="连接箭2", stroke=t["accent"], stroke_pt=1.05, tail="triangle")
    cv.shape(140, 32, 42, 14, name="节点3", fill="FFFFFF", stroke=t["border"], stroke_pt=0.75,
             lines=[("③ 定量核验产出", 8.0, True, t["ink"], t["font_zh_title"], 10.0)])
    cv.caption(165, "图 1  Word 原生可编辑图表引擎自检示例", "Fig.1 Self-test example of native editable Word figure engine")

    docx_p = out_dir / "word_canvas_selftest.docx"
    doc.save(str(docx_p))
    rep = audit_ooxml(docx_p)
    print("OOXML AUDIT PASSED:", rep)
    pdf_p, pngs = export_pdf_and_pngs(docx_p, out_dir, dpi=200)
    print("EXPORTED:", pdf_p, pngs)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Word-native academic figure engine")
    ap.add_argument("--self-test", type=Path, help="Run end-to-end self-test in given directory")
    args = ap.parse_args()
    if args.self_test:
        _run_self_test(args.self_test)
