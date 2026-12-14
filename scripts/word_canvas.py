#!/usr/bin/env python3
"""
Reusable Word-native academic figure engine (OOXML ungrouped editable shapes).
Zero <wpg:wgp> groups, zero empty <wps:txbx>, explicit <a:noAutofit/>, exact mm positioning,
built-in journal presets (default: 包装工程), high-level declarative Python layout & auto-routing
primitives (BoxRef, card, stage_group, arrow, ortho_arrow, tree_fork, lollipop_table, auto_caption),
anti-hallucination FigurePlan constraints, 6-point OOXML audit, and 300-dpi PDF/PNG export.
"""
from __future__ import annotations

import argparse
import math
import os
import shutil
import subprocess
import tempfile
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Sequence

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

EMU = 36000  # 1 mm = 36000 EMU
PT_TO_MM = 25.4 / 72.0
MM_TO_PT = 72.0 / 25.4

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

PRESETS: dict[str, dict[str, Any]] = {
    "packaging_engineering": {
        "label": "《包装工程》学术图版预设（默认）",
        "bg": "FFFFFF",
        "ink": "111111",
        "ink_sub": "444444",
        "ink_muted": "666666",
        "border": "222222",
        "border_sub": "666666",
        "border_light": "CCCCCC",
        "accent": "B8322A",        # 朱砂红（克制强调，仅关键转折/核心方法）
        "accent_alt": "243B55",    # 靛蓝（主结构/阶段分区/产物边界）
        "accent_tint": "FFF4F2",   # 极浅朱砂高亮（纯白模式可设为 FFFFFF）
        "header_fill": "EFECE6",   # 浅暖灰顶栏（纯白模式可设为 FFFFFF）
        "panel_fill": "F7F8FA",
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
        "ink_muted": "777777",
        "border": "222222",
        "border_sub": "666666",
        "border_light": "D0D4D9",
        "accent": "1F4E79",        # 深靛蓝
        "accent_alt": "4A6572",
        "accent_tint": "F0F5FA",
        "header_fill": "F2F4F7",
        "panel_fill": "F8FAFC",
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
        "ink_muted": "6E6E6E",
        "border": "222222",
        "border_sub": "666666",
        "border_light": "D9D9D9",
        "accent": "1B4F72",        # Steel Blue
        "accent_alt": "922B21",    # Muted Crimson
        "accent_tint": "EBF5FB",
        "header_fill": "F4F6F7",
        "panel_fill": "F8F9FA",
        "font_zh_title": "Arial",
        "font_zh_body": "Times New Roman",
        "font_en": "Times New Roman",
        "bilingual_caption": False,
    },
}


class PlanConstraintError(ValueError):
    """Raised when a figure plan violates anti-hallucination or academic conciseness rules."""


@dataclass
class FigurePlan:
    """
    Explicit pre-drawing semantic plan to prevent weak-model hallucination (e.g. ungrounded feedback loops)
    and enforce academic figure discipline before coordinates are emitted.
    """
    question: str
    archetype: str
    rationale: str = ""
    source_text: str = ""
    pure_white: bool = True

    def validate(self) -> None:
        if not self.question or len(self.question.strip()) < 4:
            raise PlanConstraintError("FigurePlan.question must clearly state the 1-sentence question answered by the figure.")
        if not self.archetype or not self.archetype.strip():
            raise PlanConstraintError("FigurePlan.archetype must specify the chosen archetype (e.g. 'M7+M10', 'M9', 'P4').")


@dataclass(frozen=True)
class BoxRef:
    """
    Immutable millimeter bounding-box handle returned by high-level shape builders.
    Eliminates manual center/edge coordinate arithmetic when connecting shapes.
    """
    x: float
    y: float
    w: float
    h: float
    name: str = "Box"

    @property
    def x2(self) -> float:
        return self.x + self.w

    @property
    def y2(self) -> float:
        return self.y + self.h

    @property
    def cx(self) -> float:
        return self.x + self.w / 2.0

    @property
    def cy(self) -> float:
        return self.y + self.h / 2.0

    @property
    def top(self) -> tuple[float, float]:
        return (self.cx, self.y)

    @property
    def bottom(self) -> tuple[float, float]:
        return (self.cx, self.y2)

    @property
    def left(self) -> tuple[float, float]:
        return (self.x, self.cy)

    @property
    def right(self) -> tuple[float, float]:
        return (self.x2, self.cy)

    @property
    def center(self) -> tuple[float, float]:
        return (self.cx, self.cy)

    def top_at(self, frac: float = 0.5, dx: float = 0.0) -> tuple[float, float]:
        return (self.x + self.w * frac + dx, self.y)

    def bottom_at(self, frac: float = 0.5, dx: float = 0.0) -> tuple[float, float]:
        return (self.x + self.w * frac + dx, self.y2)

    def left_at(self, frac: float = 0.5, dy: float = 0.0) -> tuple[float, float]:
        return (self.x, self.y + self.h * frac + dy)

    def right_at(self, frac: float = 0.5, dy: float = 0.0) -> tuple[float, float]:
        return (self.x2, self.y + self.h * frac + dy)

    def port(self, side: str, offset: float = 0.0, frac: float = 0.5) -> tuple[float, float]:
        s = side.lower()
        if s in ("top", "t", "n"):
            return self.top_at(frac=frac, dx=offset)
        if s in ("bottom", "bot", "b", "s"):
            return self.bottom_at(frac=frac, dx=offset)
        if s in ("left", "l", "w"):
            return self.left_at(frac=frac, dy=offset)
        if s in ("right", "r", "e"):
            return self.right_at(frac=frac, dy=offset)
        if s in ("center", "c"):
            return (self.cx + offset, self.cy)
        raise ValueError(f"Unknown port side: {side!r}")


@dataclass
class TextSpec:
    """Semantic text line specification (replaces error-prone 7-element positional tuples)."""
    text: str
    role: str = "body"  # "section" | "title" | "badge" | "subtitle" | "body" | "accent" | "small" | "caption"
    size_pt: float | None = None
    bold: bool | None = None
    color: str | None = None
    font: str | None = None
    line_pt: float | None = None
    align: str | None = None


def xml_esc(s: object) -> str:
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def estimate_text_width_mm(text: str, size_pt: float, bold: bool = False) -> float:
    """
    Estimate rendered single-line width in mm for mixed CJK + English/numeric academic labels.
    Calibrated against macOS Heiti SC / Songti SC / Times New Roman in LibreOffice & Word.
    """
    em_mm = size_pt * PT_TO_MM
    units = 0.0
    for ch in text:
        if ch == "\t":
            units += 1.2
        elif ch == " ":
            units += 0.30
        elif "\u2460" <= ch <= "\u24ff" or "\u2776" <= ch <= "\u2793":
            # Circled numbers ①..⑳
            units += 1.02
        else:
            eaw = unicodedata.east_asian_width(ch)
            if eaw in ("W", "F"):
                units += 1.01
            elif ch in "MW@%":
                units += 0.85
            elif ch.isupper():
                units += 0.67
            elif ch.islower() or ch.isdigit():
                units += 0.53
            elif ch in ".,:;!|/'\"`":
                units += 0.28
            elif ch in "()-[]{}":
                units += 0.35
            else:
                units += 0.58
    bold_factor = 1.03 if bold else 1.0
    return units * em_mm * bold_factor


def wrap_text_balanced(text: str, max_width_mm: float, size_pt: float, bold: bool = False) -> list[str]:
    """
    Split a long Chinese/English subtitle cleanly into balanced lines that fit within max_width_mm
    while strictly preventing 1-2 character orphan tails ('孤字折行').
    """
    text = text.strip()
    if not text:
        return []
    if estimate_text_width_mm(text, size_pt, bold) <= max_width_mm:
        return [text]

    # Prefer natural break punctuation if near middle
    n = len(text)
    if estimate_text_width_mm(text, size_pt, bold) <= max_width_mm * 1.92:
        # 2-line balanced split: search near midpoint for punctuation or clean break
        mid = n // 2
        best_idx = mid
        best_score = 1e9
        punct = set("、，,；;：:/· ")
        for idx in range(max(2, mid - 5), min(n - 2, mid + 6)):
            left, right = text[:idx].strip(), text[idx:].strip()
            if len(right) <= 2 or len(left) <= 2:
                continue
            w1 = estimate_text_width_mm(left, size_pt, bold)
            w2 = estimate_text_width_mm(right, size_pt, bold)
            if w1 > max_width_mm or w2 > max_width_mm:
                continue
            penalty = abs(w1 - w2) - (2.2 if text[idx - 1] in punct else 0.0)
            if penalty < best_score:
                best_score = penalty
                best_idx = idx
        left, right = text[:best_idx].strip(), text[best_idx:].strip()
        if estimate_text_width_mm(left, size_pt, bold) <= max_width_mm and estimate_text_width_mm(right, size_pt, bold) <= max_width_mm:
            return [left, right]

    # General greedy split with orphan rebalancing
    lines: list[str] = []
    cur = ""
    for ch in text:
        trial = cur + ch
        if cur and estimate_text_width_mm(trial, size_pt, bold) > max_width_mm:
            lines.append(cur.strip())
            cur = ch
        else:
            cur = trial
    if cur.strip():
        lines.append(cur.strip())

    # Rebalance if last line is a 1-2 char orphan
    if len(lines) >= 2 and len(lines[-1]) <= 2 and len(lines[-2]) >= 5:
        shift = 3 - len(lines[-1])
        moved = lines[-2][-shift:]
        lines[-2] = lines[-2][:-shift]
        lines[-1] = moved + lines[-1]
    return lines


def create_a4_document(margin_cm: float = 1.5) -> Document:
    """
    Create a clean A4 portrait Word document ready for absolute-mm native figures.
    Automatically enables <w:doNotAutoCompressPictures/> so 300-dpi sub-images remain crisp.
    """
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(margin_cm)
    sec.bottom_margin = Cm(margin_cm)
    sec.left_margin = Cm(margin_cm)
    sec.right_margin = Cm(margin_cm)

    # Pitfall #7: Prevent Word from downsampling embedded 300-dpi sub-images on save
    settings_el = doc.settings.element
    if settings_el.find(qn("w:doNotAutoCompressPictures")) is None:
        settings_el.append(
            parse_xml(
                '<w:doNotAutoCompressPictures '
                'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
            )
        )
    doc._canvas_pages = {}  # type: ignore[attr-defined]
    return doc


class WordPageCanvas:
    """Single-page absolute-mm native Word figure builder (zero groups, zero empty txbx)."""

    PAGE_W_MM = 210.0
    PAGE_H_MM = 297.0
    CONTENT_X_MIN = 15.0
    CONTENT_X_MAX = 195.0
    CONTENT_W_MM = 180.0

    def __init__(
        self,
        doc: Document,
        base_id: int = 10000,
        preset: str = "packaging_engineering",
        new_page: bool = False,
        pure_white: bool = False,
    ):
        if new_page:
            doc.add_page_break()
        self.doc = doc
        if not hasattr(doc, "_canvas_pages"):
            doc._canvas_pages = {}  # type: ignore[attr-defined]
        self.page_number = len(doc._canvas_pages) + 1  # type: ignore[attr-defined]

        base_theme = dict(PRESETS[preset])
        if pure_white:
            base_theme["header_fill"] = "FFFFFF"
            base_theme["accent_tint"] = "FFFFFF"
            base_theme["panel_fill"] = "FFFFFF"
        self.preset_name = preset
        self.pure_white = pure_white
        self.theme = base_theme
        self.plan: FigurePlan | None = None

        self.p_host = doc.add_paragraph()
        self.p_host.paragraph_format.space_before = Pt(0)
        self.p_host.paragraph_format.space_after = Pt(0)
        # Lock host paragraph to exact 1pt height so auto_caption offset is 100% deterministic
        self.p_host.paragraph_format.line_spacing = Pt(1)
        self.r_host = self.p_host.add_run()
        self.uid = base_id + (self.page_number - 1) * 2000
        self.z = self.uid

        self.scene: list[dict[str, Any]] = []
        doc._canvas_pages[self.page_number] = {  # type: ignore[attr-defined]
            "preset": preset,
            "pure_white": pure_white,
            "plan": None,
            "scene": self.scene,
            "caption_added": False,
        }

    def _next(self) -> tuple[int, int]:
        self.uid += 1
        self.z += 1
        return self.uid, self.z

    @property
    def max_y(self) -> float:
        """Maximum bottom Y coordinate (mm from page top) among all elements drawn on this page."""
        ys = [
            el["y"] + el["h"]
            for el in self.scene
            if el["kind"] in ("shape", "pic", "line")
        ]
        return max(ys) if ys else 25.0

    @property
    def min_y(self) -> float:
        ys = [
            el["y"]
            for el in self.scene
            if el["kind"] in ("shape", "pic", "line")
        ]
        return min(ys) if ys else 15.0

    # ------------------------------------------------------------------
    # Semantic Planning & Typography Helpers
    # ------------------------------------------------------------------
    def declare_plan(
        self,
        question: str,
        archetype: str,
        rationale: str = "",
        source_text: str = "",
    ) -> FigurePlan:
        """
        Register the semantic figure plan before drawing.
        Enforces anti-hallucination verification on feedback back-arrows.
        """
        plan = FigurePlan(
            question=question.strip(),
            archetype=archetype.strip(),
            rationale=rationale.strip(),
            source_text=source_text.strip(),
            pure_white=self.pure_white,
        )
        plan.validate()
        self.plan = plan
        self.doc._canvas_pages[self.page_number]["plan"] = plan  # type: ignore[attr-defined]
        return plan

    def t(
        self,
        text: str,
        role: str = "body",
        size_pt: float | None = None,
        bold: bool | None = None,
        color: str | None = None,
        font: str | None = None,
        line_pt: float | None = None,
        align: str | None = None,
    ) -> tuple:
        """
        Build a standardized text line tuple from a semantic role using the active journal preset.
        Roles: 'section' | 'badge' | 'title' | 'accent_title' | 'subtitle' | 'body' | 'small' | 'tag'
        """
        th = self.theme
        role_defaults: dict[str, tuple[float, bool, str, str, float]] = {
            "section": (9.0, True, th["accent_alt"], th["font_zh_title"], 11.5),
            "badge": (8.5, True, th["accent_alt"], th["font_zh_title"], 10.6),
            "title": (8.2, True, th["ink"], th["font_zh_title"], 10.5),
            "primary_title": (8.2, True, th["accent_alt"], th["font_zh_title"], 10.5),
            "accent_title": (8.5, True, th["accent"], th["font_zh_title"], 10.8),
            "subtitle": (7.2, False, th["ink_sub"], th["font_zh_body"], 9.4),
            "body": (7.4, False, th["ink"], th["font_zh_body"], 9.6),
            "small": (6.4, False, th["ink_sub"], th["font_zh_body"], 8.2),
            "tag": (6.8, True, th["accent_alt"], th["font_zh_title"], 8.6),
        }
        d_pt, d_bold, d_col, d_font, d_lpt = role_defaults.get(role, role_defaults["body"])
        f_pt = size_pt if size_pt is not None else d_pt
        f_bold = bold if bold is not None else d_bold
        f_col = (color.lstrip("#") if color else d_col)
        f_font = font if font is not None else d_font
        f_lpt = line_pt if line_pt is not None else (f_pt * 1.28 if size_pt is not None else d_lpt)
        if align is not None:
            return (text, f_pt, f_bold, f_col, f_font, f_lpt, align)
        return (text, f_pt, f_bold, f_col, f_font, f_lpt)

    def _normalize_lines(self, lines: Sequence[tuple | TextSpec | str] | None) -> list[tuple] | None:
        if not lines:
            return None
        norm: list[tuple] = []
        for idx, item in enumerate(lines):
            if isinstance(item, TextSpec):
                norm.append(
                    self.t(
                        item.text,
                        role=item.role,
                        size_pt=item.size_pt,
                        bold=item.bold,
                        color=item.color,
                        font=item.font,
                        line_pt=item.line_pt,
                        align=item.align,
                    )
                )
            elif isinstance(item, str):
                role = "title" if idx == 0 else "subtitle"
                norm.append(self.t(item, role=role))
            else:
                norm.append(tuple(item))
        return norm

    # ------------------------------------------------------------------
    # Layer 0: Low-Level Ungrouped OOXML Primitives (100% Word Editable)
    # ------------------------------------------------------------------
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
        lines: Sequence[tuple | TextSpec | str] | None = None,
        valign: str = "ctr",
        align: str = "center",
        behind: str = "0",
        l_ins: int = 0,
        r_ins: int = 0,
        t_ins: int = 1500,
        b_ins: int = 1500,
        semantic_role: str = "card",
    ) -> BoxRef:
        """
        Draw an independent editable Word shape at exact page coordinates (mm).
        lines item format: (text, size_pt, bold, hex_color, east_asia_font[, line_pt[, jc]])
        or TextSpec / plain str. Pass lines=None for pure containers/shapes (strictly omits <wps:txbx>).
        Returns a BoxRef(x, y, w, h, name) for anchor-based routing.
        """
        norm_lines = self._normalize_lines(lines)
        clean_fill = fill.lstrip("#") if isinstance(fill, str) else fill
        clean_stroke = stroke.lstrip("#") if isinstance(stroke, str) else stroke

        sid, z = self._next()
        xe, ye = int(round(x * EMU)), int(round(y * EMU))
        we, he = max(1, int(round(w * EMU))), max(1, int(round(h * EMU)))
        av_xml = f'<a:avLst><a:gd name="adj" fmla="val {adj}"/></a:avLst>' if adj is not None else "<a:avLst/>"
        fill_xml = "<a:noFill/>" if clean_fill is None else f'<a:solidFill><a:srgbClr val="{clean_fill}"/></a:solidFill>'
        if clean_stroke is None or stroke_pt <= 0:
            ln_xml = "<a:ln><a:noFill/></a:ln>"
        else:
            w_ln = int(round(stroke_pt * 12700))
            dash_xml = f'<a:prstDash val="{dash}"/>' if dash else ""
            ln_xml = f'<a:ln w="{w_ln}"><a:solidFill><a:srgbClr val="{clean_stroke}"/></a:solidFill>{dash_xml}</a:ln>'

        logical_paras: list[dict[str, Any]] = []
        if norm_lines:
            p_xmls = []
            en_font = self.theme["font_en"]
            for item in norm_lines:
                txt, pt_val, bold, col, efont = item[:5]
                col = str(col).lstrip("#")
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
                logical_paras.append(
                    {
                        "text": str(txt),
                        "size_pt": float(pt_val),
                        "bold": bool(bold),
                        "line_pt": float(l_pt),
                        "est_w_mm": round(estimate_text_width_mm(str(txt), float(pt_val), bool(bold)), 2),
                    }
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

        self.scene.append(
            {
                "kind": "shape",
                "id": sid,
                "name": name,
                "prst": prst,
                "x": float(x),
                "y": float(y),
                "w": float(w),
                "h": float(h),
                "fill": clean_fill,
                "stroke": clean_stroke,
                "stroke_pt": float(stroke_pt),
                "behind": str(behind),
                "role": semantic_role,
                "paragraphs": logical_paras,
            }
        )
        return BoxRef(float(x), float(y), float(w), float(h), name=name)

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
        semantic_role: str = "connector",
        allow_free_end: bool = False,
    ) -> None:
        """Draw a native Word line/arrow with strictly NO <wps:txbx> (prevents macOS Word stub collapse)."""
        clean_stroke = stroke.lstrip("#")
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
            f'<a:ln w="{w_ln}"><a:solidFill><a:srgbClr val="{clean_stroke}"/></a:solidFill>{dash_xml}{head_xml}{tail_xml}</a:ln>'
            f'</wps:spPr>'
            f'<wps:bodyPr anchor="ctr" wrap="square" lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></wps:bodyPr>'
            f'</wps:wsp></a:graphicData></a:graphic>'
            f'</wp:anchor></w:drawing>'
        )
        self.r_host._r.append(parse_xml(xml))

        self.scene.append(
            {
                "kind": "line",
                "id": sid,
                "name": name,
                "x": min(float(x1), float(x2)),
                "y": min(float(y1), float(y2)),
                "w": abs(float(x2) - float(x1)),
                "h": abs(float(y2) - float(y1)),
                "x1": float(x1),
                "y1": float(y1),
                "x2": float(x2),
                "y2": float(y2),
                "stroke": clean_stroke,
                "stroke_pt": float(stroke_pt),
                "dash": dash,
                "head": head,
                "tail": tail,
                "behind": str(behind),
                "role": semantic_role,
                "allow_free_end": allow_free_end,
            }
        )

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
    ) -> BoxRef:
        """Place an independent picture at exact page coordinates (mm) with optional crisp border."""
        img_path = Path(img_path)
        if not img_path.is_file():
            raise FileNotFoundError(f"Missing image: {img_path}")
        clean_border = border_col.lstrip("#") if isinstance(border_col, str) else border_col
        sid, z = self._next()
        tmp_run = self.p_host.add_run()
        tmp_run.add_picture(str(img_path), width=Mm(w), height=Mm(h))
        inline_el = tmp_run._r.find(".//" + qn("wp:inline"))
        graphic_el = inline_el.find(qn("a:graphic"))
        if clean_border and border_pt > 0:
            sp_pr = graphic_el.find(".//" + qn("pic:spPr"))
            if sp_pr is not None:
                sp_pr.append(
                    parse_xml(
                        f'<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                        f'w="{int(round(border_pt * 12700))}">'
                        f'<a:solidFill><a:srgbClr val="{clean_border}"/></a:solidFill></a:ln>'
                    )
                )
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

        self.scene.append(
            {
                "kind": "pic",
                "id": sid,
                "name": name,
                "x": float(x),
                "y": float(y),
                "w": float(w),
                "h": float(h),
                "border": clean_border,
                "role": "picture",
            }
        )
        return BoxRef(float(x), float(y), float(w), float(h), name=name)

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
        fill: str = "FFFFFF",
        stroke: str = "222222",
        stroke_pt: float = 0.85,
        title_pt: float = 8.0,
        img_border_col: str | None = "555555",
        img_border_pt: float = 0.5,
    ) -> BoxRef:
        """Render a clean '上文下图' card as an ungrouped outer frame + top title + bottom picture."""
        outer = self.shape(
            x,
            y,
            w,
            h,
            name=f"{name}_框",
            fill=fill,
            stroke=stroke,
            stroke_pt=stroke_pt,
            lines=None,
            behind="1",
            semantic_role="container",
        )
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
            semantic_role="card_child_text",
        )
        ix = x + (w - img_w) / 2.0
        iy = y + title_h + 1.6
        self.pic(img_path, ix, iy, img_w, img_h, name=f"{name}_图", border_col=img_border_col, border_pt=img_border_pt)
        return outer

    def caption(self, space_before_pt: float, zh_line: str, en_line: str | None = None) -> None:
        """
        Add centered bottom figure caption obeying journal font/spacing conventions.
        NOTE: Prefer `auto_caption(zh_line, en_line)` so `space_before_pt` is computed automatically
        from `self.max_y` without manual mm-to-pt conversion!
        """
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
        self.doc._canvas_pages[self.page_number]["caption_added"] = True  # type: ignore[attr-defined]

    def auto_caption(self, zh_line: str, en_line: str | None = None, gap_mm: float = 6.5) -> float:
        """
        Automatically place the bottom figure caption `gap_mm` below the lowest drawn object on this page.
        Prevents the classic floating-anchor bug where captions collide with top shapes or overflow to page 2.
        Returns the computed `space_before_pt`.
        """
        top_margin_mm = float(self.doc.sections[0].top_margin) / float(EMU)
        target_y_mm = self.max_y + gap_mm
        # p_host sits at top_margin_mm and has exact 1pt (0.353mm) height
        offset_mm = max(2.0, target_y_mm - top_margin_mm - 0.35)
        space_before_pt = round(offset_mm * MM_TO_PT, 1)
        self.caption(space_before_pt, zh_line=zh_line, en_line=en_line)
        return space_before_pt

    # ------------------------------------------------------------------
    # Layer 1: High-Level Layout Solvers, Cards, Containers & Connectors
    # (Eliminates coordinate arithmetic for DeepSeek / non-visual models)
    # ------------------------------------------------------------------
    def row_slots(
        self,
        cols: int,
        gap: float = 8.0,
        x: float = 15.0,
        total_w: float = 180.0,
        ratios: Sequence[float] | None = None,
    ) -> list[tuple[float, float]]:
        """
        Divide a horizontal span `[x, x + total_w]` into `cols` exact `(slot_x, slot_w)` pairs.
        Supports equal columns or custom proportional `ratios` (e.g. `ratios=[35, 65]`).
        """
        if cols <= 0:
            raise ValueError("cols must be >= 1")
        usable_w = total_w - gap * (cols - 1)
        if usable_w <= 0:
            raise ValueError(f"Gap {gap}mm too wide for {cols} cols in {total_w}mm")
        if ratios is not None:
            if len(ratios) != cols:
                raise ValueError(f"Expected {cols} ratios, got {len(ratios)}")
            s = float(sum(ratios))
            widths = [usable_w * (float(r) / s) for r in ratios]
        else:
            widths = [usable_w / cols] * cols
        slots: list[tuple[float, float]] = []
        cur_x = float(x)
        for w_i in widths:
            slots.append((round(cur_x, 2), round(w_i, 2)))
            cur_x += w_i + gap
        return slots

    def col_slots(
        self,
        rows: int,
        row_h: float,
        gap: float = 7.0,
        y: float = 25.0,
    ) -> list[tuple[float, float]]:
        """Generate `rows` vertical `(slot_y, row_h)` pairs starting at `y` with `gap` mm spacing."""
        return [(round(y + i * (row_h + gap), 2), float(row_h)) for i in range(rows)]

    @staticmethod
    def ring_positions(
        cx: float,
        cy: float,
        rx: float,
        ry: float,
        count: int,
        box_w: float,
        box_h: float,
        start_deg: float = -90.0,
        clockwise: bool = True,
    ) -> list[tuple[float, float]]:
        """
        Compute top-left `(x, y)` coordinates for `count` boxes evenly distributed on an ellipse
        around `(cx, cy)` (for M2 / M6 radial & concentric models).
        """
        coords: list[tuple[float, float]] = []
        step = (360.0 / count) * (1.0 if clockwise else -1.0)
        for i in range(count):
            rad = math.radians(start_deg + i * step)
            bx = cx + rx * math.cos(rad) - box_w / 2.0
            by = cy + ry * math.sin(rad) - box_h / 2.0
            coords.append((round(bx, 2), round(by, 2)))
        return coords

    def calc_min_box_width(
        self,
        title: str | None = None,
        subtitles: Sequence[str] | None = None,
        title_pt: float = 8.2,
        sub_pt: float = 7.2,
        pad_x_mm: float = 5.0,
    ) -> float:
        """Compute minimum safe box width (mm) so no line wraps unexpectedly."""
        widths = [16.0]
        if title:
            widths.append(estimate_text_width_mm(title, title_pt, bold=True) + pad_x_mm)
        for sub in (subtitles or []):
            widths.append(estimate_text_width_mm(sub, sub_pt, bold=False) + pad_x_mm)
        return round(max(widths), 1)

    def card(
        self,
        x: float,
        y: float,
        w: float,
        h: float | None = None,
        title: str | None = None,
        subtitles: Sequence[str] | str | None = None,
        variant: str = "default",
        prst: str = "rect",
        adj: int | None = None,
        align: str = "center",
        auto_wrap: bool = True,
        title_pt: float | None = None,
        sub_pt: float | None = None,
        header_bar: bool = False,
        header_h: float = 6.5,
        name: str | None = None,
    ) -> BoxRef:
        """
        High-level academic node card builder with automatic balanced subtitle wrapping & safe height sizing.
        Variants:
          - 'default': pure white card, neutral dark/gray border (standard step node)
          - 'primary': pure white card, indigo/structural border (stage output / database / endpoint)
          - 'accent': pure white (or subtle tint) card, vermilion/accent border & title (key transition)
          - 'muted': pure white card, light gray border (auxiliary input/context)
          - 'ghost': borderless & transparent floating text label (e.g. top source title)
          - 'badge': compact section header pill/box with bold structural title
        """
        th = self.theme
        if isinstance(subtitles, str):
            raw_subs = [s for s in subtitles.split("\n") if s.strip()]
        else:
            raw_subs = [s for s in (subtitles or []) if s and s.strip()]

        variant_map: dict[str, tuple[str | None, str | None, float, str]] = {
            "default": ("FFFFFF", th["border_sub"], 0.75, "title"),
            "solid": ("FFFFFF", th["border"], 0.85, "title"),
            "primary": ("FFFFFF", th["accent_alt"], 0.85, "title"),
            "primary_emphasis": ("FFFFFF", th["accent_alt"], 0.95, "primary_title"),
            "accent": ("FFFFFF", th["accent"], 0.95, "accent_title"),
            "accent_tinted": ("FFFFFF" if self.pure_white else th["accent_tint"], th["accent"], 0.95, "accent_title"),
            "muted": ("FFFFFF", th["border_light"], 0.65, "subtitle"),
            "dashed": ("FFFFFF", th["border_sub"], 0.65, "title"),
            "ghost": (None, None, 0.0, "section"),
            "badge": ("FFFFFF", th["accent_alt"], 1.0, "badge"),
        }
        fill, stroke, stroke_pt, t_role = variant_map.get(variant, variant_map["default"])
        dash = "dash" if variant == "dashed" else None

        t_size = title_pt if title_pt is not None else (8.8 if variant == "ghost" else 8.2)
        s_size = sub_pt if sub_pt is not None else 7.2
        inner_max_w = max(10.0, w - 4.2)

        wrapped_subs: list[str] = []
        for sub in raw_subs:
            if auto_wrap:
                wrapped_subs.extend(wrap_text_balanced(sub, inner_max_w, s_size, bold=False))
            else:
                wrapped_subs.append(sub)

        card_name = name or (title.strip() if title else "Card")

        if header_bar and title:
            # Two-part ungrouped academic mechanism card (outer box + shaded top header bar + body text)
            body_lines = [self.t(s, role="subtitle", size_pt=s_size, align=align) for s in wrapped_subs]
            calc_body_h = max(10.0, len(body_lines) * (s_size * 1.32 * PT_TO_MM) + 4.5)
            final_h = h if h is not None else round(header_h + calc_body_h, 1)
            outer = self.shape(
                x,
                y,
                w,
                final_h,
                name=f"{card_name}_外框",
                prst=prst,
                adj=adj,
                fill="FFFFFF",
                stroke=stroke or th["border"],
                stroke_pt=stroke_pt,
                lines=None,
                behind="1",
                semantic_role="container",
            )
            hdr_fill = "FFFFFF" if self.pure_white else th["header_fill"]
            self.shape(
                x,
                y,
                w,
                header_h,
                name=f"{card_name}_顶栏",
                prst="rect",
                fill=hdr_fill,
                stroke=stroke or th["border"],
                stroke_pt=stroke_pt,
                lines=[self.t(title, role=t_role, size_pt=t_size)],
                semantic_role="card_header",
            )
            if body_lines:
                self.shape(
                    x + 1.2,
                    y + header_h + 0.6,
                    w - 2.4,
                    final_h - header_h - 1.2,
                    name=f"{card_name}_正文",
                    fill=None,
                    stroke=None,
                    lines=body_lines,
                    align=align,
                    semantic_role="card_child_text",
                )
            return outer

        spec_lines: list[tuple] = []
        if title:
            if auto_wrap and estimate_text_width_mm(title, t_size, bold=True) > inner_max_w:
                for tl in wrap_text_balanced(title, inner_max_w, t_size, bold=True):
                    spec_lines.append(self.t(tl, role=t_role, size_pt=t_size, align=align))
            else:
                spec_lines.append(self.t(title, role=t_role, size_pt=t_size, align=align))
        for s in wrapped_subs:
            spec_lines.append(self.t(s, role="subtitle", size_pt=s_size, align=align))

        if h is None:
            total_text_mm = sum((ln[5] if len(ln) > 5 else ln[1] * 1.28) * PT_TO_MM for ln in spec_lines)
            final_h = round(max(10.0, total_text_mm + 5.8), 1)
        else:
            final_h = float(h)

        return self.shape(
            x,
            y,
            w,
            final_h,
            name=card_name,
            prst=prst,
            adj=adj,
            fill=fill,
            stroke=stroke,
            stroke_pt=stroke_pt,
            dash=dash,
            lines=spec_lines if spec_lines else None,
            align=align,
            semantic_role="ghost_label" if variant == "ghost" else ("badge" if variant == "badge" else "card"),
        )

    def stage_group(
        self,
        children: Sequence[BoxRef],
        title: str | None = None,
        style: str = "top_badge",
        pad_x: float = 4.0,
        pad_top: float = 9.0,
        pad_bottom: float = 6.0,
        badge_w: float | None = None,
        badge_h: float = 8.0,
        rail_w: float = 11.0,
        rail_gap: float = 3.0,
        x: float | None = None,
        w: float | None = None,
        stroke_variant: str = "primary",
        dashed: bool = False,
        name: str | None = None,
    ) -> BoxRef:
        """
        Wrap existing child `BoxRef` nodes in an academic ungrouped stage container (`behind="1"`, `fill=None`).
        Styles:
          - 'top_badge': crisp outer rectangle + centered white-filled title badge straddling the top border
                         (exact style of `examples/stages.png`)
          - 'dashed_zone': dashed boundary with compact top-left or centered label (M8 / P3 grouping)
          - 'left_rail': left vertical stage label box aligned to the row height + optional outer frame (M9 / P5)
        Returns the outer container `BoxRef` (for 'top_badge', `.top` points cleanly to the top of the title badge!).
        """
        if not children:
            raise ValueError("stage_group requires at least 1 child BoxRef")
        th = self.theme
        stroke_col = (
            th["accent"]
            if stroke_variant == "accent"
            else (th["border_sub"] if stroke_variant == "muted" else th["accent_alt"])
        )

        min_cx = min(c.x for c in children)
        max_cx = max(c.x2 for c in children)
        min_cy = min(c.y for c in children)
        max_cy = max(c.y2 for c in children)

        gx = x if x is not None else round(min_cx - pad_x, 2)
        gw = w if w is not None else round((max_cx - min_cx) + 2 * pad_x, 2)
        gy = round(min_cy - pad_top, 2)
        gh = round((max_cy - gy) + pad_bottom, 2)
        gname = name or (f"{title}分区" if title else "分区外框")

        if style == "left_rail":
            ry = round(min_cy, 2)
            rh = round(max_cy - min_cy, 2)
            rx = round(gx - rail_w - rail_gap, 2) if x is None else gx
            if title:
                self.card(
                    rx,
                    ry,
                    rail_w,
                    rh,
                    title=title,
                    variant="primary" if stroke_variant == "primary" else "default",
                    name=f"{gname}_侧栏",
                )
            return BoxRef(rx, ry, (max_cx - rx), rh, name=gname)

        dash_val = "dash" if (dashed or style == "dashed_zone") else None
        frame = self.shape(
            gx,
            gy,
            gw,
            gh,
            name=gname,
            fill=None,
            stroke=stroke_col,
            stroke_pt=0.65,
            dash=dash_val,
            lines=None,
            behind="1",
            semantic_role="container",
        )

        if title:
            bw = badge_w if badge_w is not None else max(46.0, estimate_text_width_mm(title, 8.5, bold=True) + 14.0)
            bx = round(gx + (gw - bw) / 2.0, 2)
            by = round(gy - badge_h / 2.0, 2)
            t_role = "accent_title" if stroke_variant == "accent" else "badge"
            self.shape(
                bx,
                by,
                bw,
                badge_h,
                name=title,
                fill="FFFFFF",
                stroke=stroke_col,
                stroke_pt=1.0 if style == "top_badge" else 0.75,
                lines=[self.t(title, role=t_role, size_pt=8.5)],
                semantic_role="stage_badge",
            )
            # Return bounding box whose top touches the top of the straddling badge so arrows into the stage land cleanly
            return BoxRef(gx, by, gw, (gy + gh) - by, name=gname)

        return frame

    def _resolve_stroke_style(self, style: str) -> tuple[str, float, str | None]:
        th = self.theme
        styles: dict[str, tuple[str, float, str | None]] = {
            "default": (th["ink"], 0.85, None),
            "primary": (th["accent_alt"], 0.85, None),
            "accent": (th["accent"], 0.95, None),
            "muted": (th["border_sub"], 0.70, None),
            "dashed": (th["border_sub"], 0.70, "dash"),
            "accent_dashed": (th["accent"], 0.85, "dash"),
            "primary_dashed": (th["accent_alt"], 0.75, "dash"),
        }
        return styles.get(style, styles["primary"])

    def _verify_feedback_evidence(self, is_feedback: bool, evidence: str | None, name: str) -> None:
        if not is_feedback:
            return
        if not evidence or len(evidence.strip()) < 3:
            raise PlanConstraintError(
                f"Feedback/back-arrow {name!r} rejected: `is_feedback=True` requires non-empty `evidence` "
                f"quoting the exact user material that justifies returning/revising an earlier step "
                f"(per model_selection.md: 缺少反馈依据时保持单向)."
            )
        if self.plan and self.plan.source_text:
            # Verify at least a key 3-char phrase from evidence exists in source_text if provided
            ev = evidence.strip()
            src = self.plan.source_text
            tokens = [tok.strip() for tok in ev.replace("，", " ").replace("。", " ").split() if len(tok.strip()) >= 2]
            if tokens and not any(tok in src for tok in tokens):
                raise PlanConstraintError(
                    f"Feedback/back-arrow {name!r} evidence {ev!r} not found in declared FigurePlan.source_text."
                )

    def _place_edge_label(
        self,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        label: str,
        style: str = "primary",
        name: str = "线标",
    ) -> None:
        """Place a non-colliding edge label neatly offset beside/above a connector segment."""
        th = self.theme
        col = th["accent"] if "accent" in style else th["ink_sub"]
        lw = max(14.0, estimate_text_width_mm(label, 6.6, bold=False) + 3.0)
        lh = 4.6
        mx, my = (x1 + x2) / 2.0, (y1 + y2) / 2.0
        if abs(y1 - y2) <= abs(x1 - x2):
            # Horizontal segment: sit cleanly above the line without intersecting it
            lx = mx - lw / 2.0
            ly = my - lh - 0.8
        else:
            # Vertical segment: sit cleanly to the right of the line
            lx = mx + 1.2
            ly = my - lh / 2.0
        self.shape(
            round(lx, 2),
            round(ly, 2),
            round(lw, 2),
            lh,
            name=name,
            fill=None,
            stroke=None,
            lines=[self.t(label, role="small", size_pt=6.6, color=col, align="left" if abs(y1 - y2) > abs(x1 - x2) else "center")],
            t_ins=200,
            b_ins=200,
            semantic_role="edge_label",
        )

    def polyline(
        self,
        points: Sequence[tuple[float, float]],
        style: str = "primary",
        arrow_end: bool = True,
        arrow_start: bool = False,
        name: str = "折线",
        label: str | None = None,
        is_feedback: bool = False,
        evidence: str | None = None,
        allow_free_end: bool = False,
    ) -> None:
        """
        Emit an N-point orthogonal path as independent ungrouped `cv.line()` segments.
        Only the final segment receives `tail="triangle"` (and first receives `head` if `arrow_start=True`).
        """
        self._verify_feedback_evidence(is_feedback, evidence, name)
        cleaned: list[tuple[float, float]] = []
        for pt in points:
            px, py = round(float(pt[0]), 2), round(float(pt[1]), 2)
            if not cleaned or math.hypot(px - cleaned[-1][0], py - cleaned[-1][1]) >= 0.2:
                cleaned.append((px, py))
        if len(cleaned) < 2:
            return
        stroke_col, stroke_pt, dash_val = self._resolve_stroke_style(style)
        n_seg = len(cleaned) - 1
        longest_idx = max(
            range(n_seg),
            key=lambda i: math.hypot(cleaned[i + 1][0] - cleaned[i][0], cleaned[i + 1][1] - cleaned[i][1]),
        )
        for i in range(n_seg):
            p_a, p_b = cleaned[i], cleaned[i + 1]
            head_t = "triangle" if (i == 0 and arrow_start) else None
            tail_t = "triangle" if (i == n_seg - 1 and arrow_end) else None
            self.line(
                p_a[0],
                p_a[1],
                p_b[0],
                p_b[1],
                name=f"{name}_{i + 1}" if n_seg > 1 else name,
                stroke=stroke_col,
                stroke_pt=stroke_pt,
                dash=dash_val,
                head=head_t,
                tail=tail_t,
                semantic_role="connector",
                allow_free_end=allow_free_end if (i in (0, n_seg - 1)) else True,
            )
            if label and i == longest_idx:
                self._place_edge_label(p_a[0], p_a[1], p_b[0], p_b[1], label=label, style=style, name=f"{name}_注")

    def arrow(
        self,
        p1: tuple[float, float],
        p2: tuple[float, float],
        style: str = "primary",
        bidirectional: bool = False,
        arrow_end: bool = True,
        label: str | None = None,
        name: str = "连接箭",
        is_feedback: bool = False,
        evidence: str | None = None,
        allow_free_end: bool = False,
    ) -> None:
        """Draw a straight line/arrow between two `(x, y)` anchor ports."""
        self.polyline(
            [p1, p2],
            style=style,
            arrow_end=arrow_end,
            arrow_start=bidirectional,
            name=name,
            label=label,
            is_feedback=is_feedback,
            evidence=evidence,
            allow_free_end=allow_free_end,
        )

    def ortho_arrow(
        self,
        p1: tuple[float, float],
        p2: tuple[float, float],
        route: str = "auto",
        mid: float | None = None,
        offset: float = 10.0,
        style: str = "primary",
        arrow_end: bool = True,
        label: str | None = None,
        name: str = "正交箭",
        is_feedback: bool = False,
        evidence: str | None = None,
    ) -> None:
        """
        Draw a 2- or 3-segment strictly orthogonal connector between `p1` and `p2`.
        Routes:
          - 'auto': straight if aligned; else 'Z_V' (vertical-horizontal-vertical) or 'Z_H'
          - 'VH': (x1, y1) -> (x1, y2) -> (x2, y2)
          - 'HV': (x1, y1) -> (x2, y1) -> (x2, y2)
          - 'Z_V': (x1, y1) -> (x1, mid_y) -> (x2, mid_y) -> (x2, y2)
          - 'Z_H': (x1, y1) -> (mid_x, y1) -> (mid_x, y2) -> (x2, y2)
          - 'U_TOP' / 'U_BOTTOM' / 'U_LEFT' / 'U_RIGHT': 3-segment U-turn bypass or feedback loop
        """
        x1, y1 = float(p1[0]), float(p1[1])
        x2, y2 = float(p2[0]), float(p2[1])
        r = route.upper()
        if r == "AUTO":
            if abs(x1 - x2) < 0.2 or abs(y1 - y2) < 0.2:
                pts = [(x1, y1), (x2, y2)]
            elif abs(y2 - y1) >= abs(x2 - x1):
                my = mid if mid is not None else (y1 + y2) / 2.0
                pts = [(x1, y1), (x1, my), (x2, my), (x2, y2)]
            else:
                mx = mid if mid is not None else (x1 + x2) / 2.0
                pts = [(x1, y1), (mx, y1), (mx, y2), (x2, y2)]
        elif r == "VH":
            pts = [(x1, y1), (x1, y2), (x2, y2)]
        elif r == "HV":
            pts = [(x1, y1), (x2, y1), (x2, y2)]
        elif r == "Z_V":
            my = mid if mid is not None else (y1 + y2) / 2.0
            pts = [(x1, y1), (x1, my), (x2, my), (x2, y2)]
        elif r == "Z_H":
            mx = mid if mid is not None else (x1 + x2) / 2.0
            pts = [(x1, y1), (mx, y1), (mx, y2), (x2, y2)]
        elif r == "U_TOP":
            yb = mid if mid is not None else min(y1, y2) - offset
            pts = [(x1, y1), (x1, yb), (x2, yb), (x2, y2)]
        elif r == "U_BOTTOM":
            yb = mid if mid is not None else max(y1, y2) + offset
            pts = [(x1, y1), (x1, yb), (x2, yb), (x2, y2)]
        elif r == "U_LEFT":
            xb = mid if mid is not None else min(x1, x2) - offset
            pts = [(x1, y1), (xb, y1), (xb, y2), (x2, y2)]
        elif r == "U_RIGHT":
            xb = mid if mid is not None else max(x1, x2) + offset
            pts = [(x1, y1), (xb, y1), (xb, y2), (x2, y2)]
        else:
            raise ValueError(f"Unknown ortho_arrow route: {route!r}")

        self.polyline(
            pts,
            style=style,
            arrow_end=arrow_end,
            name=name,
            label=label,
            is_feedback=is_feedback,
            evidence=evidence,
        )

    def tree_fork(
        self,
        parent_port: tuple[float, float],
        child_ports: Sequence[tuple[float, float]],
        direction: str = "down",
        bus_pos: float | None = None,
        style: str = "primary",
        arrow_tips: bool = True,
        name: str = "分支树",
    ) -> None:
        """
        Draw a shared-stem 1-to-N orthogonal fork (never duplicates trunk segments!).
        - Set `arrow_tips=True` for directed flow/outputs (M10 / stages.png bottom applications).
        - Set `arrow_tips=False` for pure taxonomic / indicator hierarchy decomposition (M9 / P1).
        """
        if not child_ports:
            return
        stroke_col, stroke_pt, dash_val = self._resolve_stroke_style(style)
        px, py = float(parent_port[0]), float(parent_port[1])
        tail_t = "triangle" if arrow_tips else None

        if direction.lower() in ("down", "up", "v", "vertical"):
            cy_first = float(child_ports[0][1])
            by = bus_pos if bus_pos is not None else round((py + cy_first) / 2.0, 2)
            # 1. Parent vertical stem to bus
            self.line(px, py, px, by, name=f"{name}_主干", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, allow_free_end=True)
            # 2. Horizontal bus spanning all children + parent x
            xs = [px] + [float(cp[0]) for cp in child_ports]
            self.line(
                min(xs),
                by,
                max(xs),
                by,
                name=f"{name}_横梁",
                stroke=stroke_col,
                stroke_pt=stroke_pt,
                dash=dash_val,
                allow_free_end=True,
            )
            # 3. Drop lines to each child
            for idx, (cx_i, cy_i) in enumerate(child_ports, 1):
                self.line(
                    float(cx_i),
                    by,
                    float(cx_i),
                    float(cy_i),
                    name=f"{name}_支{idx}",
                    stroke=stroke_col,
                    stroke_pt=stroke_pt,
                    dash=dash_val,
                    tail=tail_t,
                    allow_free_end=not arrow_tips,
                )
        else:
            cx_first = float(child_ports[0][0])
            bx = bus_pos if bus_pos is not None else round((px + cx_first) / 2.0, 2)
            self.line(px, py, bx, py, name=f"{name}_主干", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, allow_free_end=True)
            ys = [py] + [float(cp[1]) for cp in child_ports]
            self.line(
                bx,
                min(ys),
                bx,
                max(ys),
                name=f"{name}_纵梁",
                stroke=stroke_col,
                stroke_pt=stroke_pt,
                dash=dash_val,
                allow_free_end=True,
            )
            for idx, (cx_i, cy_i) in enumerate(child_ports, 1):
                self.line(
                    bx,
                    float(cy_i),
                    float(cx_i),
                    float(cy_i),
                    name=f"{name}_支{idx}",
                    stroke=stroke_col,
                    stroke_pt=stroke_pt,
                    dash=dash_val,
                    tail=tail_t,
                    allow_free_end=not arrow_tips,
                )

    def tree_merge(
        self,
        source_ports: Sequence[tuple[float, float]],
        target_port: tuple[float, float],
        direction: str = "down",
        bus_pos: float | None = None,
        style: str = "primary",
        arrow_tip: bool = True,
        name: str = "汇合树",
    ) -> None:
        """Draw a symmetric N-to-1 shared-bus convergence into `target_port`."""
        if not source_ports:
            return
        stroke_col, stroke_pt, dash_val = self._resolve_stroke_style(style)
        tx, ty = float(target_port[0]), float(target_port[1])
        tail_t = "triangle" if arrow_tip else None

        if direction.lower() in ("down", "up", "v", "vertical"):
            sy_first = float(source_ports[0][1])
            by = bus_pos if bus_pos is not None else round((sy_first + ty) / 2.0, 2)
            for idx, (sx_i, sy_i) in enumerate(source_ports, 1):
                self.line(float(sx_i), float(sy_i), float(sx_i), by, name=f"{name}_源{idx}", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, allow_free_end=True)
            xs = [tx] + [float(sp[0]) for sp in source_ports]
            self.line(min(xs), by, max(xs), by, name=f"{name}_横梁", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, allow_free_end=True)
            self.line(tx, by, tx, ty, name=f"{name}_汇入", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, tail=tail_t, allow_free_end=True)
        else:
            sx_first = float(source_ports[0][0])
            bx = bus_pos if bus_pos is not None else round((sx_first + tx) / 2.0, 2)
            for idx, (sx_i, sy_i) in enumerate(source_ports, 1):
                self.line(float(sx_i), float(sy_i), bx, float(sy_i), name=f"{name}_源{idx}", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, allow_free_end=True)
            ys = [ty] + [float(sp[1]) for sp in source_ports]
            self.line(bx, min(ys), bx, max(ys), name=f"{name}_纵梁", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, allow_free_end=True)
            self.line(bx, ty, tx, ty, name=f"{name}_汇入", stroke=stroke_col, stroke_pt=stroke_pt, dash=dash_val, tail=tail_t, allow_free_end=True)

    # ------------------------------------------------------------------
    # Layer 2: Specialized Academic Blueprint Builders (P1 / P4)
    # ------------------------------------------------------------------
    def lollipop_table(
        self,
        x: float,
        y: float,
        w: float,
        methods: Sequence[str],
        metrics: Sequence[dict[str, Any]],
        highlight_row: int | None = None,
        method_col_w: float = 42.0,
        header_h: float = 10.5,
        row_h: float = 8.5,
        dot_d: float = 2.6,
        name: str = "三线表点图",
    ) -> BoxRef:
        """
        Render P4 Blueprint: Academic Three-Line Table fused with 100% pure-vector Lollipop Dot Plots.
        Guarantees numeric value labels ALWAYS sit cleanly to the right of each dot (zero stem-through-text!).

        `metrics` item dict keys:
          - 'title': str (e.g. '结构保真度 SSIM ↑')
          - 'values': list[float] (same length as `methods`)
          - 'min': float (optional axis min)
          - 'max': float (optional axis max)
          - 'fmt': str (default '{:.2f}')
        """
        if not methods or not metrics:
            raise ValueError("lollipop_table requires non-empty methods and metrics")
        th = self.theme
        n_rows = len(methods)
        n_panels = len(metrics)
        total_h = header_h + n_rows * row_h + 2.0

        # Highlight row background (behind all lines/dots)
        if highlight_row is not None and 0 <= highlight_row < n_rows:
            hy = y + header_h + highlight_row * row_h + 0.5
            h_fill = "F4F6F9" if self.pure_white else th["accent_tint"]
            self.shape(
                x,
                hy,
                w,
                row_h,
                name=f"{name}_高亮行底",
                fill=h_fill,
                stroke=None,
                stroke_pt=0,
                lines=None,
                behind="1",
                semantic_role="container",
            )

        # Three-line table horizontal rules (top 1.4pt, mid 0.75pt, bottom 1.4pt)
        self.line(x, y, x + w, y, name=f"{name}_顶粗线", stroke=th["ink"], stroke_pt=1.4, allow_free_end=True)
        self.line(x, y + header_h, x + w, y + header_h, name=f"{name}_表头细线", stroke=th["ink"], stroke_pt=0.75, allow_free_end=True)
        self.line(x, y + total_h, x + w, y + total_h, name=f"{name}_底粗线", stroke=th["ink"], stroke_pt=1.4, allow_free_end=True)

        # Left column: Method header + method names
        self.shape(
            x + 1.0,
            y + 1.0,
            method_col_w - 2.0,
            header_h - 2.0,
            name=f"{name}_方法表头",
            fill=None,
            stroke=None,
            lines=[self.t("对比方法 / 模型", role="title", size_pt=7.6, align="left")],
            align="left",
            semantic_role="table_cell",
        )
        for r_idx, m_name in enumerate(methods):
            ry = y + header_h + r_idx * row_h + 0.5
            is_hi = (r_idx == highlight_row)
            col = th["accent"] if is_hi else th["ink"]
            self.shape(
                x + 1.0,
                ry + 0.6,
                method_col_w - 2.0,
                row_h - 1.2,
                name=f"{name}_方法_{r_idx + 1}",
                fill=None,
                stroke=None,
                lines=[self.t(m_name, role="title" if is_hi else "body", size_pt=7.2, bold=is_hi, color=col, align="left")],
                align="left",
                semantic_role="table_cell",
            )

        # Right panels: Lollipop plots
        panels_x = x + method_col_w + 2.0
        panels_w = w - method_col_w - 3.0
        panel_gap = 5.0
        p_slots = self.row_slots(cols=n_panels, gap=panel_gap, x=panels_x, total_w=panels_w)
        val_label_w = 13.5  # Reserved right margin >= 12mm so value label never touches guide stem

        for p_idx, (m_spec, (px, pw)) in enumerate(zip(metrics, p_slots), 1):
            vals = [float(v) for v in m_spec["values"]]
            if len(vals) != n_rows:
                raise ValueError(f"Metric {m_spec.get('title')!r} has {len(vals)} values, expected {n_rows}")
            vmin = float(m_spec.get("min", min(0.0, min(vals))))
            vmax = float(m_spec.get("max", max(vals) * 1.08 if max(vals) > 0 else 1.0))
            span = max(1e-6, vmax - vmin)
            fmt = str(m_spec.get("fmt", "{:.2f}"))

            # Metric column header
            self.shape(
                px,
                y + 1.0,
                pw,
                header_h - 2.0,
                name=f"{name}_指标头_{p_idx}",
                fill=None,
                stroke=None,
                lines=[self.t(str(m_spec["title"]), role="title", size_pt=7.4)],
                semantic_role="table_cell",
            )

            track_x0 = px + 1.5
            track_w = max(12.0, pw - val_label_w - 2.5)
            # Subtle vertical baseline & grid ticks (0%, 50%, 100%)
            for frac in (0.0, 0.5, 1.0):
                gx = round(track_x0 + track_w * frac, 2)
                self.line(
                    gx,
                    y + header_h + 0.8,
                    gx,
                    y + total_h - 0.8,
                    name=f"{name}_网格_{p_idx}_{int(frac * 100)}",
                    stroke=th["border_light"],
                    stroke_pt=0.45 if frac > 0 else 0.65,
                    dash="dot" if frac > 0 else None,
                    behind="1",
                    allow_free_end=True,
                )

            for r_idx, val in enumerate(vals):
                ry_mid = round(y + header_h + r_idx * row_h + 0.5 + row_h / 2.0, 2)
                norm = max(0.0, min(1.0, (val - vmin) / span))
                dot_cx = round(track_x0 + track_w * norm, 2)
                is_hi = (r_idx == highlight_row)
                d_col = th["accent"] if is_hi else th["accent_alt"]

                # Stem stops cleanly at left edge of dot (never crosses dot or right label!)
                stem_end = max(track_x0, dot_cx - dot_d / 2.0)
                if stem_end - track_x0 >= 0.4:
                    self.line(
                        track_x0,
                        ry_mid,
                        stem_end,
                        ry_mid,
                        name=f"{name}_杆_{p_idx}_{r_idx + 1}",
                        stroke=d_col,
                        stroke_pt=1.05 if is_hi else 0.8,
                        allow_free_end=True,
                    )

                # Vector dot (ellipse)
                self.shape(
                    round(dot_cx - dot_d / 2.0, 2),
                    round(ry_mid - dot_d / 2.0, 2),
                    dot_d,
                    dot_d,
                    name=f"{name}_点_{p_idx}_{r_idx + 1}",
                    prst="ellipse",
                    fill=d_col,
                    stroke=d_col,
                    stroke_pt=0.5,
                    lines=None,
                    semantic_role="marker",
                )

                # Value label strictly to the right of dot
                lbl_txt = fmt.format(val)
                self.shape(
                    round(dot_cx + dot_d / 2.0 + 1.0, 2),
                    round(ry_mid - 2.3, 2),
                    val_label_w - 1.0,
                    4.6,
                    name=f"{name}_值_{p_idx}_{r_idx + 1}",
                    fill=None,
                    stroke=None,
                    lines=[self.t(lbl_txt, role="small", size_pt=6.6, bold=is_hi, color=d_col if is_hi else th["ink_sub"], align="left")],
                    align="left",
                    t_ins=100,
                    b_ins=100,
                    semantic_role="value_label",
                )

        return BoxRef(x, y, w, total_h, name=name)

    def color_swatch_row(
        self,
        x: float,
        y: float,
        w: float,
        swatches: Sequence[tuple[str, str]],
        swatch_h: float = 7.0,
        label_h: float = 5.5,
        gap: float = 3.0,
        name: str = "色卡条",
    ) -> BoxRef:
        """Render P1 Blueprint native OOXML `#HEX` color swatch bar (`swatches = [(hex, label), ...]`)."""
        slots = self.row_slots(cols=len(swatches), gap=gap, x=x, total_w=w)
        for idx, ((hx, lbl), (sx, sw)) in enumerate(zip(swatches, slots), 1):
            clean_hx = hx.lstrip("#").upper()
            self.shape(
                sx,
                y,
                sw,
                swatch_h,
                name=f"{name}_色块_{idx}",
                fill=clean_hx,
                stroke=self.theme["border_sub"],
                stroke_pt=0.55,
                lines=None,
                semantic_role="swatch",
            )
            self.shape(
                sx,
                y + swatch_h + 0.6,
                sw,
                label_h,
                name=f"{name}_色值_{idx}",
                fill=None,
                stroke=None,
                lines=[self.t(f"{lbl} #{clean_hx}" if lbl else f"#{clean_hx}", role="small", size_pt=6.2)],
                t_ins=100,
                b_ins=100,
                semantic_role="table_cell",
            )
        return BoxRef(x, y, w, swatch_h + label_h + 0.6, name=name)


# ----------------------------------------------------------------------
# 6-Point OOXML Anti-Deformation Audit & LibreOffice 300-dpi Exporter
# ----------------------------------------------------------------------
def audit_ooxml(
    docx_path: str | Path,
    pages: list[int] | None = None,
    banned_hex_by_page: dict[int, list[str]] | None = None,
) -> dict[int, dict[str, int]]:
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
    report: dict[int, dict[str, int]] = {}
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
        str(
            Path.home()
            / ".cache/codex-runtimes/codex-primary-runtime/dependencies/native/libreoffice-headless/libreoffice/LibreOfficeDev.app/Contents/MacOS/soffice"
        ),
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


def finalize_document(
    doc: Document,
    docx_path: str | Path,
    out_dir: str | Path | None = None,
    dpi: int = 300,
    expected_pages: int | None = None,
    banned_hex_by_page: dict[int, list[str]] | None = None,
    name_map: dict[int, str] | None = None,
    debug_grid: bool = False,
    strict: bool = True,
) -> dict[str, Any]:
    """
    Atomic end-to-end build & verification gate tailored for both text-only models (DeepSeek) and VLMs:
      1. Saves `docx_path`
      2. Runs 6-point OOXML anti-deformation audit (`audit_ooxml`)
      3. Exports PDF + 300-dpi PNGs via LibreOffice (`export_pdf_and_pngs`)
      4. Runs deterministic Scene-Graph Geometry + PyMuPDF True-Glyph Typography audit (`visual_audit`)
      5. Optionally renders 10mm ruler + red collision box debug PNGs (`debug_grid=True`)
    Raises `FigureAuditError` if `strict=True` and any layout/OOXML/typography error is detected.
    """
    from visual_audit import audit_figure_all, format_audit_report, render_debug_ruler_pngs, FigureAuditError

    docx_p = Path(docx_path).resolve()
    docx_p.parent.mkdir(parents=True, exist_ok=True)
    target_dir = Path(out_dir).resolve() if out_dir else docx_p.parent
    doc.save(str(docx_p))

    ooxml_rep = audit_ooxml(docx_p, banned_hex_by_page=banned_hex_by_page)
    pdf_p, pngs = export_pdf_and_pngs(docx_p, target_dir, dpi=dpi, name_map=name_map)

    exp_pages = expected_pages
    if exp_pages is None and hasattr(doc, "_canvas_pages") and doc._canvas_pages:  # type: ignore[attr-defined]
        exp_pages = len(doc._canvas_pages)  # type: ignore[attr-defined]

    audit_res = audit_figure_all(docx_p, pdf_p, doc=doc, expected_pages=exp_pages)
    debug_pngs: list[Path] = []
    if debug_grid or audit_res["errors"]:
        debug_pngs = render_debug_ruler_pngs(pdf_p, target_dir, audit_res["issues"], dpi=180)

    summary_text = format_audit_report(docx_p, pdf_p, pngs, ooxml_rep, audit_res, debug_pngs)
    print(summary_text)

    if strict and audit_res["errors"]:
        raise FigureAuditError(summary_text)

    return {
        "docx": docx_p,
        "pdf": pdf_p,
        "pngs": pngs,
        "debug_pngs": debug_pngs,
        "ooxml": ooxml_rep,
        "audit": audit_res,
    }


def _run_self_test(out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = create_a4_document()
    cv = WordPageCanvas(doc, base_id=10000, preset="packaging_engineering", new_page=False)
    cv.declare_plan(
        question="如何检验 Word 原生图表引擎的分阶段节点、自动布线与排版审计能力？",
        archetype="M10_StageChain",
        rationale="三步单向检验流程，采用横向三栏卡片与自动图注。",
    )
    slots = cv.row_slots(cols=3, gap=12.0, x=22.0, total_w=166.0)
    b1 = cv.card(slots[0][0], 34.0, slots[0][1], 16.0, title="① 文化基因提取", subtitles="紧裁样本与专色量化", variant="default")
    b2 = cv.card(slots[1][0], 34.0, slots[1][1], 16.0, title="② 分层矢量重绘", subtitles="零群组原生形状定位", variant="accent")
    b3 = cv.card(slots[2][0], 34.0, slots[2][1], 16.0, title="③ 定量核验产出", subtitles="OOXML 与字形碰撞双审", variant="primary")
    cv.stage_group([b1, b2, b3], title="Word 原生学术图表引擎自检", pad_x=6.0, pad_top=10.0, pad_bottom=6.0)
    cv.arrow(b1.right, b2.left, style="accent", name="连接箭1")
    cv.arrow(b2.right, b3.left, style="accent", name="连接箭2")
    cv.auto_caption("图 1  Word 原生可编辑图表引擎自检示例", "Fig. 1 Self-test example of native editable Word figure engine")

    docx_p = out_dir / "word_canvas_selftest.docx"
    finalize_document(doc, docx_p, out_dir, dpi=200, expected_pages=1)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Word-native academic figure engine")
    ap.add_argument("--self-test", type=Path, help="Run end-to-end self-test in given directory")
    args = ap.parse_args()
    if args.self_test:
        _run_self_test(args.self_test)
