#!/usr/bin/env python3
"""
Deterministic Scene-Graph Geometry & PyMuPDF True-Glyph Typography Auditor.
Acts as deterministic "compiler eyes" for non-visual / text-only coding models (e.g., DeepSeek),
catching orphan character wraps (孤字折行), text overflow/clipping, line-through-text collisions,
box overlaps, crooked or dangling arrows, caption collisions, and page overflows with exact
millimeter-level fix instructions. Zero extra dependencies beyond python-docx and PyMuPDF (fitz).
"""
from __future__ import annotations

import math
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from word_canvas import AUDIT_NS, EMU, PT_TO_MM, estimate_text_width_mm


class FigureAuditError(AssertionError):
    """Raised when deterministic layout, geometry, or PDF typography checks fail."""


@dataclass
class AuditIssue:
    page: int
    severity: str  # "ERROR" | "WARN"
    code: str
    message: str
    fix: str
    bbox_mm: tuple[float, float, float, float] | None = None


def _strip_punct_and_space(s: str) -> str:
    out = []
    for ch in s:
        if ch.isspace():
            continue
        cat = unicodedata.category(ch)
        if cat.startswith("P"):
            continue
        out.append(ch)
    return "".join(out)


def _count_cjk_chars(s: str) -> int:
    cnt = 0
    for ch in _strip_punct_and_space(s):
        if unicodedata.east_asian_width(ch) in ("W", "F"):
            cnt += 1
    return cnt


def _segments_intersect(
    ax1: float, ay1: float, ax2: float, ay2: float,
    bx1: float, by1: float, bx2: float, by2: float,
) -> bool:
    def ccw(px: float, py: float, qx: float, qy: float, rx: float, ry: float) -> float:
        return (qy - py) * (rx - px) - (qx - px) * (ry - py)

    def on_seg(px: float, py: float, qx: float, qy: float, rx: float, ry: float) -> bool:
        return (
            min(px, rx) - 1e-6 <= qx <= max(px, rx) + 1e-6
            and min(py, ry) - 1e-6 <= qy <= max(py, ry) + 1e-6
        )

    d1 = ccw(ax1, ay1, ax2, ay2, bx1, by1)
    d2 = ccw(ax1, ay1, ax2, ay2, bx2, by2)
    d3 = ccw(bx1, by1, bx2, by2, ax1, ay1)
    d4 = ccw(bx1, by1, bx2, by2, ax2, ay2)

    if ((d1 > 0 and d2 < 0) or (d1 < 0 and d2 > 0)) and ((d3 > 0 and d4 < 0) or (d3 < 0 and d4 > 0)):
        return True
    if abs(d1) <= 1e-6 and on_seg(ax1, ay1, bx1, by1, ax2, ay2):
        return True
    if abs(d2) <= 1e-6 and on_seg(ax1, ay1, bx2, by2, ax2, ay2):
        return True
    if abs(d3) <= 1e-6 and on_seg(bx1, by1, ax1, ay1, bx2, by2):
        return True
    if abs(d4) <= 1e-6 and on_seg(bx1, by1, ax2, ay2, bx2, by2):
        return True
    return False


def _segment_intersects_rect(
    x1: float, y1: float, x2: float, y2: float,
    rx0: float, ry0: float, rx1: float, ry1: float,
) -> bool:
    """Return True if segment (x1,y1)-(x2,y2) passes inside or across rectangle [rx0, ry0, rx1, ry1]."""
    if rx1 <= rx0 or ry1 <= ry0:
        return False
    if max(x1, x2) < rx0 or min(x1, x2) > rx1 or max(y1, y2) < ry0 or min(y1, y2) > ry1:
        return False
    if (rx0 <= x1 <= rx1 and ry0 <= y1 <= ry1) or (rx0 <= x2 <= rx1 and ry0 <= y2 <= ry1):
        return True
    edges = [
        (rx0, ry0, rx1, ry0),
        (rx1, ry0, rx1, ry1),
        (rx1, ry1, rx0, ry1),
        (rx0, ry1, rx0, ry0),
    ]
    return any(_segments_intersect(x1, y1, x2, y2, ex1, ey1, ex2, ey2) for ex1, ey1, ex2, ey2 in edges)


def _point_to_rect_border_dist(px: float, py: float, rx0: float, ry0: float, rx1: float, ry1: float) -> tuple[float, bool]:
    """
    Return `(distance_to_nearest_border_mm, is_strictly_inside)`.
    """
    inside = (rx0 < px < rx1) and (ry0 < py < ry1)
    if inside:
        dist = min(px - rx0, rx1 - px, py - ry0, ry1 - py)
        return (dist, True)
    dx = max(rx0 - px, 0.0, px - rx1)
    dy = max(ry0 - py, 0.0, py - ry1)
    return (math.hypot(dx, dy), False)


def extract_scene_from_docx(docx_path: str | Path, doc: Any | None = None) -> dict[int, list[dict[str, Any]]]:
    """
    Parse every page's ungrouped OOXML shapes, lines, and pictures directly from `word/document.xml`,
    enriching with in-memory `doc._canvas_pages` semantic roles when available.
    """
    live_meta: dict[int, dict[int, dict[str, Any]]] = {}
    if doc is not None and hasattr(doc, "_canvas_pages"):
        for p_num, p_info in doc._canvas_pages.items():
            live_meta[p_num] = {int(el["id"]): el for el in p_info.get("scene", []) if "id" in el}

    with zipfile.ZipFile(Path(docx_path)) as zf:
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

    pages_scene: dict[int, list[dict[str, Any]]] = {}
    for p_num, (a, b) in enumerate(ranges, 1):
        p_els = ch[a:b]
        anchors = [x for el in p_els for x in el.findall(".//wp:anchor", AUDIT_NS)]
        items: list[dict[str, Any]] = []
        p_live = live_meta.get(p_num, {})

        for anc in anchors:
            doc_pr = anc.find("wp:docPr", AUDIT_NS)
            sid = int(doc_pr.get("id", "0")) if doc_pr is not None else 0
            name = doc_pr.get("name", f"Obj_{sid}") if doc_pr is not None else f"Obj_{sid}"
            behind = anc.get("behindDoc", "0")
            pos_h = anc.find("wp:positionH/wp:posOffset", AUDIT_NS)
            pos_v = anc.find("wp:positionV/wp:posOffset", AUDIT_NS)
            ext = anc.find("wp:extent", AUDIT_NS)
            if pos_h is None or pos_v is None or ext is None:
                continue
            x = int(pos_h.text or "0") / float(EMU)
            y = int(pos_v.text or "0") / float(EMU)
            w = int(ext.get("cx", "0")) / float(EMU)
            h = int(ext.get("cy", "0")) / float(EMU)
            live_el = p_live.get(sid, {})

            pic_el = anc.find(".//pic:pic", AUDIT_NS)
            if pic_el is not None:
                items.append(
                    {
                        "kind": "pic",
                        "id": sid,
                        "name": name,
                        "x": x,
                        "y": y,
                        "w": w,
                        "h": h,
                        "behind": behind,
                        "role": live_el.get("role", "picture"),
                    }
                )
                continue

            wsp = anc.find(".//wps:wsp", AUDIT_NS)
            if wsp is None:
                continue
            prst_el = wsp.find(".//a:prstGeom", AUDIT_NS)
            prst = prst_el.get("prst", "rect") if prst_el is not None else "rect"
            xfrm = wsp.find(".//a:xfrm", AUDIT_NS)
            fh = xfrm.get("flipH", "0") if xfrm is not None else "0"
            fv = xfrm.get("flipV", "0") if xfrm is not None else "0"

            sfill = wsp.find("./wps:spPr/a:solidFill/a:srgbClr", AUDIT_NS)
            fill = sfill.get("val", "").upper() if sfill is not None else None
            ln_el = wsp.find("./wps:spPr/a:ln", AUDIT_NS)
            ln_clr = ln_el.find("./a:solidFill/a:srgbClr", AUDIT_NS) if ln_el is not None else None
            stroke = ln_clr.get("val", "").upper() if ln_clr is not None else None
            dash_el = ln_el.find("./a:prstDash", AUDIT_NS) if ln_el is not None else None
            dash = dash_el.get("val") if dash_el is not None else None

            if prst == "line":
                x1, x2 = (x + w, x) if fh == "1" else (x, x + w)
                y1, y2 = (y + h, y) if fv == "1" else (y, y + h)
                head_el = ln_el.find("./a:headEnd", AUDIT_NS) if ln_el is not None else None
                tail_el = ln_el.find("./a:tailEnd", AUDIT_NS) if ln_el is not None else None
                head = head_el.get("type") if head_el is not None else None
                tail = tail_el.get("type") if tail_el is not None else None
                items.append(
                    {
                        "kind": "line",
                        "id": sid,
                        "name": name,
                        "x": x,
                        "y": y,
                        "w": w,
                        "h": h,
                        "x1": x1,
                        "y1": y1,
                        "x2": x2,
                        "y2": y2,
                        "stroke": stroke,
                        "dash": dash,
                        "head": head,
                        "tail": tail,
                        "behind": behind,
                        "role": live_el.get("role", "connector"),
                        "allow_free_end": live_el.get("allow_free_end", False),
                    }
                )
            else:
                paras: list[dict[str, Any]] = []
                for p_node in wsp.findall("./wps:txbx/w:txbxContent/w:p", AUDIT_NS):
                    txt = "".join(t.text or "" for t in p_node.findall(".//w:t", AUDIT_NS))
                    sz_el = p_node.find(".//w:rPr/w:sz", AUDIT_NS)
                    sz_pt = (int(sz_el.get(f"{{{AUDIT_NS['w']}}}val", "16")) / 2.0) if sz_el is not None else 8.0
                    b_el = p_node.find(".//w:rPr/w:b", AUDIT_NS)
                    paras.append({"text": txt, "size_pt": sz_pt, "bold": b_el is not None})

                default_role = "card"
                if behind == "1" and not paras:
                    default_role = "container"
                elif prst == "ellipse" and w <= 4.5 and h <= 4.5 and not paras:
                    default_role = "marker"
                elif fill is None and stroke is None and paras:
                    default_role = "borderless_text"

                items.append(
                    {
                        "kind": "shape",
                        "id": sid,
                        "name": name,
                        "prst": prst,
                        "x": x,
                        "y": y,
                        "w": w,
                        "h": h,
                        "fill": fill,
                        "stroke": stroke,
                        "dash": dash,
                        "behind": behind,
                        "role": live_el.get("role", default_role),
                        "paragraphs": paras,
                    }
                )
        pages_scene[p_num] = items
    return pages_scene


def audit_scene_geometry(pages_scene: dict[int, list[dict[str, Any]]]) -> list[AuditIssue]:
    """Run deterministic 2D millimeter geometric checks on all pages."""
    issues: list[AuditIssue] = []

    for p_num, items in pages_scene.items():
        boxes = [el for el in items if el["kind"] in ("shape", "pic")]
        lines = [el for el in items if el["kind"] == "line"]

        # 1. Canvas bounds & margin discipline
        for el in items:
            x0, y0, x1, y1 = el["x"], el["y"], el["x"] + el["w"], el["y"] + el["h"]
            if x0 < 8.0 or x1 > 202.0 or y0 < 8.0 or y1 > 286.0:
                issues.append(
                    AuditIssue(
                        page=p_num,
                        severity="ERROR",
                        code="OUT_OF_BOUNDS",
                        message=f"Element '{el['name']}' [{x0:.1f}..{x1:.1f}, {y0:.1f}..{y1:.1f}]mm exceeds safe A4 printable area.",
                        fix="Keep X within [15, 195]mm (180mm content width) and Y within [15, 265]mm.",
                        bbox_mm=(x0, y0, x1, y1),
                    )
                )
            elif x0 < 13.0 or x1 > 197.0:
                issues.append(
                    AuditIssue(
                        page=p_num,
                        severity="WARN",
                        code="MARGIN_TIGHT",
                        message=f"Element '{el['name']}' X=[{x0:.1f}..{x1:.1f}]mm is outside recommended [15..195]mm journal margin.",
                        fix="Use cv.row_slots(x=15.0, total_w=180.0, ...) to stay within 180mm column width.",
                        bbox_mm=(x0, y0, x1, y1),
                    )
                )

        # 2. Unintended Box-Box overlaps (excluding behind="1" containers and internal composite children)
        fg_boxes = [
            b
            for b in boxes
            if b.get("behind") != "1"
            and b.get("role") not in ("container", "marker", "card_child_text")
        ]
        for i in range(len(fg_boxes)):
            a = fg_boxes[i]
            for j in range(i + 1, len(fg_boxes)):
                b = fg_boxes[j]
                # Skip borderless labels unless both have visible borders/fills or overlap heavily
                if a.get("fill") is None and a.get("stroke") is None and b.get("fill") is None and b.get("stroke") is None:
                    continue
                ix0, iy0 = max(a["x"], b["x"]), max(a["y"], b["y"])
                ix1, iy1 = min(a["x"] + a["w"], b["x"] + b["w"]), min(a["y"] + a["h"], b["y"] + b["h"])
                if ix1 - ix0 > 0.8 and iy1 - iy0 > 0.8:
                    issues.append(
                        AuditIssue(
                            page=p_num,
                            severity="ERROR",
                            code="BOX_OVERLAP",
                            message=(
                                f"Box '{a['name']}' [{a['x']:.1f}..{a['x']+a['w']:.1f}, {a['y']:.1f}..{a['y']+a['h']:.1f}] "
                                f"overlaps '{b['name']}' [{b['x']:.1f}..{b['x']+b['w']:.1f}, {b['y']:.1f}..{b['y']+b['h']:.1f}] "
                                f"by {ix1-ix0:.1f}x{iy1-iy0:.1f}mm."
                            ),
                            fix="Adjust X/Y coordinates or wrap outer grouping frames with behind='1' and fill=None (or use cv.stage_group).",
                            bbox_mm=(ix0, iy0, ix1, iy1),
                        )
                    )

        # 3. Line checks: crookedness, piercing unrelated opaque boxes, and dangling arrow tips
        opaque_cards = [
            b
            for b in boxes
            if b.get("behind") != "1"
            and b.get("role") not in ("container", "marker", "borderless_text", "edge_label", "value_label", "table_cell")
            and (b.get("fill") is not None or b.get("stroke") is not None)
        ]
        dock_targets = [b for b in boxes if b.get("role") != "edge_label"]

        for ln in lines:
            x1, y1, x2, y2 = ln["x1"], ln["y1"], ln["x2"], ln["y2"]
            dx, dy = abs(x2 - x1), abs(y2 - y1)

            # 3a. Nearly-orthogonal crooked lines
            if (0.15 < dx < 2.5 and dy >= 4.0) or (0.15 < dy < 2.5 and dx >= 4.0):
                issues.append(
                    AuditIssue(
                        page=p_num,
                        severity="ERROR",
                        code="CROOKED_LINE",
                        message=(
                            f"Line '{ln['name']}' ({x1:.2f},{y1:.2f})->({x2:.2f},{y2:.2f}) is slightly crooked "
                            f"(dx={dx:.2f}mm, dy={dy:.2f}mm)."
                        ),
                        fix="Use BoxRef ports (e.g. box.bottom, box.top) or cv.ortho_arrow() so orthogonal segments share exact X or Y.",
                        bbox_mm=(min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2)),
                    )
                )

            # 3b. Line piercing through unrelated card interior
            if ln.get("behind") != "1":
                for card in opaque_cards:
                    cx0, cy0 = card["x"] + 1.3, card["y"] + 1.3
                    cx1, cy1 = card["x"] + card["w"] - 1.3, card["y"] + card["h"] - 1.3
                    if cx1 - cx0 > 2.0 and cy1 - cy0 > 2.0:
                        if _segment_intersects_rect(x1, y1, x2, y2, cx0, cy0, cx1, cy1):
                            issues.append(
                                AuditIssue(
                                    page=p_num,
                                    severity="ERROR",
                                    code="LINE_THROUGH_BOX",
                                    message=(
                                        f"Line '{ln['name']}' ({x1:.1f},{y1:.1f})->({x2:.1f},{y2:.1f}) cuts across "
                                        f"interior of box '{card['name']}' [{card['x']:.1f}..{card['x']+card['w']:.1f}, "
                                        f"{card['y']:.1f}..{card['y']+card['h']:.1f}]."
                                    ),
                                    fix="Route around the box using cv.ortho_arrow(..., route='U_RIGHT' / 'Z_V') or stop endpoints on box borders.",
                                    bbox_mm=(card["x"], card["y"], card["x"] + card["w"], card["y"] + card["h"]),
                                )
                            )

            # 3c. Arrowhead docking check (catches floating arrows or arrows stabbing deep inside cards)
            if dock_targets and not ln.get("allow_free_end", False):
                tips: list[tuple[str, float, float]] = []
                if ln.get("tail"):
                    tips.append(("tail", x2, y2))
                if ln.get("head"):
                    tips.append(("head", x1, y1))
                for end_label, tx, ty in tips:
                    best_dist = 1e9
                    best_inside = False
                    best_name = ""
                    for tgt in dock_targets:
                        d, is_in = _point_to_rect_border_dist(
                            tx, ty, tgt["x"], tgt["y"], tgt["x"] + tgt["w"], tgt["y"] + tgt["h"]
                        )
                        if d < best_dist:
                            best_dist = d
                            best_inside = is_in
                            best_name = tgt["name"]
                    if best_dist > 2.8:
                        sev = "ERROR" if not best_inside and best_dist > 4.0 else "WARN"
                        state = "inside" if best_inside else "away from"
                        issues.append(
                            AuditIssue(
                                page=p_num,
                                severity=sev,
                                code="DANGLING_ARROW",
                                message=(
                                    f"Arrow {end_label} of '{ln['name']}' at ({tx:.1f},{ty:.1f})mm is {best_dist:.1f}mm "
                                    f"{state} nearest shape border ('{best_name}')."
                                ),
                                fix="Connect directly to BoxRef border ports (e.g., cv.arrow(a.right, b.left)).",
                                bbox_mm=(tx - 2.0, ty - 2.0, tx + 2.0, ty + 2.0),
                            )
                        )

        # 4. Color restraint & horizontal balance warnings
        styled_cards = [b for b in fg_boxes if b.get("role") == "card"]
        if len(styled_cards) >= 5:
            vermilion_cnt = sum(
                1 for b in styled_cards if (b.get("stroke") == "B8322A" or b.get("fill") in ("B8322A", "FFF4F2"))
            )
            if vermilion_cnt / float(len(styled_cards)) > 0.40:
                issues.append(
                    AuditIssue(
                        page=p_num,
                        severity="WARN",
                        code="ACCENT_OVERUSE",
                        message=f"Vermilion accent (#B8322A) used on {vermilion_cnt}/{len(styled_cards)} cards (>40%).",
                        fix="Reserve 'accent' variant for 1-2 key transitions/contributions; use 'default' or 'primary' for normal steps.",
                    )
                )

        if items:
            min_x = min(el["x"] for el in items)
            max_x = max(el["x"] + el["w"] for el in items)
            left_margin = min_x
            right_margin = 210.0 - max_x
            if abs(left_margin - right_margin) > 16.0:
                issues.append(
                    AuditIssue(
                        page=p_num,
                        severity="WARN",
                        code="HORIZONTAL_SKEW",
                        message=f"Figure horizontal margins are asymmetric (left={left_margin:.1f}mm, right={right_margin:.1f}mm).",
                        fix="Center layout around X=105mm (e.g. X=[15..195]mm).",
                    )
                )

    return issues


def audit_rendered_pdf(
    pdf_path: str | Path,
    pages_scene: dict[int, list[dict[str, Any]]],
    expected_pages: int | None = None,
) -> list[AuditIssue]:
    """
    Inspect actual LibreOffice-rendered PDF glyph bounding boxes via PyMuPDF (`fitz`) to catch:
      - Unexpected multi-page spillover (`PAGE_OVERFLOW`)
      - Orphan 1-2 character line wraps (`ORPHAN_WRAP` / 孤字折行)
      - Text overflowing or clipped by shape borders (`TEXT_OVERFLOW_X` / `TEXT_OVERFLOW_Y`)
      - Lines / guide stems piercing rendered text glyphs (`LINE_THROUGH_TEXT`)
      - Bottom figure caption colliding with floating shapes (`CAPTION_COLLISION`)
    """
    import fitz

    issues: list[AuditIssue] = []
    pdoc = fitz.open(str(pdf_path))
    actual_pages = len(pdoc)
    exp = expected_pages if expected_pages is not None else max(1, len(pages_scene))

    if actual_pages > exp:
        max_y_p1 = max((el["y"] + el["h"] for el in pages_scene.get(1, [])), default=0.0)
        issues.append(
            AuditIssue(
                page=1,
                severity="ERROR",
                code="PAGE_OVERFLOW",
                message=f"Document spilled onto {actual_pages} pages (expected {exp} page(s); page 1 figure max_y={max_y_p1:.1f}mm).",
                fix="Compact vertical y-coordinates/gaps so figure max_y <= 252mm and use cv.auto_caption(..., gap_mm=6.0).",
            )
        )

    for p_idx in range(min(actual_pages, len(pages_scene))):
        p_num = p_idx + 1
        page = pdoc[p_idx]
        scene_items = pages_scene.get(p_num, [])
        text_shapes = [
            el for el in scene_items if el["kind"] == "shape" and el.get("paragraphs")
        ]
        lines = [el for el in scene_items if el["kind"] == "line"]

        # Extract every rendered PDF line with exact mm bbox
        raw_pdf_lines: list[dict[str, Any]] = []
        tdict = page.get_text("dict")
        for blk in tdict.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                txt = "".join(sp.get("text", "") for sp in ln.get("spans", [])).strip()
                if not txt:
                    continue
                bx0, by0, bx1, by1 = [v * PT_TO_MM for v in ln["bbox"]]
                raw_pdf_lines.append(
                    {
                        "text": txt,
                        "x0": bx0,
                        "y0": by0,
                        "x1": bx1,
                        "y1": by1,
                        "cx": (bx0 + bx1) / 2.0,
                        "cy": (by0 + by1) / 2.0,
                    }
                )

        # Match rendered PDF lines to containing OOXML text shapes vs flow captions
        shape_matched: dict[int, list[dict[str, Any]]] = {el["id"]: [] for el in text_shapes}
        caption_pdf_lines: list[dict[str, Any]] = []

        for rl in raw_pdf_lines:
            best_shape = None
            best_score = 1e9
            rl_clean = _strip_punct_and_space(rl["text"])
            for sh in text_shapes:
                sx0, sy0, sx1, sy1 = sh["x"], sh["y"], sh["x"] + sh["w"], sh["y"] + sh["h"]
                if (sx0 - 5.0 <= rl["cx"] <= sx1 + 5.0) and (sy0 - 5.0 <= rl["cy"] <= sy1 + 5.0):
                    sh_full_clean = _strip_punct_and_space("".join(p["text"] for p in sh["paragraphs"]))
                    if rl_clean and rl_clean not in sh_full_clean and sh_full_clean not in rl_clean:
                        continue
                    dist = math.hypot(rl["cx"] - (sx0 + sx1) / 2.0, rl["cy"] - (sy0 + sy1) / 2.0)
                    if dist < best_score:
                        best_score = dist
                        best_shape = sh
            if best_shape is not None:
                shape_matched[best_shape["id"]].append(rl)
            else:
                caption_pdf_lines.append(rl)

        # Audit each text shape: clipped text + overflow + orphan wraps
        for sh in text_shapes:
            matched = sorted(shape_matched.get(sh["id"], []), key=lambda r: (round(r["y0"], 1), r["x0"]))
            sx0, sy0, sx1, sy1 = sh["x"], sh["y"], sh["x"] + sh["w"], sh["y"] + sh["h"]
            exp_full = "".join(p["text"].strip() for p in sh["paragraphs"] if p["text"].strip())
            exp_clean = _strip_punct_and_space(exp_full)
            ren_full = "".join(r["text"].strip() for r in matched)
            ren_clean = _strip_punct_and_space(ren_full)

            if exp_clean and len(ren_clean) < len(exp_clean):
                est_h = math.ceil(sum(p.get("size_pt", 8.0) * 1.32 * PT_TO_MM for p in sh["paragraphs"]) + 5.5)
                issues.append(
                    AuditIssue(
                        page=p_num,
                        severity="ERROR",
                        code="TEXT_CLIPPED",
                        message=(
                            f"Text in '{sh['name']}' (w={sh['w']:.1f}mm, h={sh['h']:.1f}mm) was clipped/dropped! "
                            f"Expected '{exp_full}', but PDF only rendered '{ren_full or '<empty>'}'."
                        ),
                        fix=f"Increase box height h to >= {max(est_h, int(sh['h']) + 6)}mm (or pass h=None in cv.card() for auto-height).",
                        bbox_mm=(sx0, sy0, sx1, sy1),
                    )
                )
            if not matched:
                continue
            has_visible_box = (sh.get("stroke") is not None) or (sh.get("fill") is not None)

            # 1. True Glyph Overflow Check against visible box boundary
            if has_visible_box:
                min_lx0 = min(r["x0"] for r in matched)
                max_lx1 = max(r["x1"] for r in matched)
                min_ly0 = min(r["y0"] for r in matched)
                max_ly1 = max(r["y1"] for r in matched)
                if min_lx0 < sx0 - 0.15 or max_lx1 > sx1 + 0.15:
                    req_w = math.ceil((max_lx1 - min_lx0) + 4.5)
                    issues.append(
                        AuditIssue(
                            page=p_num,
                            severity="ERROR",
                            code="TEXT_OVERFLOW_X",
                            message=(
                                f"Rendered text in '{sh['name']}' X=[{min_lx0:.1f}..{max_lx1:.1f}]mm exceeds "
                                f"box X=[{sx0:.1f}..{sx1:.1f}]mm (w={sh['w']:.1f}mm)."
                            ),
                            fix=f"Increase box width w to >= {req_w}mm or shorten text.",
                            bbox_mm=(sx0, sy0, sx1, sy1),
                        )
                    )
                elif (min_lx0 - sx0 < 0.75 or sx1 - max_lx1 < 0.75) and sh["w"] >= 16.0:
                    req_w = math.ceil((max_lx1 - min_lx0) + 4.0)
                    issues.append(
                        AuditIssue(
                            page=p_num,
                            severity="WARN",
                            code="TEXT_TIGHT_X",
                            message=(
                                f"Text in '{sh['name']}' has <0.75mm horizontal breathing room inside box (w={sh['w']:.1f}mm)."
                            ),
                            fix=f"Widen box to >= {req_w}mm to prevent cross-platform Word font wrapping.",
                            bbox_mm=(sx0, sy0, sx1, sy1),
                        )
                    )
                if min_ly0 < sy0 - 0.15 or max_ly1 > sy1 + 0.15:
                    req_h = math.ceil((max_ly1 - min_ly0) + 5.0)
                    issues.append(
                        AuditIssue(
                            page=p_num,
                            severity="ERROR",
                            code="TEXT_OVERFLOW_Y",
                            message=(
                                f"Rendered text in '{sh['name']}' Y=[{min_ly0:.1f}..{max_ly1:.1f}]mm overflows/clips "
                                f"box Y=[{sy0:.1f}..{sy1:.1f}]mm (h={sh['h']:.1f}mm)."
                            ),
                            fix=f"Increase box height h to >= {req_h}mm (or pass h=None in cv.card() for auto-height).",
                            bbox_mm=(sx0, sy0, sx1, sy1),
                        )
                    )

            # 2. Orphan Character Wrap Check (孤字折行)
            # Align logical paragraphs to rendered PDF lines sequentially
            r_cursor = 0
            for p_info in sh["paragraphs"]:
                p_txt = p_info["text"].strip()
                p_clean = _strip_punct_and_space(p_txt)
                if not p_clean:
                    continue
                sub_lines: list[dict[str, Any]] = []
                acc = ""
                while r_cursor < len(matched) and len(acc) < len(p_clean):
                    cur_rl = matched[r_cursor]
                    sub_lines.append(cur_rl)
                    acc += _strip_punct_and_space(cur_rl["text"])
                    r_cursor += 1
                    if acc == p_clean:
                        break

                if len(sub_lines) >= 2:
                    tail_txt = sub_lines[-1]["text"].strip()
                    tail_clean = _strip_punct_and_space(tail_txt)
                    tail_cjk = _count_cjk_chars(tail_txt)
                    is_orphan = (len(tail_clean) <= 2) or (tail_cjk in (1, 2) and len(tail_clean) <= 3)
                    if is_orphan and len(p_clean) >= 5:
                        needed_w = math.ceil(
                            estimate_text_width_mm(p_txt, p_info.get("size_pt", 8.0), p_info.get("bold", False)) + 5.0
                        )
                        issues.append(
                            AuditIssue(
                                page=p_num,
                                severity="ERROR",
                                code="ORPHAN_WRAP",
                                message=(
                                    f"Orphan wrap (孤字折行) in '{sh['name']}' (w={sh['w']:.1f}mm): "
                                    f"line '{p_txt}' wrapped leaving a {len(tail_clean)}-char tail '{tail_txt}'."
                                ),
                                fix=(
                                    f"Widen '{sh['name']}' to >= {needed_w}mm, use cv.card(..., auto_wrap=True) for balanced "
                                    f"2-line splitting, or condense '{p_txt}' by {len(tail_clean) + 1} chars."
                                ),
                                bbox_mm=(sx0, sy0, sx1, sy1),
                            )
                        )

        # 3. Line-through-Text Collision Check (导引杆/连线穿字)
        all_glyph_boxes = raw_pdf_lines
        for ln in lines:
            # Subtle background dotted grid lines in quantitative charts are allowed behind text if needed,
            # though solid lines or foreground connectors must NEVER cross rendered glyphs.
            if ln.get("behind") == "1" and ln.get("dash") == "dot":
                continue
            x1, y1, x2, y2 = ln["x1"], ln["y1"], ln["x2"], ln["y2"]
            for rl in all_glyph_boxes:
                gx0, gy0 = rl["x0"] + 0.25, rl["y0"] + 0.35
                gx1, gy1 = rl["x1"] - 0.25, rl["y1"] - 0.35
                if gx1 > gx0 and gy1 > gy0 and _segment_intersects_rect(x1, y1, x2, y2, gx0, gy0, gx1, gy1):
                    issues.append(
                        AuditIssue(
                            page=p_num,
                            severity="ERROR",
                            code="LINE_THROUGH_TEXT",
                            message=(
                                f"Line '{ln['name']}' ({x1:.1f},{y1:.1f})->({x2:.1f},{y2:.1f}) pierces rendered text "
                                f"'{rl['text']}' [{rl['x0']:.1f}..{rl['x1']:.1f}, {rl['y0']:.1f}..{rl['y1']:.1f}]mm."
                            ),
                            fix="Place numeric/edge labels outside the line path (e.g., right of lollipop dot) or offset connector.",
                            bbox_mm=(rl["x0"], rl["y0"], rl["x1"], rl["y1"]),
                        )
                    )

        # 4. Caption Collision Check against floating shapes
        if caption_pdf_lines and scene_items:
            cap_top_y = min(r["y0"] for r in caption_pdf_lines)
            fig_max_y = max(el["y"] + el["h"] for el in scene_items)
            cap_preview = caption_pdf_lines[0]["text"][:32]
            if cap_top_y < fig_max_y + 0.8:
                issues.append(
                    AuditIssue(
                        page=p_num,
                        severity="ERROR",
                        code="CAPTION_COLLISION",
                        message=(
                            f"Caption '{cap_preview}...' renders at Y={cap_top_y:.1f}mm, colliding with or sitting "
                            f"above figure elements (figure max_y={fig_max_y:.1f}mm)."
                        ),
                        fix="Replace manual cv.caption(pt, ...) with cv.auto_caption(zh, en, gap_mm=6.5) after drawing all shapes.",
                        bbox_mm=(15.0, cap_top_y, 195.0, cap_top_y + 8.0),
                    )
                )

    return issues


def audit_figure_all(
    docx_path: str | Path,
    pdf_path: str | Path,
    doc: Any | None = None,
    expected_pages: int | None = None,
) -> dict[str, Any]:
    """Run complete Scene-Graph Geometry + PyMuPDF Rendered Typography audit."""
    pages_scene = extract_scene_from_docx(docx_path, doc=doc)
    issues = audit_scene_geometry(pages_scene) + audit_rendered_pdf(
        pdf_path, pages_scene, expected_pages=expected_pages
    )
    errors = [iss for iss in issues if iss.severity == "ERROR"]
    warnings = [iss for iss in issues if iss.severity == "WARN"]
    return {
        "pages_scene": pages_scene,
        "issues": issues,
        "errors": errors,
        "warnings": warnings,
        "passed": len(errors) == 0,
    }


def render_debug_ruler_pngs(
    pdf_path: str | Path,
    out_dir: str | Path,
    issues: list[AuditIssue],
    dpi: int = 180,
) -> list[Path]:
    """
    Render annotated debug PNGs with a 10mm coordinate ruler grid and red highlight boxes
    for every flagged AuditIssue using pure PyMuPDF vector drawing.
    """
    import fitz

    MM2PT = 72.0 / 25.4
    out_p = Path(out_dir).resolve()
    out_p.mkdir(parents=True, exist_ok=True)
    pdf_p = Path(pdf_path).resolve()
    pdoc = fitz.open(str(pdf_p))
    out_pngs: list[Path] = []

    for idx in range(len(pdoc)):
        p_num = idx + 1
        page = pdoc[idx]
        sh = page.new_shape()

        # Draw 10mm grid + 15..195mm margin guides
        for xmm in range(10, 205, 10):
            xpt = xmm * MM2PT
            sh.draw_line((xpt, 0), (xpt, 297 * MM2PT))
            is_margin = xmm in (15, 195)
            sh.finish(
                color=(0.15, 0.55, 0.85) if not is_margin else (0.1, 0.4, 0.7),
                width=0.35 if xmm % 50 != 0 else 0.65,
                stroke_opacity=0.28,
            )
            page.insert_text((xpt + 1.2, 8.5), f"{xmm}", fontsize=5.5, color=(0.1, 0.45, 0.75))

        for ymm in range(10, 295, 10):
            ypt = ymm * MM2PT
            sh.draw_line((0, ypt), (210 * MM2PT, ypt))
            sh.finish(
                color=(0.15, 0.55, 0.85),
                width=0.35 if ymm % 50 != 0 else 0.65,
                stroke_opacity=0.28,
            )
            page.insert_text((2.0, ypt - 1.2), f"{ymm}", fontsize=5.5, color=(0.1, 0.45, 0.75))

        # Highlight standard 15..195mm content boundary
        sh.draw_rect(fitz.Rect(15 * MM2PT, 15 * MM2PT, 195 * MM2PT, 282 * MM2PT))
        sh.finish(color=(0.1, 0.6, 0.3), width=0.6, dashes="[3 3] 0", stroke_opacity=0.45)

        # Highlight flagged issue bounding boxes
        p_issues = [iss for iss in issues if iss.page == p_num and iss.bbox_mm is not None]
        for k, iss in enumerate(p_issues, 1):
            bx0, by0, bx1, by1 = iss.bbox_mm  # type: ignore[misc]
            rect = fitz.Rect(
                (bx0 - 1.0) * MM2PT,
                (by0 - 1.0) * MM2PT,
                (bx1 + 1.0) * MM2PT,
                (by1 + 1.0) * MM2PT,
            )
            col = (0.85, 0.12, 0.12) if iss.severity == "ERROR" else (0.85, 0.50, 0.05)
            sh.draw_rect(rect)
            sh.finish(color=col, fill=col, fill_opacity=0.10, width=1.3)
            page.insert_text(
                (rect.x0, max(10.0, rect.y0 - 2.0)),
                f"#{k} {iss.code}",
                fontsize=6.5,
                color=col,
            )

        sh.commit()
        dbg_path = out_p / f"{pdf_p.stem}_p{p_num}_debug_grid.png"
        page.get_pixmap(dpi=dpi).save(str(dbg_path))
        out_pngs.append(dbg_path)

    return out_pngs


def format_audit_report(
    docx_path: Path,
    pdf_path: Path,
    pngs: list[Path],
    ooxml_rep: dict[int, dict[str, int]],
    audit_res: dict[str, Any],
    debug_pngs: list[Path] | None = None,
) -> str:
    """Format a deterministic, compiler-style diagnostic report for coding agents (e.g. DeepSeek)."""
    lines: list[str] = []
    lines.append("=" * 72)
    status = "ALL AUDITS PASSED" if audit_res["passed"] else "LAYOUT / TYPOGRAPHY AUDIT FAILED"
    lines.append(f"[WORD-NATIVE FIGURE COMPILER] {status}")
    lines.append(f"  DOCX : {docx_path}")
    lines.append(f"  PDF  : {pdf_path}")
    lines.append(f"  PNGs : {', '.join(str(p) for p in pngs)}")
    if debug_pngs:
        lines.append(f"  GRID : {', '.join(str(p) for p in debug_pngs)}")
    for p_num, st in sorted(ooxml_rep.items()):
        lines.append(
            f"  OOXML Page {p_num}: {st['anchors']} independent objects ({st['pics']} pics), "
            f"0 groups, 0 empty_txbx, 0 line_txbx, 0 missing_noAutofit"
        )

    errs: list[AuditIssue] = audit_res["errors"]
    warns: list[AuditIssue] = audit_res["warnings"]
    lines.append(f"  GEOMETRY & PDF GLYPH CHECK: {len(errs)} error(s), {len(warns)} warning(s)")

    if errs or warns:
        lines.append("-" * 72)
        for idx, iss in enumerate(errs + warns, 1):
            lines.append(f"  [{iss.severity} #{idx}] Page {iss.page} | {iss.code}: {iss.message}")
            lines.append(f"      -> FIX: {iss.fix}")
    lines.append("=" * 72)
    return "\n".join(lines)
