#!/usr/bin/env python3
"""
黄金示例 3（M9 目标与指标树 / P1 谱系树骨架）：
演示左侧层级标尺（目标层 / 准则层 / 指标层）+ 无箭头直角树线分解（arrow_tips=False，避免把父子归属误画成时间先后）。
运行方式：
    python3 scripts/figure_cli.py run examples/build_hierarchy_tree.py --out-dir /tmp/haf_examples
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from word_canvas import WordPageCanvas, create_a4_document, finalize_document  # noqa: E402


def build(out_dir: Path, preset: str = "packaging_engineering") -> Path:
    doc = create_a4_document()
    cv = WordPageCanvas(doc, preset=preset, pure_white=True)
    cv.declare_plan(
        question="传统器物数字化包装设计评价体系按哪些准则逐层分解为具体观测指标？",
        archetype="M9_HierarchyTree",
        rationale="纯父子归属分解关系，无时间先后与权重推断，采用左侧层名标尺与无箭头直角分叉树线。",
    )

    rail_x, rail_w = 15.0, 18.0
    tree_x, tree_w = 38.0, 157.0

    # 第 1 层：目标层
    cv.card(rail_x, 34.0, rail_w, 15.0, title="目标层", variant="badge")
    root = cv.card(tree_x + (tree_w - 86.0) / 2.0, 34.0, 86.0, 15.0, title="传统器物数字化包装设计评价体系", subtitles="多维综合评价总目标", variant="accent")

    # 第 2 层：准则层（3 组均分）
    cv.card(rail_x, 66.0, rail_w, 16.0, title="准则层", variant="badge")
    c_slots = cv.row_slots(cols=3, gap=7.0, x=tree_x, total_w=tree_w)
    c1 = cv.card(c_slots[0][0], 66.0, c_slots[0][1], 16.0, title="B1 文化语义保真", subtitles="纹样与礼俗识别度", variant="primary")
    c2 = cv.card(c_slots[1][0], 66.0, c_slots[1][1], 16.0, title="B2 结构防护效能", subtitles="缓冲与成型适配性", variant="primary")
    c3 = cv.card(c_slots[2][0], 66.0, c_slots[2][1], 16.0, title="B3 绿色制造体验", subtitles="低碳选材与开盒交互", variant="primary")

    # 无方向直角树线（arrow_tips=False）
    cv.tree_fork(root.bottom, [c1.top, c2.top, c3.top], direction="down", bus_pos=57.5, style="primary", arrow_tips=False, name="目标分解")

    # 第 3 层：指标层（每准则下辖 2 项指标，共 6 列同级同高）
    cv.card(rail_x, 100.0, rail_w, 22.0, title="指标层", variant="badge")
    groups = [
        (c1, [("C11 纹样母题", "核心基因完整度"), ("C12 色彩专色", "传统色卡还原度")]),
        (c2, [("C21 跌落缓冲", "关键部位抗冲击"), ("C22 模切精度", "折叠卡扣咬合度")]),
        (c3, [("C31 材料循环", "单一纸基可回收"), ("C32 开启顺畅", "拆封步骤易读性")]),
    ]
    for idx, (parent_box, leaf_specs) in enumerate(groups, 1):
        sub_slots = cv.row_slots(cols=2, gap=3.0, x=c_slots[idx - 1][0], total_w=c_slots[idx - 1][1])
        leaves = [
            cv.card(lx, 100.0, lw, 22.0, title=lt, subtitles=lsub, variant="default", title_pt=7.6, sub_pt=6.6)
            for (lx, lw), (lt, lsub) in zip(sub_slots, leaf_specs)
        ]
        cv.tree_fork(
            parent_box.bottom,
            [lf.top for lf in leaves],
            direction="down",
            bus_pos=91.0,
            style="muted",
            arrow_tips=False,
            name=f"准则{idx}分解",
        )

    cv.auto_caption(
        "图 2  传统器物数字化包装设计多层级评价指标树",
        "Fig. 2 Multi-level evaluation indicator hierarchy for digitalized traditional vessel packaging",
        gap_mm=8.0,
    )

    out_docx = out_dir / "hierarchy_tree.docx"
    finalize_document(doc, out_docx, out_dir=out_dir, dpi=300, expected_pages=1)
    return out_docx


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path("/tmp/haf_examples"))
    ap.add_argument("--preset", default="packaging_engineering")
    args = ap.parse_args()
    build(args.out_dir, preset=args.preset)
