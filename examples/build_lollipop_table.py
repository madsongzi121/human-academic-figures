#!/usr/bin/env python3
"""
黄金示例 4（P4 三线表融合 100% 纯矢量棒棒糖定量对比图）：
演示零位图、零导引杆穿字的定量指标多面板可视化，本文方法整行高亮。
运行方式：
    python3 scripts/figure_cli.py run examples/build_lollipop_table.py --out-dir /tmp/haf_examples
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from word_canvas import WordPageCanvas, create_a4_document, finalize_document  # noqa: E402


def build(out_dir: Path, preset: str = "packaging_engineering") -> Path:
    doc = create_a4_document()
    cv = WordPageCanvas(doc, preset=preset)
    cv.declare_plan(
        question="不同矢量化重绘方法在结构保真度、轮廓平滑度与文化特征保留率上的定量表现如何？",
        archetype="P4_LollipopTable",
        rationale="5 种方法跨 3 项同量纲/异量纲定量指标横向对比，采用学术三线表融合纯矢量棒棒糖点图。",
    )

    methods = [
        "位图阈值追踪 (Potrace)",
        "边缘轮廓拟合 (Canny+Spline)",
        "通用扩散矢量化 (DiffVG)",
        "分层语义分割 (SAM+SVG)",
        "本文分层手工基因重绘",
    ]
    metrics = [
        {
            "title": "结构保真度 SSIM ↑",
            "values": [0.74, 0.79, 0.85, 0.89, 0.96],
            "min": 0.60,
            "max": 1.00,
            "fmt": "{:.2f}",
        },
        {
            "title": "边缘几何误差 Chamfer (mm) ↓",
            "values": [1.82, 1.45, 1.12, 0.86, 0.34],
            "min": 0.00,
            "max": 2.00,
            "fmt": "{:.2f}",
        },
        {
            "title": "专家可读性评分 (1-5) ↑",
            "values": [3.10, 3.45, 3.85, 4.15, 4.78],
            "min": 2.50,
            "max": 5.00,
            "fmt": "{:.2f}",
        },
    ]

    cv.lollipop_table(
        x=15.0,
        y=36.0,
        w=180.0,
        methods=methods,
        metrics=metrics,
        highlight_row=4,
        method_col_w=46.0,
        header_h=10.5,
        row_h=9.5,
    )

    cv.auto_caption(
        "图 3  不同纹样重绘方法在三项定量评价指标上的对比结果",
        "Fig. 3 Quantitative comparison of different pattern reconstruction methods across three metrics",
        gap_mm=7.5,
    )

    out_docx = out_dir / "lollipop_table.docx"
    finalize_document(doc, out_docx, out_dir=out_dir, dpi=300, expected_pages=1)
    return out_docx


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path("/tmp/haf_examples"))
    ap.add_argument("--preset", default="packaging_engineering")
    args = ap.parse_args()
    build(args.out_dir, preset=args.preset)
