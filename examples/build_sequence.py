#!/usr/bin/env python3
"""
黄金示例 2（M10 纵向单链数据流 + 末端分叉）：
面向论文方法章节，沿单一纵轴逐步核对七个步骤的数据输入与处理转换，末端分出四项并列用途。
运行方式：
    python3 scripts/figure_cli.py run examples/build_sequence.py --out-dir /tmp/haf_examples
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
        question="潮州工夫茶数字化处理链中每一步接收并生成什么数据？",
        archetype="M10_VerticalChain",
        rationale="无阶段分组干扰的纵向单链最利于读者沿单一主轴逐步核对数据变换，末端一对四分流。",
    )

    src = cv.card(65.0, 26.0, 80.0, 14.0, title="真实潮州工夫茶技艺", variant="primary")

    steps = [
        ("① 多机位视频采集", "普通手机记录完整泡茶过程", "solid"),
        ("② 二维动作识别", "提取人体、手指、茶具的平面坐标", "solid"),
        ("③ 三维动作重建", "恢复手与茶具的空间运动轨迹", "solid"),
        ("④ 人与器物交互分析", "识别抓取、移动、倾斜、放置等行为", "solid"),
        ("⑤ 动作数据结构化", "建立动作、时间、空间与文化语义的关联", "solid"),
        ("⑥ 工夫茶具身动作数据库", "保存可查询、可分析、可复用的数字资源", "primary"),
    ]

    ys = cv.col_slots(rows=len(steps), row_h=16.5, gap=6.5, y=47.0)
    prev = src
    for (title, sub, var), (ry, rh) in zip(steps, ys):
        node = cv.card(57.0, ry, 96.0, rh, title=title, subtitles=sub, variant=var, auto_wrap=False)
        cv.arrow(prev.bottom, node.top, style="default", name=f"进入{title[:4]}")
        prev = node

    # 第⑦步：朱砂红关键转折节点
    s7_y = round(prev.y2 + 6.5, 2)
    s7 = cv.card(57.0, s7_y, 96.0, 13.5, title="⑦ 多方向设计转译", variant="accent")
    cv.arrow(prev.bottom, s7.top, style="accent", name="数据库至设计转译")

    # 底部四项同级应用分支
    app_y = round(s7.y2 + 16.0, 2)
    app_cols = cv.row_slots(cols=4, gap=2.5, x=18.0, total_w=174.0)
    app_titles = ["数字文化传播", "交互式技艺学习", "虚拟数字人演示", "未来具身智能研究"]
    apps = [cv.card(ax, app_y, aw, 13.5, title=t, variant="primary") for (ax, aw), t in zip(app_cols, app_titles)]
    cv.tree_fork(
        s7.bottom,
        [a.top for a in apps],
        direction="down",
        bus_pos=round(s7.y2 + 8.5, 2),
        style="primary",
        arrow_tips=True,
        name="设计应用分支",
    )

    cv.auto_caption(
        "图 1  潮州工夫茶技艺的具身动作采集、建库与设计转译流程",
        "Fig. 1 Embodied motion capture, database construction and design translation for Chaozhou Gongfu tea practice",
        gap_mm=7.0,
    )

    out_docx = out_dir / "sequence_rebuilt.docx"
    finalize_document(doc, out_docx, out_dir=out_dir, dpi=300, expected_pages=1)
    return out_docx


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path("/tmp/haf_examples"))
    ap.add_argument("--preset", default="packaging_engineering")
    args = ap.parse_args()
    build(args.out_dir, preset=args.preset)
