#!/usr/bin/env python3
"""
黄金示例 1（M7 总览阶段分区 + M10 末端数据分流）：
将七个研究步骤组织为“动作采集与重建 → 交互分析与建库 → 多方向设计转译”三阶段路线图。
运行方式：
    python3 scripts/figure_cli.py run examples/build_stages.py --out-dir /tmp/haf_examples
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
        question="潮州工夫茶技艺如何从现场视频记录走向具身数据库与多方向设计应用？",
        archetype="M7+M10",
        rationale="主体按 M7 分两大阶段容器呈现六步单向链，末端按 M10 由⑦设计转译一对四并列分流。",
    )

    # 顶部研究对象来源（无边框轻量标题）
    src = cv.card(73.0, 38.0, 64.0, 10.0, title="真实潮州工夫茶技艺", variant="ghost")

    # 第一阶段：动作采集与重建（三列均分 170mm 内容带）
    cols = cv.row_slots(cols=3, gap=10.0, x=20.0, total_w=170.0)
    s1 = cv.card(cols[0][0], 67.0, cols[0][1], 23.0, title="① 多机位视频采集", subtitles=["普通手机记录", "完整泡茶过程"])
    s2 = cv.card(cols[1][0], 67.0, cols[1][1], 23.0, title="② 二维动作识别", subtitles=["提取人体、手指、茶具的", "平面坐标"])
    s3 = cv.card(cols[2][0], 67.0, cols[2][1], 23.0, title="③ 三维动作重建", subtitles=["恢复手与茶具的", "空间运动轨迹"], variant="primary")
    g1 = cv.stage_group([s1, s2, s3], title="动作采集与重建", pad_x=4.0, pad_top=9.0, pad_bottom=6.0, badge_w=56.0)

    cv.arrow(src.bottom, g1.top, style="primary", name="进入第一阶段")
    cv.arrow(s1.right, s2.left, style="primary", name="步骤1至2")
    cv.arrow(s2.right, s3.left, style="primary", name="步骤2至3")

    # 第二阶段：交互分析与建库
    s4 = cv.card(cols[0][0], 122.0, cols[0][1], 23.0, title="④ 人与器物交互分析", subtitles=["识别抓取、移动、倾斜、", "放置等行为"])
    s5 = cv.card(cols[1][0], 122.0, cols[1][1], 23.0, title="⑤ 动作数据结构化", subtitles=["建立动作、时间、空间", "与文化语义的关联"])
    s6 = cv.card(cols[2][0], 122.0, cols[2][1], 23.0, title="⑥ 工夫茶具身动作数据库", subtitles=["保存可查询、可分析、", "可复用的数字资源"], variant="primary")
    cv.stage_group([s4, s5, s6], title="交互分析与建库", pad_x=4.0, pad_top=9.0, pad_bottom=6.0, badge_w=56.0)

    cv.arrow(s4.right, s5.left, style="primary", name="步骤4至5")
    cv.arrow(s5.right, s6.left, style="primary", name="步骤5至6")

    # 跨行正交折线：③ 底部 -> 通道 y=103 -> ④ 顶部（绕开“交互分析与建库”顶栏徽章）
    cv.ortho_arrow(s3.bottom, s4.top, route="Z_V", mid=103.0, style="primary", name="跨阶段3至4")

    # 关键转折（朱砂红强调）：⑥ 数据库 -> ⑦ 多方向设计转译
    s7 = cv.card(77.0, 165.0, 56.0, 11.5, title="⑦ 多方向设计转译", variant="accent")
    cv.ortho_arrow(s6.bottom, s7.top, route="Z_V", mid=158.0, style="accent", name="数据库至转译")

    # 末端一对四同级用途分叉（共用横梁，彼此无先后箭头）
    app_cols = cv.row_slots(cols=4, gap=2.5, x=18.0, total_w=174.0)
    app_titles = ["数字文化传播", "交互式技艺学习", "虚拟数字人演示", "未来具身智能研究"]
    apps = [cv.card(ax, 191.0, aw, 13.0, title=t, variant="primary") for (ax, aw), t in zip(app_cols, app_titles)]
    cv.tree_fork(s7.bottom, [a.top for a in apps], direction="down", bus_pos=184.5, style="primary", arrow_tips=True, name="应用分叉")

    cv.auto_caption(
        "图 1  潮州工夫茶技艺的具身动作采集、建库与设计转译流程",
        "Fig. 1 Motion capture, database construction and design translation for Chaozhou Gongfu tea practice",
        gap_mm=7.0,
    )

    out_docx = out_dir / "stages_rebuilt.docx"
    finalize_document(doc, out_docx, out_dir=out_dir, dpi=300, expected_pages=1)
    return out_docx


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", type=Path, default=Path("/tmp/haf_examples"))
    ap.add_argument("--preset", default="packaging_engineering")
    args = ap.parse_args()
    build(args.out_dir, preset=args.preset)
