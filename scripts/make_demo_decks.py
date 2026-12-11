#!/usr/bin/env python3
"""Build the demo source deck + target template used in examples/.

Source: a cramped 4:3 deck in an old style (small type, no footer,
one overflowing slide, a chart, a table, a picture with caption).
Target: a 16:9 template whose master carries a coloured band and
whose layouts define the geometry the migration must inherit.
Both are written to the directory given (keep .pptx out of any
submission package — they are runtime artefacts).

Usage: python3 make_demo_decks.py /tmp/demo
"""
from __future__ import annotations

import io
import os
import sys


def make_source(path: str) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(10), Inches(7.5)  # 4:3
    blank = prs.slide_layouts[6]

    def add(title, bullets, notes, layout_idx=1):
        slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
        slide.shapes.title.text = title
        if bullets:
            tf = slide.placeholders[1].text_frame
            tf.text = bullets[0]
            for b in bullets[1:]:
                p = tf.add_paragraph()
                p.text = b
            for p in tf.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(14)
                    r.font.name = "SimSun"
        slide.notes_slide.notes_text_frame.text = notes
        return slide

    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "光催化降解有机污染物的机理研究"
    s.placeholders[1].text = "张三 · 北京化工大学化学工程学院 · 2026 年 12 月"
    s.notes_slide.notes_text_frame.text = "开场：介绍研究背景与汇报结构。"

    add("研究背景与问题", [
        "有机染料废水排放量大、色度高，传统生化法难以彻底矿化",
        "光催化可在常温常压下产生羟基自由基，降解效率高",
        "核心问题：可见光响应弱、光生载流子复合快（图 1）",
        "本研究目标：构建异质结提升电荷分离效率",
    ], "对应论文引言第 1–2 段；图 1 为机理示意图。")

    # Overflowing slide: many long bullets that cannot fit 16:9 body
    # area at readable size -> must split, not shrink below floor.
    add("实验方法", [
        "催化剂制备：采用水热法合成 BiVO4/g-C3N4 异质结，分别称取前驱体溶于去离子水，180 °C 水热反应 12 h，洗涤干燥后研磨过筛",
        "表征手段：XRD 确定物相，SEM/TEM 观察形貌，XPS 分析表面元素价态，UV-Vis DRS 测定带隙，PL 与光电流测试载流子分离",
        "降解实验：50 mg 催化剂分散于 100 mL 10 mg/L 亚甲基蓝溶液，暗吸附 30 min 达平衡后开启 300 W 氙灯（λ > 420 nm）",
        "取样分析：每 20 min 取样 3 mL，离心后用紫外可见分光光度计在 664 nm 处测吸光度，计算降解率与一级动力学常数",
        "对照实验：单独 BiVO4、单独 g-C3N4、物理混合样与空白光照四组平行，每组重复三次取平均值并报告标准差",
        "稳定性测试：循环使用五次，每次回收后洗涤干燥称重，比较降解率变化并复测 XRD 以确认结构稳定性",
        "自由基捕获：分别加入异丙醇、草酸铵与对苯醌作为羟基自由基、空穴与超氧自由基的捕获剂，判断主要活性物种",
        "数据处理：动力学拟合采用 ln(C0/C) = kt，报告 R²；显著性检验采用单因素方差分析，p < 0.05 视为显著",
        "溶液配制：亚甲基蓝母液浓度 100 mg/L，避光保存于棕色瓶，使用前稀释至工作浓度并用标准曲线校准吸光度与浓度的线性关系",
        "pH 影响：在 pH 3、5、7、9、11 五个条件下重复降解实验，用稀盐酸与氢氧化钠调节，记录初始与终了 pH 以评估适用范围",
        "离子干扰：分别加入氯离子、硫酸根、碳酸根与腐殖酸，模拟实际废水基质，考察共存物质对降解速率的抑制或促进作用",
        "矿化程度：除脱色率外同步测定总有机碳 TOC，区分染料发色团破坏与彻底矿化，避免仅凭颜色消失高估处理效果",
    ], "方法细节对应论文第 2 节；强调对照组设计。")

    s = add("降解性能结果", [
        "异质结 120 min 降解率达 96.2%，为纯 BiVO4 的 2.3 倍（图 2）",
        "一级动力学常数 k = 0.0271 min⁻¹，R² = 0.993",
    ], "数据来自论文表 2 与图 2；注意报告误差棒含义。")
    data = CategoryChartData()
    data.categories = ["BiVO4", "g-C3N4", "物理混合", "异质结"]
    data.add_series("降解率 (%)", (41.5, 55.8, 63.4, 96.2))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5.2),
                       Inches(2.2), Inches(4.4), Inches(3.3), data)
    cap = s.shapes.add_textbox(Inches(5.2), Inches(5.6), Inches(4.4),
                               Inches(0.4))
    cap.text_frame.text = "图 2 不同催化剂对亚甲基蓝的降解率"

    s = add("表征结果汇总", ["带隙由 2.42 eV 收窄至 2.18 eV，可见光吸收增强"],
            "表格数据对应论文表 1。")
    gf = s.shapes.add_table(4, 3, Inches(1), Inches(2.6), Inches(7),
                            Inches(1.8))
    rows = [["样品", "带隙 (eV)", "比表面积 (m²/g)"],
            ["BiVO4", "2.42", "12.6"],
            ["g-C3N4", "2.70", "68.3"],
            ["异质结", "2.18", "45.9"]]
    for r in range(4):
        for c in range(3):
            gf.table.cell(r, c).text = rows[r][c]

    s = add("机理示意", ["Z 型异质结保留强氧化还原电位（图 1）"],
            "讲解电荷转移路径。")
    # 1x1 transparent PNG generated in-memory (demo picture).
    import base64
    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8"
        "Xw8AAwMCAO+ip1sAAAAASUVORK5CYII=")
    s.shapes.add_picture(io.BytesIO(png), Inches(5.5), Inches(2),
                         Inches(3.6), Inches(2.4))
    cap = s.shapes.add_textbox(Inches(5.5), Inches(4.5), Inches(3.6),
                               Inches(0.4))
    cap.text_frame.text = "图 1 Z 型异质结电荷转移机理示意图"

    add("结论与展望", [
        "异质结构建显著提升可见光降解效率与稳定性",
        "主要活性物种为超氧自由基与空穴",
        "后续：拓展至实际废水体系与连续流反应器验证",
        "局限：长期运行中催化剂回收损失尚未定量",
    ], "结论对应论文第 4 节；主动说明局限。")
    prs.save(path)


def make_template(path: str) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    master = prs.slide_masters[0]
    # python-pptx cannot add shapes to a master directly; build the
    # shape on a scratch slide and move its element into the master.
    scratch = prs.slides.add_slide(prs.slide_layouts[6])
    band = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0),
                                    Inches(0), prs.slide_width,
                                    Inches(0.18))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor.from_string("1F3864")
    band.line.fill.background()
    band.shadow.inherit = False
    master.shapes._spTree.append(band._element)
    # remove scratch slide (id list entry + part relationship, else
    # the saved package contains a duplicate slide part)
    from pptx.oxml.ns import qn
    sld_id_lst = prs.slides._sldIdLst
    first = list(sld_id_lst)[0]
    prs.part.drop_rel(first.get(qn("r:id")))
    sld_id_lst.remove(first)
    # Style layout title/body placeholders so inheritance is visible.
    for layout in prs.slide_layouts:
        for sh in layout.placeholders:
            if not sh.has_text_frame:
                continue
            tf = sh.text_frame
            if not tf.paragraphs[0].runs:
                run = tf.paragraphs[0].add_run()
                run.text = ""
            for p in tf.paragraphs:
                for r in p.runs:
                    r.font.name = "Calibri"
                    r.font.color.rgb = RGBColor.from_string("1F3864")
    # One sample slide so the file also reads as a template deck;
    # adapt_deck.py removes template slides before migrating.
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "模板标题示例"
    s.placeholders[1].text = "副标题示例"
    prs.save(path)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "/tmp/demo"
    os.makedirs(out, exist_ok=True)
    make_source(os.path.join(out, "source.pptx"))
    make_template(os.path.join(out, "template.pptx"))
    print(f"demo decks -> {out}/source.pptx, {out}/template.pptx")
