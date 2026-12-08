#!/usr/bin/env python3
"""生成实验四 Word 实验报告。"""
from pathlib import Path
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Inches

BASE = Path(__file__).resolve().parent
FIG = BASE / "figures"
OUT = BASE / "202400390046-周文祺-实验四.docx"
FONT_CN = "宋体"
FONT_EN = "Times New Roman"


def set_run_font(run, size=12, bold=None, name_cn=FONT_CN, name_en=FONT_EN):
    run.font.name = name_en
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), name_en)
    rfonts.set(qn("w:hAnsi"), name_en)
    rfonts.set(qn("w:eastAsia"), name_cn)
    rfonts.set(qn("w:cs"), name_cn)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=100, bottom=80, end=100):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in [("top", top), ("start", start), ("bottom", bottom), ("end", end)]:
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table, color="B7C3D0", size="6"):
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), size)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def shade_paragraph(paragraph, fill="F4F6F8"):
    p_pr = paragraph._p.get_or_add_pPr()
    shd = p_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        p_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def border_paragraph(paragraph, color="D0D7DE"):
    p_pr = paragraph._p.get_or_add_pPr()
    pbdr = p_pr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        p_pr.append(pbdr)
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "4")
        el.set(qn("w:color"), color)
        pbdr.append(el)


def style_setup(doc):
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.9)
    sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)
    sec.header_distance = Cm(0.9)
    sec.footer_distance = Cm(0.9)

    normal = doc.styles["Normal"]
    normal.font.name = FONT_EN
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal._element.rPr.rFonts.set(qn("w:ascii"), FONT_EN)
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), FONT_EN)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_CN)
    normal._element.rPr.rFonts.set(qn("w:cs"), FONT_CN)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    for name, size in (("Title", 18), ("Heading 1", 14)):
        st = doc.styles[name]
        st.font.name = FONT_EN
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        st._element.rPr.rFonts.set(qn("w:ascii"), FONT_EN)
        st._element.rPr.rFonts.set(qn("w:hAnsi"), FONT_EN)
        st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_CN)
        st._element.rPr.rFonts.set(qn("w:cs"), FONT_CN)
        st.paragraph_format.space_before = Pt(7 if name == "Heading 1" else 0)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        st.paragraph_format.line_spacing = 1.25
        st.paragraph_format.keep_with_next = True
        p_pr = st.element.get_or_add_pPr()
        for border in p_pr.xpath("./w:pBdr/w:bottom"):
            border.set(qn("w:val"), "nil")

    cap = doc.styles["Caption"]
    cap.font.name = FONT_EN
    cap.font.size = Pt(10.5)
    cap.font.color.rgb = RGBColor(55, 55, 55)
    cap._element.rPr.rFonts.set(qn("w:ascii"), FONT_EN)
    cap._element.rPr.rFonts.set(qn("w:hAnsi"), FONT_EN)
    cap._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_CN)
    cap._element.rPr.rFonts.set(qn("w:cs"), FONT_CN)
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(1)
    cap.paragraph_format.space_after = Pt(3)
    cap.paragraph_format.line_spacing = 1.0
    cap.paragraph_format.keep_with_next = False


def add_page_number(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run("- ")
    set_run_font(run, 9)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    p._p.append(fld)
    run = p.add_run(" -")
    set_run_font(run, 9)


def para(doc, text="", first_line=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
         size=12, bold=False, space_before=0, space_after=0, keep=False):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_together = keep
    if first_line:
        p.paragraph_format.first_line_indent = Pt(24)
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold)
    return p


def heading(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True)
    return p


def add_caption(doc, text):
    p = doc.add_paragraph(style="Caption")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run_font(r, size=10.5)
    return p


def add_picture(doc, path, width_in, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Inches(width_in))
    add_caption(doc, caption)


def add_code(doc, code, size=8.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0.3)
    p.paragraph_format.right_indent = Cm(0.2)
    p.paragraph_format.keep_together = True
    shade_paragraph(p)
    border_paragraph(p)
    for i, line in enumerate(code.strip("\n").splitlines()):
        r = p.add_run(line)
        set_run_font(r, size=size, name_cn=FONT_CN, name_en="Menlo")
        if i < len(code.strip("\n").splitlines()) - 1:
            r.add_break()
    return p


def add_table(doc, headers, rows, widths=None, font_size=10.5):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    hdr = table.rows[0]
    hdr.height = Cm(0.65)
    tr_pr = hdr._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)
    for i, text in enumerate(headers):
        cell = hdr.cells[i]
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_shading(cell, "DCE6F1")
        set_cell_margins(cell)
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(text)
        set_run_font(r, size=font_size, bold=True)
        if widths:
            cell.width = Cm(widths[i])
    for ridx, row in enumerate(rows):
        cells = table.add_row().cells
        for i, text in enumerate(row):
            cell = cells[i]
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)
            if ridx % 2 == 1:
                set_cell_shading(cell, "F7F9FB")
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(str(text))
            set_run_font(r, size=font_size)
            if widths:
                cell.width = Cm(widths[i])
    if widths:
        for i, width in enumerate(widths):
            table.columns[i].width = Cm(width)
    return table


def build():
    doc = Document()
    style_setup(doc)
    add_page_number(doc.sections[0])

    # 标题区
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("大数据管理与分析 课程实验报告")
    set_run_font(r, size=18, bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("实验四  并行化数据挖掘算法设计")
    set_run_font(r, size=16, bold=True)

    # 学生信息表
    info = [
        ("实验名称", "并行化数据挖掘算法设计", "实验日期", "2026年12月8日"),
        ("姓名", "周文祺", "学号", "202400390046"),
        ("学院", "人工智能学院", "年级", "大三"),
    ]
    table = doc.add_table(rows=0, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table, color="AEBBCA", size="8")
    widths = [2.5, 5.6, 2.5, 5.5]
    for row in info:
        cells = table.add_row().cells
        for i, text in enumerate(row):
            cell = cells[i]
            cell.width = Cm(widths[i])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell, top=90, bottom=90)
            if i % 2 == 0:
                set_cell_shading(cell, "EAF0F6")
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(text)
            set_run_font(r, size=10.5, bold=(i % 2 == 0))
    for i, width in enumerate(widths):
        table.columns[i].width = Cm(width)

    heading(doc, "一、实验目的")
    para(doc, "本实验希望用一个自己实现的聚类算法，比较“单机串行计算”和“Hadoop 并行计算”两种做法。通过实验掌握 K-Means 的基本过程，理解 Map、Shuffle 和 Reduce 分别做什么，并检查两种实现得到的聚类标签是否完全一致。")
    para(doc, "本次实验选择 K-Means 聚类算法。程序使用二维平面上的 15,000 个点作为自己准备的数据集，单机版使用纯 Python 实现，并行版使用 Hadoop Streaming 实现。")

    heading(doc, "二、实验软件和硬件环境")
    add_table(doc,
              ["项目", "环境说明"],
              [
                  ("计算机", "Apple Silicon Mac（arm64），macOS；单机版与伪分布式 Hadoop 在同一台电脑上运行"),
                  ("Hadoop", "Apache Hadoop 3.5.0，HDFS + YARN 伪分布式模式"),
                  ("Java / Python", "OpenJDK 17.0.20；Python 3.12"),
                  ("主要工具", "Hadoop Streaming、纯 Python、Pillow（只用于画图）"),
                  ("数据规模", "15,000 条二维点，CSV 格式，3 个簇，每簇 5,000 条"),
              ],
              widths=[3.2, 13.0], font_size=10.5)
    add_caption(doc, "表 1  实验环境")

    heading(doc, "三、实验原理和方法")
    para(doc, "K-Means 的基本思想是：先给出 K 个初始中心，然后反复做“分配样本”和“更新中心”两件事。每个点分配给距离最近的中心；每个簇再把本簇所有点的坐标求平均，得到新的中心。当中心基本不再变化时，算法停止。")
    para(doc, "本实验使用平方欧氏距离：距离² = (x - cₓ)² + (y - cᵧ)²。取 K=3，最大迭代次数设为 20，停止条件是相邻两轮所有中心坐标的绝对变化量之和小于 1e-9。")

    para(doc, "并行版把每轮迭代拆成一个 MapReduce 作业。Map 阶段让每个数据分片自己计算样本属于哪个簇，并输出“簇号、1、x、y”；Shuffle 阶段自动把相同簇号的数据送到同一个 Reduce；Reduce 阶段累加样本数量和坐标和，再除以数量得到新中心。主程序把新中心写入 centers.txt，再启动下一轮作业。")
    add_picture(doc, FIG / "mapreduce_workflow.png", 6.55, "图 1  Hadoop Streaming 并行 K-Means 计算流程")

    heading(doc, "四、实验步骤")
    para(doc, "1. 生成数据。用固定随机种子 202400390046 生成 3 个二维簇，每簇 5,000 个点，结果保存为 data/points.csv。")
    add_code(doc, """
random.seed(202400390046)
centers = [(5, 5), (20, 18), (35, 30)]
for (cx, cy) in centers:
    for _ in range(5000):
        x = cx + random.randint(-4, 4)
        y = cy + random.randint(-4, 4)
        writer.writerow([point_id, x, y])
""")

    para(doc, "2. 完成单机版。按顺序读取 points.csv，计算每个点到三个中心的距离，更新中心，直到满足停止条件。为了后面能和并行版比较，单机版也使用相同的初始中心和相同的编号规则。")
    para(doc, "3. 完成并行版。先把 points.csv 上传到 HDFS，再用 Hadoop Streaming 提交 MapReduce 作业。Map 和 Reduce 的输入输出都是普通文本，所以可以直接用 Python 编写。")
    add_code(doc, """
# Map：把每条样本分到最近的中心
distances = [(x-cx)**2 + (y-cy)**2 for cx, cy in centers]
label = min(range(len(centers)), key=lambda i: distances[i])
print(f"{label}\\t1\\t{x}\\t{y}")

# Reduce：按簇累加数量与坐标和，再求平均值
for line in sys.stdin:
    key, one, x, y = line.strip().split("\\t")
    count += int(one)
    sum_x += float(x)
    sum_y += float(y)
print(f"{current_key}\\t{count}\\t{sum_x/count:.10f}\\t{sum_y/count:.10f}")
""")

    para(doc, "4. 运行和比较。主程序共提交 2 次中心更新作业和 1 次最终标签分配作业；全部结束后下载 part-00000，按样本 id 排序，再用 compare_results.py 与单机版逐条比较。")

    heading(doc, "五、实验结果与分析")
    para(doc, "单机版和并行版都运行了 2 轮后收敛。两种实现得到的最终中心完全相同，三个簇的大小也完全相同。具体数据如下。")
    add_table(doc,
              ["指标", "单机版", "Hadoop 并行版"],
              [
                  ("样本总数", "15,000", "15,000"),
                  ("迭代次数", "2", "2"),
                  ("最终中心", "(4.9746, 5.0490)\n(20.0594, 18.0136)\n(34.9470, 29.9676)", "完全相同"),
                  ("各簇数量", "[5000, 5000, 5000]", "[5000, 5000, 5000]"),
                  ("运行时间", "0.018 秒", "45.098 秒"),
                  ("相同标签数", "—", "15,000 / 15,000（100%）"),
              ],
              widths=[3.0, 7.3, 5.9], font_size=10.5)
    add_caption(doc, "表 2  两种实现的结果对比")

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(FIG / "baseline_clusters.png"), width=Inches(3.0))
    p.add_run("  ")
    p.add_run().add_picture(str(FIG / "parallel_clusters.png"), width=Inches(3.0))
    add_caption(doc, "图 2  左：单机版聚类结果；右：Hadoop 并行版聚类结果")

    add_picture(doc, FIG / "runtime_compare.png", 4.9, "图 3  两种实现的运行时间对比")

    para(doc, "从图 2 可以看出，两种实现把三个区域中的点分到了相同的三个簇，图中的黑色叉号是最终中心。compare_results.py 的检查结果是：15,000 个样本中有 15,000 个标签相同，不同标签为 0，一致率为 100%，因此可以认为两种结果完全一致。")
    para(doc, "并行版运行时间约为 45 秒，比单机版的 0.018 秒慢很多。这并不是因为并行算法写错了，而是因为本实验的数据量很小，而且伪分布式 Hadoop 每次作业都要启动 ApplicationMaster、容器和 JVM，还要经过 HDFS 读写与 Shuffle。对于小数据，这些固定开销远大于计算本身；如果数据规模很大，并行计算的优势才会更明显。")

    heading(doc, "六、实验过程中遇到的问题及处理")
    qa = [
        ("问题 1：第一次提交作业时，Map 任务报“could not convert string to float: 'x'”，应该怎样处理？",
         "原因是 points.csv 的第一行是表头 id,x,y，程序把它当成了普通数据。解决方法是让 Map 读到表头时直接跳过。修改后作业中的 Map 输入记录为 15,001 条，Map 输出记录为 15,000 条，说明表头已经被正确过滤。"),
        ("问题 2：伪分布式环境下内存不够时怎么办？",
         "第一次运行时，NodeManager 的总内存设置为 2,048 MB，而 ApplicationMaster 也需要 2,048 MB，导致没有内存再启动 Map 容器。把 NodeManager 可用内存调整为 6,144 MB，并把 ApplicationMaster、Map、Reduce 的内存分别设置为 1,024 MB、512 MB、512 MB 后，作业可以正常启动。"),
        ("问题 3：怎样保证并行版和单机版的结果完全一致？",
         "两种实现使用同样的三个初始中心、同样的平方欧氏距离、同样的 K 值和停止条件；距离相同时都取编号较小的簇；最后再按中心坐标从小到大重新编号。这样不仅聚类结果一致，输出标签的编号也一致。"),
    ]
    for q, a in qa:
        p = para(doc, q, first_line=False, bold=True, space_before=2)
        p.paragraph_format.keep_with_next = True
        para(doc, "答：" + a)

    heading(doc, "七、结论分析与体会")
    para(doc, "通过这次实验，我完成了一个可以实际运行的并行 K-Means：单机版负责提供对照结果，Hadoop 版把每轮“分配样本”和“更新中心”拆成 MapReduce 任务。最终 15,000 个样本的标签完全一致，说明本实验的并行化思路是可行的。")
    para(doc, "我也认识到，并行程序不一定在任何数据规模上都更快。Hadoop 更适合数据量较大、计算可以拆分的情况；如果数据很小，启动和管理分布式作业的额外开销会非常明显。以后如果继续改进，可以增加数据量、使用 Combiner 减少 Shuffle 数据，或者把迭代过程放到 Spark 中减少重复启动作业的开销。")

    section8 = heading(doc, "八、实验代码与 GitHub 仓库")
    section8.paragraph_format.page_break_before = True
    intro8 = para(doc, "完整代码、数据生成脚本、Hadoop 配置文件、运行结果和本报告都已整理在项目目录中。主要文件如下：")
    intro8.paragraph_format.keep_with_next = True
    add_code(doc, """
code/generate_data.py     生成 15,000 条二维数据
code/baseline_kmeans.py   单机版 K-Means
code/mapper_update.py     Map：分簇并输出局部统计
code/reducer_update.py    Reduce：汇总并计算新中心
code/mapper_assign.py     用最终中心生成标签
code/run_parallel.py      提交 Hadoop Streaming 作业
code/compare_results.py   检查两种结果是否完全一致
code/plot_results.py      绘制聚类图与运行时间图
""", size=8.5)
    para(doc, "GitHub 仓库链接：https://github.com/13075306205/experiment4-parallel-kmeans", first_line=False)
    para(doc, "说明：完整代码、实验数据、结果图片和本报告都已整理到上述公开 GitHub 仓库，便于查看和下载。", first_line=False, size=10.5)

    doc.save(OUT)
    print("已生成", OUT)


if __name__ == "__main__":
    build()
