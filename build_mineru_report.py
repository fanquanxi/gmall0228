from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


OUT = Path(__file__).with_name("元启智能体开发平台_MinerU_OCR测试报告_待补充结果.docx")
TODAY = date.today().isoformat()


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if edge in kwargs:
            edge_data = kwargs.get(edge)
            tag = "w:{}".format(edge)
            element = borders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                borders.append(element)
            for key in ["val", "sz", "space", "color"]:
                if key in edge_data:
                    element.set(qn("w:{}".format(key)), str(edge_data[key]))


def set_cell_text(cell, text, bold=False, color=None, size=9, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(str(text))
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = "宋体"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_table_width(table, widths=None):
    table.autofit = False
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                if i < len(row.cells):
                    row.cells[i].width = Cm(width)


def make_table(doc, headers, rows, widths=None, font_size=8.5):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for i, header in enumerate(headers):
        set_cell_text(table.rows[0].cells[i], header, bold=True, color="FFFFFF", size=font_size, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_shading(table.rows[0].cells[i], "4472C4")
    for ridx, row in enumerate(rows):
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_text(cells[i], value, size=font_size)
            if ridx % 2 == 1:
                set_cell_shading(cells[i], "F2F6FC")
    border = {"val": "single", "sz": "4", "space": "0", "color": "B7C9E2"}
    for row in table.rows:
        for cell in row.cells:
            set_cell_border(cell, top=border, bottom=border, left=border, right=border)
    set_table_width(table, widths)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return table


def set_run_font(run, font="宋体", size=10.5, bold=False, color=None):
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def add_para(doc, text="", style=None, bold_prefix=None, align=None, size=10.5, color=None):
    p = doc.add_paragraph(style=style)
    if align is not None:
        p.alignment = align
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_after = Pt(5)
    if bold_prefix and text.startswith(bold_prefix):
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, bold=True, size=size, color=color)
        r2 = p.add_run(text[len(bold_prefix):])
        set_run_font(r2, size=size, color=color)
    else:
        r = p.add_run(text)
        set_run_font(r, size=size, color=color)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6)
    p.paragraph_format.space_after = Pt(5)
    r = p.add_run(text)
    set_run_font(r, font="黑体", size=15 if level == 1 else 12.5, bold=True, color="1F1F1F")
    return p


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run("第 ")
    set_run_font(run, size=9, color="666666")
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rpr.append(sz)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    paragraph._p.append(fld)
    run2 = paragraph.add_run(" 页")
    set_run_font(run2, size=9, color="666666")


def add_checkbox_line(doc, items):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    for idx, item in enumerate(items):
        r = p.add_run(("☐ " if idx == 0 else "    ☐ ") + item)
        set_run_font(r, size=10.5)
    return p


def add_toc_lines(doc):
    add_heading(doc, "目 录", 1)
    lines = [
        ("1", "概述"),
        ("2", "数据统计"),
        ("2.1", "人力投入"),
        ("2.2", "用例通过率统计"),
        ("2.3", "问题单分类统计"),
        ("3", "遗留Bug情况"),
        ("4", "测试风险"),
        ("5", "测试对象评估"),
        ("6", "测试结论"),
        ("7", "附录"),
    ]
    for number, title in lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.7 if "." in number else 0)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(f"{number}    {title}    待更新")
        set_run_font(r, size=10.5)
    add_para(doc, "说明：本报告已按模板目录生成。执行结果、实际数据、缺陷编号和最终结论请在测试完成后补充。", color="7F6000", size=9.5)
    doc.add_page_break()


def build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.4)
    sec.right_margin = Cm(2.0)

    styles = doc.styles
    styles["Normal"].font.name = "宋体"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    styles["Normal"].font.size = Pt(10.5)
    for sname in ["Heading 1", "Heading 2", "Heading 3"]:
        styles[sname].font.name = "黑体"
        styles[sname]._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")

    footer = sec.footer.paragraphs[0]
    add_page_number(footer)

    # Cover
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(60)
    r = p.add_run("元启智能体开发平台")
    set_run_font(r, font="黑体", size=18, bold=True, color="1F4E79")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(22)
    r = p.add_run("MinerU OCR 兜底能力测试报告")
    set_run_font(r, font="黑体", size=22, bold=True)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(12)
    r = p.add_run("版本：V1.0（测试结果待补充）")
    set_run_font(r, size=12, color="7F6000")
    doc.add_paragraph("\n")
    cover_rows = [
        ("作者", "待填写"),
        ("日期", TODAY),
        ("状态", "[√] DRAFT    [ ] MODIFY    [ ] RELEASE"),
        ("文档编号", "MQ-OCR-TEST-V1.0"),
    ]
    make_table(doc, ["项目", "内容"], cover_rows, [4.0, 11.8], font_size=10)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(100)
    r = p.add_run("内部测试资料")
    set_run_font(r, size=10, color="666666")
    doc.add_page_break()

    add_heading(doc, "版本历史", 1)
    make_table(doc, ["版本", "修订说明", "修订人/日期", "批准人/日期"], [
        ("V1.0", "新建MinerU OCR兜底能力测试报告，建立测试范围、方法和结果填充模板", "待填写", "待填写"),
    ], [2.0, 8.8, 3.5, 3.5], font_size=9)
    doc.add_page_break()
    add_toc_lines(doc)

    # 1 Overview
    add_heading(doc, "1 概述", 1)
    add_heading(doc, "1.1 项目背景", 2)
    add_para(doc, "元启智能体开发平台目前在应用2.0、知识库和流程编排等模块中使用OCR能力，用于解析投标文件、合同文件及其他PDF文档。现有OCR服务采用合合OCR，存在服务成本和外部依赖问题。本项目计划引入开源文档解析引擎MinerU，作为合合OCR异常、超时或结果不可用时的兜底能力。")
    add_para(doc, "本测试报告用于验证MinerU从部署、接口调用、平台接入、业务可用性、解析质量、性能稳定性到兜底切换的完整能力。报告初稿保留测试结果和缺陷统计的填写位置，实际执行后应以原始测试记录为准。")

    add_heading(doc, "1.2 测试目的", 2)
    for item in [
        "验证MinerU服务能够稳定部署、启动、升级和恢复。",
        "验证PDF文本、版面、表格、页码和阅读顺序等解析结果。",
        "验证应用2.0、知识库、流程编排三类业务场景的接入和结果消费。",
        "验证合合OCR失败时，MinerU能够按规则正确触发并完成兜底。",
        "对比合合OCR与MinerU的质量、耗时、吞吐、稳定性和资源成本。",
        "为MinerU是否上线、限制上线或暂不上线提供客观依据。",
    ]:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(item)
        set_run_font(r, size=10.5)

    add_heading(doc, "1.3 测试范围", 2)
    make_table(doc, ["范围", "测试内容", "是否纳入"], [
        ("部署能力", "模型加载、健康检查、重启恢复、资源占用、日志监控", "是"),
        ("OCR接口", "输入校验、同步/异步、超时、重试、幂等、结果格式", "是"),
        ("应用2.0", "投标助手、合同助手的上传、解析、问答、字段抽取、页码引用", "是"),
        ("知识库", "解析、切分、向量化、检索、问答和原文引用", "是"),
        ("流程编排", "OCR节点、上下游传递、重试、分支、并发和恢复", "是"),
        ("兜底链路", "合合成功、超时、异常、空结果、低质量及双失败场景", "是"),
        ("安全合规", "文件落盘、数据出网、日志脱敏、开源许可证和依赖", "是"),
    ], [3.0, 11.0, 2.5])

    add_heading(doc, "1.4 测试类型", 2)
    add_para(doc, "功能测试、接口测试、集成测试、兼容性测试、性能测试、稳定性测试、故障恢复测试、安全与合规检查、对比测试。")

    add_heading(doc, "1.5 测试数据说明", 2)
    add_para(doc, "建议准备200～500份PDF样本，业务样本不少于50%，覆盖电子PDF、扫描PDF、投标文件、合同文件、复杂表格、图文混排、超长文档及异常文件。对正文、关键字段、表格、页码和阅读顺序建立人工真值，作为质量对比依据。")
    make_table(doc, ["数据类别", "建议占比", "重点关注"], [
        ("普通电子PDF", "20%", "文本完整性、段落顺序、页码"),
        ("扫描型PDF", "25%", "字符识别、清晰度适应性"),
        ("投标/合同文件", "30%", "关键字段、表格、原文定位"),
        ("复杂版面和表格", "15%", "阅读顺序、行列结构、合并单元格"),
        ("超长及异常文件", "10%", "耗时、内存、错误处理、恢复能力"),
    ], [5.0, 3.0, 8.5])

    add_heading(doc, "1.6 测试环境", 2)
    add_para(doc, "以下环境信息需在实际测试前补充，并固定版本和配置，确保合合OCR与MinerU使用同一批测试样本。")
    make_table(doc, ["环境类别", "资源项", "实际配置/版本"], [
        ("MinerU服务", "部署方式", "待填写"),
        ("MinerU服务", "CPU/GPU/显存/内存", "待填写"),
        ("MinerU服务", "操作系统、容器运行时、模型版本", "待填写"),
        ("平台服务", "应用2.0、知识库、流程编排版本", "待填写"),
        ("依赖服务", "对象存储、消息队列、数据库、向量库", "待填写"),
        ("网络", "内网、带宽、超时及限流配置", "待填写"),
        ("监控", "日志、指标、链路追踪和告警配置", "待填写"),
    ], [4.0, 5.0, 7.5])

    add_heading(doc, "1.7 项目人员与测试周期", 2)
    make_table(doc, ["角色", "人员", "职责"], [
        ("项目负责人", "待填写", "协调资源、确认上线决策"),
        ("产品负责人", "待填写", "确认业务范围和验收标准"),
        ("开发负责人", "待填写", "部署、接口和问题修复"),
        ("测试负责人", "待填写", "测试设计、执行、结果分析和报告"),
        ("测试参与人", "待填写", "样本整理、标注、执行和复核"),
        ("测试时间", "待填写", "开始日期至结束日期"),
        ("测试地点", "待填写", "测试环境所在位置"),
    ], [4.0, 4.0, 8.5])

    # 2 Statistics
    add_heading(doc, "2 数据统计", 1)
    add_para(doc, "本章用于汇总测试投入、用例执行和缺陷数据。当前为报告初稿，所有统计数据在测试执行完成后补充。")
    add_heading(doc, "2.1 人力投入", 2)
    make_table(doc, ["投入项", "测试人员", "计划工作量（人天）", "实际工作量（人天）", "备注"], [
        ("测试需求分析", "待填写", "待填写", "待填写", "待补充"),
        ("测试计划/方案", "待填写", "待填写", "待填写", "待补充"),
        ("测试数据整理与标注", "待填写", "待填写", "待填写", "待补充"),
        ("测试用例设计", "待填写", "待填写", "待填写", "待补充"),
        ("测试环境部署", "待填写", "待填写", "待填写", "待补充"),
        ("测试执行", "待填写", "待填写", "待填写", "待补充"),
        ("测试结果分析", "待填写", "待填写", "待填写", "待补充"),
        ("测试报告", "待填写", "待填写", "待填写", "待补充"),
        ("合计", "待填写", "待填写", "待填写", "待补充"),
    ], [4.2, 3.0, 3.1, 3.1, 3.1])

    add_heading(doc, "2.2 用例通过率统计", 2)
    make_table(doc, ["测试范围", "用例总数", "通过数", "未通过数", "未测数", "阻塞数", "通过率", "备注"], [
        ("部署与健康检查", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
        ("OCR接口", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
        ("应用2.0", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
        ("知识库", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
        ("流程编排", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
        ("兜底链路", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
        ("性能与稳定性", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
        ("合计", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待补充"),
    ], [3.0, 1.8, 1.7, 1.7, 1.7, 1.7, 1.8, 3.0], font_size=7.6)
    add_para(doc, "通过率计算公式：通过率 = 通过用例数 ÷（用例总数 - 未测用例数）× 100%。对于阻塞用例，应在备注中注明阻塞原因和后续安排。", size=9.5, color="7F6000")

    add_heading(doc, "2.3 问题单分类统计", 2)
    add_para(doc, "问题单统计应以缺陷管理系统或测试问题清单为准，缺陷编号保持唯一并可追溯到测试用例。")
    add_para(doc, "2.3.1 按严重级别统计", bold_prefix="2.3.1")
    make_table(doc, ["致命", "严重", "一般", "轻微", "建议", "合计"], [("待填写", "待填写", "待填写", "待填写", "待填写", "待填写")], [2.5] * 6)
    add_para(doc, "2.3.2 按问题类型统计", bold_prefix="2.3.2")
    make_table(doc, ["功能", "接口", "解析质量", "性能", "稳定性", "安全", "体验", "合计"], [("待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写")], [2.0] * 8, font_size=8)
    add_para(doc, "2.3.3 按问题状态统计", bold_prefix="2.3.3")
    make_table(doc, ["未解决", "打回", "挂起", "已解决", "打开合计", "关闭合计"], [("待填写", "待填写", "待填写", "待填写", "待填写", "待填写")], [2.5] * 6)
    add_para(doc, "2.3.4 按问题根源统计", bold_prefix="2.3.4")
    make_table(doc, ["需求类", "设计类", "部署类", "编码类", "数据类", "环境类", "其他", "合计"], [("待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写")], [2.0] * 8, font_size=8)
    add_para(doc, "2.3.5 测试执行阶段统计", bold_prefix="2.3.5")
    make_table(doc, ["阶段", "发现问题数", "已解决", "未解决", "备注"], [
        ("部署验证", "待填写", "待填写", "待填写", "待补充"),
        ("接口测试", "待填写", "待填写", "待填写", "待补充"),
        ("业务接入测试", "待填写", "待填写", "待填写", "待补充"),
        ("性能稳定性测试", "待填写", "待填写", "待填写", "待补充"),
    ], [4.0, 3.0, 3.0, 3.0, 3.5])

    # 3 Bugs
    add_heading(doc, "3 遗留Bug情况", 1)
    add_para(doc, "本章记录测试结束时仍未关闭的问题。若无遗留问题，应填写“无”；若存在遗留问题，应说明影响范围、规避措施和后续解决计划。")
    make_table(doc, ["序号", "BugID", "缺陷描述", "影响程度", "后续解决措施", "当前规避方法", "状态"], [
        ("1", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写"),
        ("2", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写"),
        ("3", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写"),
    ], [1.0, 2.0, 5.0, 2.2, 3.2, 3.2, 1.8], font_size=7.8)

    # 4 Risks
    add_heading(doc, "4 测试风险", 1)
    add_para(doc, "测试风险主要来自测试环境、样本数据、技术方案、测试进度和人员投入等方面。风险项应在测试开始前识别，在测试执行过程中持续更新。")
    add_para(doc, "4.1 测试风险总结", bold_prefix="4.1")
    make_table(doc, ["序号", "风险描述", "相关人", "优先级", "概率", "规避措施", "成效"], [
        ("1", "MinerU版本、模型或依赖变化导致测试结果不可复现", "开发、测试", "高", "待评估", "固定镜像、模型和配置，记录版本摘要", "待填写"),
        ("2", "业务PDF样本不足，无法覆盖真实复杂文档", "产品、测试", "高", "待评估", "补充脱敏业务样本并建立人工真值", "待填写"),
        ("3", "表格、扫描件或关键字段质量不达标", "开发、测试", "高", "待评估", "增加专项样本，按关键字段单独验收", "待填写"),
        ("4", "GPU、内存或磁盘资源不足导致服务不稳定", "运维、开发", "中", "待评估", "压测前做容量评估并配置限流和告警", "待填写"),
        ("5", "合合与MinerU输出格式不一致，影响下游处理", "开发、测试", "高", "待评估", "增加统一适配层和结果格式校验", "待填写"),
    ], [1.0, 5.0, 2.4, 1.6, 1.6, 4.8, 1.8], font_size=7.5)
    add_para(doc, "4.2 下一阶段可能存在的测试风险", bold_prefix="4.2")
    make_table(doc, ["序号", "风险描述", "相关人", "优先级", "概率", "规避措施"], [
        ("1", "上线后文档类型变化，现有样本不能代表全部生产流量", "产品、测试", "待评估", "待评估", "上线后持续采样并定期回归"),
        ("2", "实际并发高于压测并发，导致排队或超时", "运维、开发", "待评估", "待评估", "设置限流、队列长度和降级策略"),
        ("3", "开源许可证、模型权重或第三方依赖存在合规要求", "法务、开发", "待评估", "待评估", "上线前完成许可证和依赖清单审核"),
    ], [1.0, 5.5, 2.5, 1.6, 1.6, 4.2], font_size=7.7)

    # 5 Evaluation
    add_heading(doc, "5 测试对象评估", 1)
    add_para(doc, "本章应结合测试数据、缺陷和性能结果进行整体评价。当前内容为评价维度和填写提示，不代表最终测试结论。")
    evaluations = [
        ("5.1 基本功能评估", "评价部署、接口、三类平台场景和兜底链路是否完整可用。重点关注文件是否能成功解析、结果是否能被下游消费、错误是否可追踪。\n测试结果：待补充。"),
        ("5.2 性能评估", "评价不同页数、文件类型和并发条件下的P50/P95/P99耗时、吞吐、成功率、队列等待和资源占用，并与合合OCR基线比较。\n测试结果：待补充。"),
        ("5.3 稳定性评估", "评价连续运行、突发流量、服务重启、模型加载失败、磁盘不足和GPU不可用等情况下的稳定性及恢复能力。\n测试结果：待补充。"),
        ("5.4 易用性评估", "评价管理员部署和排障难度、业务人员使用体验、错误提示、任务状态、日志可读性和结果引用体验。\n测试结果：待补充。"),
        ("5.5 兼容性与安全评估", "评价不同PDF类型、平台版本、部署方式和依赖服务的兼容性，确认文件和结果不违规出网、日志完成脱敏，开源许可证和依赖已审核。\n测试结果：待补充。"),
        ("5.6 其他评估", "评价资源成本、运维成本、扩展能力和与合合OCR的长期组合策略。\n测试结果：待补充。"),
    ]
    for title, content in evaluations:
        add_heading(doc, title, 2)
        add_para(doc, content)

    # 6 Conclusion
    add_heading(doc, "6 测试结论", 1)
    add_para(doc, "本章需在所有测试完成、缺陷复测结束并完成质量与性能数据分析后填写。结论应明确是否允许上线、上线范围、限制条件和后续改进项。")
    add_heading(doc, "6.1 质量评价", 2)
    add_para(doc, "综合功能通过率、关键字段准确率、表格识别质量、端到端业务成功率、P95耗时、稳定性和遗留缺陷情况，当前评价：待补充。")
    add_heading(doc, "6.2 测试结论", 2)
    add_checkbox_line(doc, ["通过，可以作为合合OCR兜底能力上线", "不通过，需要重大修改后重新测试", "限制上线，仅允许在指定场景使用"])
    add_heading(doc, "6.3 上线建议", 2)
    make_table(doc, ["项目", "结论/限制条件"], [
        ("允许上线范围", "待填写"),
        ("不允许上线范围", "待填写"),
        ("兜底触发条件", "待填写"),
        ("性能限制", "待填写"),
        ("监控和告警要求", "待填写"),
        ("上线后回归周期", "待填写"),
    ], [5.0, 11.0], font_size=9)
    add_heading(doc, "6.4 评审信息", 2)
    make_table(doc, ["角色", "姓名", "日期", "意见"], [
        ("评估人员", "待填写", "待填写", "待填写"),
        ("审核人员", "待填写", "待填写", "待填写"),
        ("项目负责人", "待填写", "待填写", "待填写"),
    ], [4.0, 4.0, 4.0, 4.0], font_size=9)

    # 7 Appendix
    add_heading(doc, "7 附录", 1)
    add_heading(doc, "7.1 测试用例及执行情况", 2)
    add_para(doc, "以下为建议的测试用例目录。执行时请补充实际结果、状态、缺陷编号和证据路径。状态可填写：通过、失败、阻塞、未执行。")
    cases = [
        ("DEP-001", "单页PDF部署冒烟", "服务启动并成功解析单页PDF", "待执行", "待填写", "待填写"),
        ("DEP-002", "模型加载与健康检查", "ready状态正确，版本信息可查", "待执行", "待填写", "待填写"),
        ("DEP-003", "服务重启恢复", "重启后可继续接收任务或明确失败", "待执行", "待填写", "待填写"),
        ("API-001", "普通电子PDF解析", "文本和页码完整", "待执行", "待填写", "待填写"),
        ("API-002", "扫描PDF解析", "文字识别结果可用", "待执行", "待填写", "待填写"),
        ("API-003", "表格PDF解析", "行列结构和单元格内容可用", "待执行", "待填写", "待填写"),
        ("API-004", "异常文件处理", "加密、损坏、空文件返回明确错误", "待执行", "待填写", "待填写"),
        ("API-005", "大文件和超长PDF", "不崩溃，有超时和资源保护", "待执行", "待填写", "待填写"),
        ("APP-001", "投标助手上传与解析", "文件成功进入问答链路", "待执行", "待填写", "待填写"),
        ("APP-002", "投标关键字段问答", "项目名称、报价、参数等回答正确", "待执行", "待填写", "待填写"),
        ("APP-003", "合同助手字段抽取", "双方、金额、日期、期限等字段正确", "待执行", "待填写", "待填写"),
        ("APP-004", "合同原文页码引用", "回答引用正确页面和原文", "待执行", "待填写", "待填写"),
        ("KB-001", "知识库上传解析入库", "文档完整入库且无重复", "待执行", "待填写", "待填写"),
        ("KB-002", "知识库表格内容检索", "表格关键信息可召回", "待执行", "待填写", "待填写"),
        ("KB-003", "知识库问答引用", "答案和页码引用正确", "待执行", "待填写", "待填写"),
        ("FLOW-001", "流程编排OCR节点", "节点可配置并返回结构化结果", "待执行", "待填写", "待填写"),
        ("FLOW-002", "流程失败重试", "失败后按策略重试且不重复入库", "待执行", "待填写", "待填写"),
        ("FLOW-003", "流程超时分支", "超时后进入指定分支", "待执行", "待填写", "待填写"),
        ("FB-001", "合合OCR正常返回", "不调用MinerU", "待执行", "待填写", "待填写"),
        ("FB-002", "合合OCR超时", "自动切换MinerU并完成下游处理", "待执行", "待填写", "待填写"),
        ("FB-003", "合合OCR空结果", "触发MinerU并记录原因", "待执行", "待填写", "待填写"),
        ("FB-004", "两种OCR均失败", "返回明确失败并可人工处理", "待执行", "待填写", "待填写"),
        ("FB-005", "兜底幂等性", "不产生重复任务、重复入库或无限重试", "待执行", "待填写", "待填写"),
        ("Q-001", "与合合OCR质量对比", "按相同样本和真值统计差异", "待执行", "待填写", "待填写"),
        ("PERF-001", "单并发基准测试", "记录不同页数文件耗时和资源", "待执行", "待填写", "待填写"),
        ("PERF-002", "并发负载测试", "记录P95、吞吐和成功率", "待执行", "待填写", "待填写"),
        ("PERF-003", "压力测试", "确认系统饱和点和保护策略", "待执行", "待填写", "待填写"),
        ("PERF-004", "长时间稳定性测试", "无持续内存增长和服务崩溃", "待执行", "待填写", "待填写"),
        ("SEC-001", "数据安全与日志脱敏", "文件不违规出网，日志不泄露原文", "待执行", "待填写", "待填写"),
        ("SEC-002", "开源许可证和依赖检查", "完成合规审核并留存清单", "待执行", "待填写", "待填写"),
    ]
    make_table(doc, ["用例编号", "用例名称", "预期结果", "执行结果", "状态", "缺陷/证据"], cases, [2.0, 4.0, 5.8, 2.2, 1.8, 2.5], font_size=7.3)

    add_heading(doc, "7.2 问题清单", 2)
    make_table(doc, ["问题编号", "发现日期", "问题描述", "严重级别", "责任人", "状态", "备注"], [
        ("待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写"),
        ("待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写"),
        ("待填写", "待填写", "待填写", "待填写", "待填写", "待填写", "待填写"),
    ], [2.0, 2.4, 5.2, 2.0, 2.2, 2.0, 2.0], font_size=7.5)

    add_heading(doc, "7.3 其他附件", 2)
    make_table(doc, ["附件编号", "附件名称", "内容说明", "路径/链接"], [
        ("A-01", "测试数据清单", "文件名、类型、页数、脱敏状态和真值位置", "待填写"),
        ("A-02", "质量对比原始数据", "MinerU、合合OCR与人工真值对比结果", "待填写"),
        ("A-03", "性能测试原始数据", "并发、耗时、吞吐、资源占用和日志", "待填写"),
        ("A-04", "问题单和复测记录", "缺陷详情、修复版本和复测证据", "待填写"),
        ("A-05", "部署及配置清单", "镜像、模型、配置、依赖和许可证", "待填写"),
    ], [2.5, 5.0, 6.0, 2.5], font_size=8.5)

    doc.core_properties.title = "元启智能体开发平台 MinerU OCR 兜底能力测试报告"
    doc.core_properties.subject = "MinerU OCR部署、应用接入、质量、性能和兜底测试"
    doc.core_properties.author = "待填写"
    doc.core_properties.comments = "测试结果待补充"
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
