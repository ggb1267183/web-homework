from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(r"D:\2021010703\web\work")
OUT = ROOT / "package" / "report.docx"

# standard_business_brief 设计令牌
BLUE = "2E74B5"
DARK_BLUE = "1F4D78"
LIGHT_GRAY = "F2F4F7"
INK = RGBColor(38, 43, 49)
MUTED = RGBColor(96, 101, 108)
ACCENT = RGBColor(239, 74, 45)


def set_font(run, size=None, bold=None, color=None, east_asia="Microsoft YaHei"):
    run.font.name = "Calibri"
    r_fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_fonts.set(qn("w:eastAsia"), east_asia)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = color


def set_style_font(style, size, color=None, bold=None):
    style.font.name = "Calibri"
    r_fonts = style._element.get_or_add_rPr().get_or_add_rFonts()
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_fonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    style.font.size = Pt(size)
    if color:
        style.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        style.font.bold = bold


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    prefix = paragraph.add_run("第 ")
    set_font(prefix, 9, color=MUTED)

    field_run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    visible_text = OxmlElement("w:t")
    visible_text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    field_run._r.extend([begin, instruction, separate, visible_text, end])

    suffix = paragraph.add_run(" 页")
    set_font(suffix, 9, color=MUTED)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)
    shading.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=100, start=120, bottom=100, end=120):
    tc_pr = cell._tc.get_or_add_tcPr()
    margins = tc_pr.first_child_found_in("w:tcMar")
    if margins is None:
        margins = OxmlElement("w:tcMar")
        tc_pr.append(margins)

    for tag, value in (
        ("top", top),
        ("start", start),
        ("bottom", bottom),
        ("end", end),
    ):
        node = margins.find(qn(f"w:{tag}"))
        if node is None:
            node = OxmlElement(f"w:{tag}")
            margins.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def apply_table_geometry(table, widths):
    table.autofit = False
    table.allow_autofit = False
    total_width = sum(widths)

    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total_width))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        column = OxmlElement("w:gridCol")
        column.set(qn("w:w"), str(width))
        grid.append(column)

    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Inches(width / 1440)
            tc_w = cell._tc.get_or_add_tcPr().find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                cell._tc.get_or_add_tcPr().append(tc_w)
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)


def format_cell_text(cell, size=10, bold=False, color=INK):
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = 1.08
        for run in paragraph.runs:
            set_font(run, size=size, bold=bold, color=color)


def add_data_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for index, header_text in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = header_text
        set_cell_shading(cell, LIGHT_GRAY)
        format_cell_text(cell, size=10, bold=True)
    set_repeat_table_header(table.rows[0])

    for row_data in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row_data):
            cells[index].text = value
            format_cell_text(cells[index], size=9.5)

    apply_table_geometry(table, widths)
    return table


def add_bullet(doc, text):
    paragraph = doc.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.space_after = Pt(8)
    paragraph.paragraph_format.line_spacing = 1.167
    run = paragraph.add_run(text)
    set_font(run, 11, color=INK)
    return paragraph


def add_label_paragraph(doc, label, text):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(6)
    label_run = paragraph.add_run(label)
    set_font(label_run, 11, bold=True, color=INK)
    text_run = paragraph.add_run(text)
    set_font(text_run, 11, color=INK)
    return paragraph


doc = Document()
section = doc.sections[0]
section.page_width = Inches(8.5)
section.page_height = Inches(11)
section.top_margin = Inches(1)
section.right_margin = Inches(1)
section.bottom_margin = Inches(1)
section.left_margin = Inches(1)
section.header_distance = Inches(0.492)
section.footer_distance = Inches(0.492)

# standard_business_brief 样式
normal = doc.styles["Normal"]
set_style_font(normal, 11)
normal.font.color.rgb = INK
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.1

for name, size, color, before, after in (
    ("Heading 1", 16, BLUE, 16, 8),
    ("Heading 2", 13, BLUE, 12, 6),
    ("Heading 3", 12, DARK_BLUE, 8, 4),
):
    style = doc.styles[name]
    set_style_font(style, size, color=color, bold=True)
    style.paragraph_format.space_before = Pt(before)
    style.paragraph_format.space_after = Pt(after)
    style.paragraph_format.keep_with_next = True

for name in ("List Bullet", "List Number"):
    style = doc.styles[name]
    set_style_font(style, 11)
    style.paragraph_format.left_indent = Inches(0.5)
    style.paragraph_format.first_line_indent = Inches(-0.25)
    style.paragraph_format.space_after = Pt(8)
    style.paragraph_format.line_spacing = 1.167

# memo_masthead 页眉页脚
header = section.header.paragraphs[0]
header.alignment = WD_ALIGN_PARAGRAPH.LEFT
header_run = header.add_run("Web前端技术实训 · 基础实验3")
set_font(header_run, 9, bold=True, color=MUTED)
add_page_number(section.footer.paragraphs[0])

title = doc.add_paragraph()
title.paragraph_format.space_after = Pt(4)
title_run = title.add_run("基础实验3 实验报告")
set_font(title_run, 24, bold=True, color=RGBColor(31, 77, 120))

subtitle = doc.add_paragraph()
subtitle.paragraph_format.space_after = Pt(14)
subtitle_run = subtitle.add_run("假的校园网也能统计流量")
set_font(subtitle_run, 15, color=RGBColor(70, 75, 82))

metadata = doc.add_table(rows=4, cols=2)
metadata.style = "Table Grid"
for row, (label, value) in zip(
    metadata.rows,
    [
        ("姓名", "郭毅博"),
        ("学号", "2021010703"),
        ("联系邮箱", "1148659411@qq.com"),
        ("完成日期", "2026年7月3日"),
    ],
):
    row.cells[0].text = label
    row.cells[1].text = value
    set_cell_shading(row.cells[0], LIGHT_GRAY)
    format_cell_text(row.cells[0], size=10.5, bold=True)
    format_cell_text(row.cells[1], size=10.5)
apply_table_geometry(metadata, [1875, 7485])

doc.add_heading("1. 实验目标", level=1)
doc.add_paragraph(
    "在基础实验2双页面项目的基础上增加前端逻辑功能，使用原生 HTML、CSS 和 JavaScript "
    "实现多用户密码记录与验证、连接时间实时自增、用户流量累计、50G封顶、断开保存和流量条比例更新。"
    "项目不依赖后端、框架或构建工具，入口文件为 src/index.html。"
)

doc.add_heading("2. 项目文件结构", level=1)
add_data_table(
    doc,
    ["文件", "主要职责", "说明"],
    [
        ("src/index.html", "登录入口", "提供用户名、密码输入及连接按钮。"),
        ("src/connected.html", "连接状态页", "显示用户名、连接时间、流量和断开按钮。"),
        ("src/style.css", "页面样式", "保留原有视觉布局并支持动态流量条。"),
        ("src/script.js", "业务逻辑", "完成用户验证、计时、流量累计和状态保存。"),
        ("report.pdf", "实验报告", "说明实现、使用方法、问题、参考资料和工具披露。"),
    ],
    [2100, 2400, 4860],
)

doc.add_heading("3. 实现思路", level=1)
flow = doc.add_paragraph()
flow.alignment = WD_ALIGN_PARAGRAPH.CENTER
flow.paragraph_format.space_before = Pt(4)
flow.paragraph_format.space_after = Pt(10)
flow_run = flow.add_run(
    "登录页验证并读取历史状态  →  连接页计时与累计  →  断开时返回最新流量  →  登录页保存"
)
set_font(flow_run, 10.5, bold=True, color=ACCENT)

add_bullet(
    doc,
    "用户数据：使用数组保存 username、password 和 trafficUnits，经过 JSON 序列化后写入 "
    "sessionStorage，使同一标签页会话中的多名用户拥有相互独立的密码和流量。",
)
add_bullet(
    doc,
    "页面传值：登录成功后通过 URLSearchParams 将用户名和初始流量传给连接页；断开时再将最终流量"
    "返回登录页。密码始终不会出现在 URL 中。",
)
add_bullet(
    doc,
    "显示与业务状态分离：连接时间每秒更新页面；流量在内部每秒增长，但文字与条形图只显示进入页面时"
    "的历史值，符合题目“不需要实时更新”的要求。",
)

doc.add_heading("4. 核心功能说明", level=1)
add_label_paragraph(
    doc,
    "用户名密码记录与验证：",
    "首次成功连接时创建用户记录并保存原始密码。再次使用该用户名时比较原始密码；不一致则 alert 提示且不跳转。",
)
add_label_paragraph(
    doc,
    "多用户独立状态：",
    "用户数组中的每条记录分别保存密码和 trafficUnits，新增或更新某个用户不会覆盖其他用户。",
)
add_label_paragraph(
    doc,
    "已连接时间自增：",
    "进入连接页先显示 00:00:00，并记录 Date.now()。定时器每秒根据当前时间与开始时间之差重新计算秒数，"
    "再格式化为 HH:MM:SS。",
)
add_label_paragraph(
    doc,
    "已用流量自增与50G封顶：",
    "以0.01G为一个整数单位，每秒增加333单位；使用 Math.min() 将最大值限制为5000单位，即50G。",
)
add_label_paragraph(
    doc,
    "断开连接保存流量：",
    "点击断开时重新计算最新时间和流量，停止定时器，并将最终流量随返回地址交给登录页写回用户记录。",
)
add_label_paragraph(
    doc,
    "条形图比例更新：",
    "进入页面时使用“显示流量单位 ÷ 5000 × 100%”计算宽度，0G对应0%，25G对应50%，50G对应100%。",
)

doc.add_heading("5. 代码设计亮点", level=1)
add_bullet(
    doc,
    "sessionStorage：保存当前标签页会话中的用户数组，关闭标签页后自动清除，符合本地模拟实验的生命周期。",
)
add_bullet(
    doc,
    "Date.now()：定时器只负责触发更新，真实经过秒数由时间戳差值计算，减少 setInterval 延迟造成的累计漂移。",
)
add_bullet(
    doc,
    "整数流量单位：3.33G转换为333单位，避免二进制浮点数反复相加产生6.659999等精度问题。",
)
add_bullet(
    doc,
    "textContent：用户名通过 textContent 写入页面，不将用户输入解析为 HTML，降低HTML注入风险。",
)
add_bullet(
    doc,
    "函数职责：loadUsers、saveUsers、handleLogin、formatTime、formatTraffic、updateTrafficBar 和 "
    "handleDisconnect 分别处理单一职责，便于阅读和测试。",
)

doc.add_heading("6. 使用说明与功能检查", level=1)
doc.add_paragraph(
    "解压提交包后，直接双击 src/index.html，或将该文件拖入最新版 Google Chrome。"
    "无需安装依赖或启动服务器。首次测试前可在控制台执行 sessionStorage.clear() 清除旧数据。"
)
add_data_table(
    doc,
    ["检查项", "操作", "预期结果"],
    [
        ("空值校验", "留空用户名或密码后连接", "弹出提示且不跳转。"),
        ("首次登录", "输入新用户名和任意非空密码", "进入连接页，时间00:00:00、流量0G。"),
        ("流量累计", "停留3秒后断开并重连", "重连显示9.99G，条形图约19.98%。"),
        ("密码验证", "用旧用户名输入错误密码", "提示密码错误且不跳转。"),
        ("时间重置", "断开后再次正确登录", "连接时间重新从00:00:00开始。"),
        ("多用户", "再创建第二个用户名", "两名用户密码和流量互不影响。"),
        ("50G封顶", "累计时间达到封顶条件", "保存值最多50G，条形图不超过100%。"),
    ],
    [2100, 3480, 3780],
)

doc.add_heading("7. 遇到的问题及解决办法", level=1)
add_bullet(
    doc,
    "问题：3.33反复相加可能出现浮点误差。解决：以0.01G为整数单位，每秒增加333，显示时再除以100。",
)
add_bullet(
    doc,
    "问题：setInterval不能保证严格每1000毫秒执行。解决：记录连接开始时间，并通过Date.now()差值计算实际秒数。",
)
add_bullet(
    doc,
    "问题：题目要求流量内部增长但页面不实时刷新。解决：分别维护 initialTrafficUnits 和 "
    "currentTrafficUnits，页面只显示初始值，断开时保存当前值。",
)
add_bullet(
    doc,
    "问题：两个本地页面需要交换状态。解决：用户数据库由登录页统一读写，URL参数只传递用户名和流量，"
    "不传递密码。",
)
add_bullet(
    doc,
    "问题：流量为0时色条宽度也是0，文字可能不稳定。解决：将流量文字设计为独立覆盖层，"
    "色条只负责表示比例。",
)

doc.add_heading("8. 安全性与实现边界", level=1)
doc.add_paragraph(
    "本实验为了模拟登录验证，在前端 sessionStorage 中保存密码明文，这种做法只适用于无真实账号的课程实验。"
    "真实项目不应在 localStorage、sessionStorage、URL 或前端源码中明文保存密码。真实系统应通过 HTTPS "
    "将凭据提交给后端，由后端进行加盐哈希验证，并使用安全Cookie、服务端会话或受保护令牌维护登录状态。"
)
doc.add_paragraph(
    "本页面也不会连接或断开真实校园网；连接时间和流量仅为浏览器端模拟数据。"
)

doc.add_heading("9. 参考资料与大模型辅助说明", level=1)
references = [
    "课程实验文件《基础实验3：假的校园网也能统计流量》，用于理解功能要求与评分标准。",
    "基础实验2已有代码《假的校园网也能登录》，作为本实验双页面结构与视觉样式的实现基础。",
    "MDN Web Docs：《Window: sessionStorage 属性》，"
    "https://developer.mozilla.org/zh-CN/docs/Web/API/Window/sessionStorage（访问日期：2026-07-03）。",
    "MDN Web Docs：《Date.now()》，"
    "https://developer.mozilla.org/zh-CN/docs/Web/JavaScript/Reference/Global_Objects/Date/now"
    "（访问日期：2026-07-03）。",
    "MDN Web Docs：《setInterval()》，"
    "https://developer.mozilla.org/zh-CN/docs/Web/API/Window/setInterval（访问日期：2026-07-03）。",
    "MDN Web Docs：《Node: textContent 属性》，"
    "https://developer.mozilla.org/zh-CN/docs/Web/API/Node/textContent（访问日期：2026-07-03）。",
    "OpenAI Codex：用于辅助分析实验要求、梳理状态结构、草拟部分HTML/CSS/JavaScript、设计测试用例、"
    "检查代码逻辑并整理实验报告。生成内容已逐项检查和修改；提交前仍需由本人在本机Chrome中完成手动流程测试。",
]
for reference in references:
    add_bullet(doc, reference)

doc.core_properties.title = "基础实验3：假的校园网也能统计流量 - 实验报告"
doc.core_properties.subject = "Web前端技术实训"
doc.core_properties.author = "郭毅博"
doc.core_properties.keywords = (
    "HTML, CSS, JavaScript, sessionStorage, Date.now, setInterval, 状态管理, 流量统计"
)

OUT.parent.mkdir(parents=True, exist_ok=True)
doc.save(OUT)
print(OUT)
