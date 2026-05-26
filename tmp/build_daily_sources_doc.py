from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = "outputs/2026-05-24/2026-05-24_财经资讯渠道核查版.docx"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_width(cell, width):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width))
    tc_w.set(qn("w:type"), "dxa")


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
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


def set_table_width(table, width=9360, indent=120):
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(width))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(indent))
    tbl_ind.set(qn("w:type"), "dxa")
    table.autofit = False


def set_run_font(run, size=None, bold=None, color=None):
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def add_bold_label_paragraph(doc, label, text="", style=None):
    p = doc.add_paragraph(style=style)
    r = p.add_run(label)
    set_run_font(r, bold=True)
    if text:
        r2 = p.add_run(text)
        set_run_font(r2)
    return p


def add_source_header(doc, title, status, url, meta):
    doc.add_heading(title, level=1)
    add_bold_label_paragraph(doc, "状态：", status)
    add_bold_label_paragraph(doc, "链接：", url)
    add_bold_label_paragraph(doc, "时间/来源：", meta)


def add_items(doc, heading, items):
    doc.add_heading(heading, level=2)
    for item in items:
        p = doc.add_paragraph(style="List Number")
        r = p.add_run(item)
        set_run_font(r)


def style_doc(doc):
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    for name, size, color, before, after in [
        ("Heading 1", 16, "2E74B5", 16, 8),
        ("Heading 2", 13, "2E74B5", 12, 6),
        ("Heading 3", 12, "1F4D78", 8, 4),
    ]:
        st = styles[name]
        st.font.name = "Calibri"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.line_spacing = 1.10

    for name in ["List Bullet", "List Number"]:
        st = styles[name]
        st.font.name = "Calibri"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        st.font.size = Pt(11)
        st.paragraph_format.space_after = Pt(8)
        st.paragraph_format.line_spacing = 1.167


def add_overview_table(doc):
    doc.add_heading("渠道来源概览", level=1)
    table = doc.add_table(rows=1, cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_width(table)
    widths = [1500, 1500, 2200, 3000, 1160]
    headers = ["渠道", "今日状态", "标题/栏目", "链接", "备注"]
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_width(cell, widths[i])
        set_cell_margins(cell)
        set_cell_shading(cell, "F2F4F7")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        set_run_font(r, bold=True)

    rows = [
        [
            "财联社早报",
            "已定位",
            "有声早报",
            "https://www.cls.cn/detail/2379922",
            "官方财联社文章页",
        ],
        [
            "财联社午间",
            "暂未定位",
            "5月24日午间新闻精选",
            "未找到公开文章页",
            "周日可能未发布，或尚未被索引",
        ],
        [
            "新浪财经早报",
            "替代口径",
            "新华财经早报：5月24日",
            "https://finance.sina.com.cn/money/bond/2026-05-24/doc-inhyyaqq6858400.shtml",
            "原新浪证券财经早报未定位到",
        ],
        [
            "陆家嘴财经早餐",
            "已定位",
            "Wind万得搜狐号文字版",
            "https://www.sohu.com/a/1026783282_99992453",
            "今天文字版可用",
        ],
    ]
    for row in rows:
        cells = table.add_row().cells
        for i, text in enumerate(row):
            set_cell_width(cells[i], widths[i])
            set_cell_margins(cells[i])
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i in [2, 3, 4] else WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(text)
            set_run_font(r, size=9.5)


def add_overlap_table(doc):
    doc.add_heading("多源重合初判", level=1)
    table = doc.add_table(rows=1, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_width(table)
    widths = [3300, 2600, 1600, 1860]
    headers = ["事件主题", "出现来源", "优先级", "核查备注"]
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_width(cell, widths[i])
        set_cell_margins(cell)
        set_cell_shading(cell, "F2F4F7")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        set_run_font(r, bold=True)

    rows = [
        ["美伊协议接近达成、霍尔木兹海峡通航安排", "财联社早报；新浪财经站内早报；陆家嘴早餐", "A", "三源共同出现，今天最稳的重点候选"],
        ["神舟二十三号发射安排与中国载人登月任务", "财联社早报；新浪财经站内早报；陆家嘴早餐", "A", "三源共同出现，偏航天科技主线"],
        ["国产F406涡扇发动机首次飞行试验验证", "财联社早报；新浪财经站内早报；陆家嘴早餐", "A", "三源共同出现，偏低空经济和通航动力国产化"],
        ["SpaceX星舰第12次试飞与商业航天热度", "财联社早报；新浪财经站内早报；陆家嘴早餐", "A", "三源共同出现，海外映射主题"],
        ["山西留神峪煤矿瓦斯爆炸事故", "财联社早报；陆家嘴早餐", "B", "事件级别高，但不是三源共同"],
        ["外资企业存量、新设企业与实际使用外资数据", "新浪财经站内早报；陆家嘴早餐", "B", "偏宏观开放与外资稳定性"],
        ["APEC贸易部长会议与区域经济一体化", "财联社早报；陆家嘴早餐", "B", "偏宏观外交和贸易政策"],
        ["闻泰科技回应安世荷兰相关说法", "财联社早报；陆家嘴早餐", "B", "偏公司和供应链事件"],
        ["国家数据局、数据要素与词元经济", "财联社早报；新浪财经站内早报", "B-", "两边都涉及数据要素，但具体事件不完全相同"],
    ]
    for row in rows:
        cells = table.add_row().cells
        for i, text in enumerate(row):
            set_cell_width(cells[i], widths[i])
            set_cell_margins(cells[i])
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 2 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(text)
            set_run_font(r, size=9.5)


def main():
    doc = Document()
    style_doc(doc)

    title = doc.add_paragraph()
    title.paragraph_format.space_after = Pt(3)
    r = title.add_run("2026-05-24 财经资讯渠道核查版")
    set_run_font(r, size=22, bold=True, color="0B2545")
    subtitle = doc.add_paragraph()
    r = subtitle.add_run("用途：先核查今日各渠道内容与来源状态；非最终入表稿。")
    set_run_font(r, size=11, color="555555")

    note = doc.add_paragraph()
    r = note.add_run("版权处理说明：本文档不整篇转载媒体全文，只做来源核查、分条整理、短摘式线索和多源重合初判；核查原文请打开对应链接。")
    set_run_font(r, size=10, color="9B1C1C", bold=True)

    add_overview_table(doc)

    add_source_header(
        doc,
        "一、财联社早报",
        "已获取。今天定位到财联社官方有声早报，发布时间为2026-05-24 07:00。",
        "https://www.cls.cn/detail/2379922",
        "财联社 / 有声早报 / 2026-05-24 07:00 星期日",
    )
    add_items(
        doc,
        "分条资讯整理",
        [
            "山西长治沁源县留神峪煤矿发生瓦斯爆炸事故，造成重大人员伤亡，中央要求全力救治、科学搜救、查明原因并严肃追责。",
            "何立峰在苏州出席APEC贸易部长会议并致辞，强调新兴领域沟通、支持WTO改革和推进区域经济一体化。",
            "中华全国总工会党组书记徐留平涉嫌严重违纪违法，接受中央纪委国家监委审查调查。",
            "特朗普称美伊协议已基本谈成，协议内容涉及霍尔木兹海峡开放；伊朗方面随后表示相关说法并不完整。",
            "国家数据局召开词元经济座谈会，表示将把推动词元经济发展纳入工作体系，并以高质量数据集和全国一体化算力网为着力点。",
            "DeepSeek宣布V4-Pro模型API在优惠结束后永久调整为原定价的四分之一。",
            "2026年中国总票房含预售突破150亿元，年度票房前三暂由《飞驰人生3》《镖人：风起大漠》《惊蛰无声》占据。",
            "我国自主研制的600公斤推力级F406涡扇发动机完成首次飞行试验验证。",
            "神舟二十三号载人飞船瞄准北京时间5月24日23时08分发射。",
            "闻泰科技回应安世荷兰相关说法，称其所谓公司回避沟通与事实不符。",
            "长桥证券回应跨境证券业务监管事项，称将积极响应监管指引并稳步推进合规工作。",
            "富途控股公告完成约1.6亿美元ADS回购。",
            "SpaceX完成星舰第12次测试飞行，第二级飞船在印度洋海域溅落。",
            "伊朗革命卫队称过去24小时内有25艘船只通过霍尔木兹海峡。",
        ],
    )

    add_source_header(
        doc,
        "二、财联社午间",
        "暂未定位到。按“财联社5月24日午间新闻精选”等关键词检索，未找到今天的公开文章页。",
        "无",
        "待确认：周日可能不发布午间新闻精选，或文章未被搜索引擎及时索引。",
    )
    add_items(
        doc,
        "核查备注",
        [
            "历史上财联社午间新闻精选通常在12点左右发布，公开页标题形如“财联社X月X日午间新闻精选”。",
            "今天可以先不把财联社午间作为硬性来源计数，避免把财联社电报或首页滚动资讯误当成午间栏目。",
            "后续自动化时需要单独做“未发布/未抓到/抓到但未解析”的状态区分。",
        ],
    )

    add_source_header(
        doc,
        "三、新浪财经站内早报",
        "今天未定位到原先那种“新浪证券财经早报”正式页；已找到新浪财经站内的“新华财经早报：5月24日”，作为今天新浪财经站内早报口径供核查。",
        "https://finance.sina.com.cn/money/bond/2026-05-24/doc-inhyyaqq6858400.shtml",
        "中国金融信息网 / 转自新华财经 / 新浪财经 / 2026-05-24 08:14",
    )
    add_items(
        doc,
        "分条资讯整理",
        [
            "商务部数据显示，近3年我国存量外资企业数量逐年上升，存量外资超过3.6万亿美元；今年前4月新设外资企业同比增长。",
            "国家数据局披露“数据要素×”行动进展，两批数据基础设施试点覆盖15个行业、43个城市，并已落地超过270个应用场景。",
            "国家防总针对湖北、重庆启动防汛四级应急响应，并继续维持对湖南的防汛四级应急响应。",
            "神舟二十三号载人飞船瞄准5月24日23时08分发射，飞行乘组覆盖飞行工程师、航天驾驶员和载荷专家三类航天员。",
            "2026年中国总票房含预售突破150亿元。",
            "上海出口集装箱综合运价指数升至2218.15点，较上期上涨3.6%。",
            "机构数据显示，中国汽车品牌在欧洲电动汽车市场销量占比首次突破15%。",
            "国产600公斤推力级F406涡扇发动机双发配装先进气象无人机，完成首次飞行试验验证。",
            "富途控股公告已回购约1.6亿美元ADS。",
            "法国达飞海运集团一季度净利润同比下降，受全球海运供应链扰动影响。",
            "特朗普称美伊协议基本谈成，内容包括开放霍尔木兹海峡；伊朗媒体称相关说法并不完整。",
            "SpaceX星舰第12次试飞完成大部分测试目标。",
            "美国5月消费者信心连续第三个月下滑，霍尔木兹通航受阻推高汽油价格是扰动因素之一。",
            "欧盟决定对尿素、氨等关键氮肥暂停征收进口关税一年。",
            "墨西哥与欧盟签署升级版自由贸易协定，将取消双边99%贸易产品关税。",
        ],
    )

    add_source_header(
        doc,
        "四、陆家嘴财经早餐",
        "已获取。今天定位到Wind万得在搜狐号发布的文字版。",
        "https://www.sohu.com/a/1026783282_99992453",
        "Wind万得 / 搜狐号 / 2026-05-24 06:08",
    )
    add_items(
        doc,
        "分条资讯整理",
        [
            "山西留神峪煤矿瓦斯爆炸事故已造成重大伤亡，事故调查组将查明原因、属地管理、行业监管和企业责任。",
            "神舟二十三号载人飞船瞄准5月24日23时08分发射；陆家嘴早餐同时提到中国2030年前实现航天员登月和嫦娥七号下半年择机发射。",
            "伊朗局势升温，美国总统特朗普取消周末安排并召集国安团队讨论对伊军事方案，伊朗方面采取空域和海峡相关应对表态。",
            "八部门整治非法跨境证券期货基金经营活动，证监会拟对老虎、富途、长桥等相关主体依法处罚；老虎国际和长桥证券分别回应。",
            "何立峰出席APEC贸易部长会议并致辞，商务部部长王文涛会见马来西亚投资、贸易和工业部部长。",
            "今年前4月中国新设外商投资企业20113家，同比增长6.8%；实际使用外资金额2876.9亿元，同比下降10.3%。",
            "今年以来公募机构布局港股市场提速，年内新成立港股主题基金数量同比明显增长，科技和创新药成为资金布局方向。",
            "公募量化产品关注度抬升，795只公募量化基金合计规模达到4616.21亿元。",
            "A股商业航天板块出现热度，卫星互联网及太空算力成为商业航天竞争焦点，相关概念股融资余额较去年末增加。",
            "河南印发数字经济高质量发展政策措施，围绕数字基础设施、数据要素市场化配置、数字产业和数实融合提出18条举措。",
            "香港楼市自2025年低位以来连续回升，内地买家在香港住宅市场注册量占比提升。",
            "国产600公斤推力级F406涡扇发动机完成首次飞行试验验证，指向低空经济和无人体系动力国产化。",
            "SpaceX星舰第12次试飞基本完成既定关键目标，并处于IPO预期升温阶段。",
            "闻泰科技声明称安世荷兰相关说法与事实不符，并强调安世半导体中国区自主合规运营和供应链闭环进展。",
            "前海财险20%股权一拍因无人出价而流拍。",
            "特朗普表达希望凯文·沃什独立领导美联储，市场仍担忧政治压力对政策决定的影响。",
            "IMF警告欧盟未来十五年将面临国防、能源和养老金领域巨额账单，公共债务压力可能上升。",
            "穆迪将南非主权信用评级展望从稳定上调至正面。",
            "墨西哥与欧盟签署升级版自贸协定，取消双边99%贸易产品关税。",
            "新奥股份发行天然气管道资产支持专项计划，期限18年。",
            "内外盘铝价走势分化，中东地缘冲突和海外供给收缩是海外铝价上行的重要驱动。",
            "沿海散货综合运价指数小幅下跌，受强降雨、补库需求完成和电厂阶段采购放缓影响。",
            "印度汽柴油价格再次上调，西亚冲突和霍尔木兹海峡航运受阻推高国际原油价格。",
        ],
    )

    add_overlap_table(doc)

    doc.add_heading("待你核查的关键问题", level=1)
    for item in [
        "今天是否接受“新浪财经站内的新华财经早报”替代原“新浪证券财经早报”？如果不接受，今天新浪财经早报应标为缺失。",
        "财联社午间今天是否作为缺失处理？后续可在固定时间二次检查。",
        "最终候选是否先只看三源共同出现的A类事件，再从里面选3条入表？",
        "如果同一主题同时包含“神舟发射”和“F406涡扇发动机”，是否允许拆成两条，还是合并为“商业航天/低空经济”一条？",
    ]:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(item)
        set_run_font(r)

    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
