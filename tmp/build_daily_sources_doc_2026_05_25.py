from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = "outputs/2026-05-25/2026-05-25_财经资讯渠道核查版.docx"

SOURCES = [
    {
        "channel": "财联社早报",
        "status": "已定位",
        "title": "〖早报〗事关美伊协议，最新进展；央行今日开展6000亿元MLF操作",
        "url": "https://www.cls.cn/detail/2380217",
        "meta": "财联社 / 有声早报 / 2026-05-25 07:00 星期一",
        "items": [
            "国务院事故调查组将较真碰硬调查山西长治留神峪煤矿瓦斯爆炸事故，重点查明事故原因、属地管理、行业监管和企业责任。",
            "何立峰在苏州出席APEC贸易部长会议并致辞，强调加强新兴领域沟通、支持WTO改革、务实灵活推进区域经济一体化。",
            "央行公告称5月25日开展6000亿元1年期MLF操作，以保持银行体系流动性充裕。",
            "水利部和中国气象局联合发布红色山洪灾害气象预警，安徽西部、湖北东部局地发生山洪灾害可能性很大。",
            "国家数据局召开词元经济座谈会，将推动词元经济发展纳入工作体系，并围绕高质量数据集和全国一体化算力网推进数据要素市场化配置。",
            "八部门印发综合整治非法跨境证券期货基金经营活动实施方案，明确严禁境外机构在境内非法提供开户和交易服务，并设置2年集中整治期。",
            "香港证监会就开户及客户关系维护提出监控要求，重点防范伪造文件和可疑交易。",
            "财联社采访称无水氢氟酸价格自3月起稳步上行，存储需求较旺对电子级氢氟酸形成拉动。",
            "我国自主研制的600公斤推力级F406涡扇发动机完成首次飞行试验验证。",
            "DeepSeek宣布V4-Pro模型API价格在优惠期结束后永久调整为原定价的四分之一。",
            "头部助贷机构宜信对旗下类固收产品进行良性清退，官方客服确认消息属实。",
            "神舟二十三号载人飞船发射成功，飞船与火箭分离后进入预定轨道，航天员乘组状态良好。",
            "闻泰科技、长桥证券、富途控股、老虎证券等公司对监管或业务相关事项作出公告或回应。",
            "特朗普称美伊谈判有序推进，伊朗高浓缩铀库存和霍尔木兹海峡安排仍存在信息分歧；SpaceX完成星舰第12次测试飞行。",
            "投资机会参考部分提到Token调用量持续上行，以及“十五五”时期预计投资超过5万亿元用于新型电网建设。",
        ],
    },
    {
        "channel": "财联社午间",
        "status": "已定位",
        "title": "财联社5月25日午间新闻精选",
        "url": "https://www.cls.cn/detail/2380448",
        "meta": "财联社 / 2026-05-25 12:07:16",
        "items": [
            "截至午间收盘，沪指、深成指和创业板指均上涨，创业板指涨幅超过1%。",
            "华为半导体业务负责人表示，今年秋季面世的麒麟手机芯片将采用逻辑折叠技术，性能大幅提升。",
            "广东省战略性新兴产业投资引导基金启动，总规模1000亿元。",
            "摩根士丹利预计2030年全球半导体产业市场规模可能达到1.5万亿美元，其中AI相关产品贡献半数份额。",
            "美媒称美国和伊朗已就谅解备忘录框架达成一致，一旦签署，将在30天内全面恢复霍尔木兹海峡航运。",
            "日经225指数早盘突破64000点，再创历史新高。",
        ],
    },
    {
        "channel": "新浪财经早报",
        "status": "已定位",
        "title": "财经早报：聪明资金疯狂涌入绿电 “被动投资”浪潮席卷大众丨2026年5月25日",
        "url": "https://finance.sina.com.cn/stock/y/2026-05-25/doc-inhzafpq5918133.shtml",
        "meta": "新浪证券 / 2026-05-25 07:50",
        "items": [
            "美伊协议仍未完全谈妥，白宫称距离签署协议尚需数日；该事件带动油价和中东风险预期波动。",
            "半导体板块大涨后出现集中减持，7家半导体上市公司拟减持套现金额约127亿元。",
            "八部门综合整治非法跨境展业，境外券商无牌经营面临集中清理；老虎、富途等机构遭处罚。",
            "韩国计划允许境外投资者直接交易ETF，并推出首批个股杠杆ETF，芯片权重股成为焦点。",
            "凯文·沃什宣誓就任美联储主席，市场关注美联储独立性和后续货币政策路径。",
            "DeepSeek逆势宣布旗舰模型API大幅降价，新浪早报将其置于AI算力成本和大模型竞争背景下讨论。",
            "AI数据中心用电需求推动绿电和新型电力系统关注度上升，指数基金和被动投资热度延续。",
            "多家上市公司提示AI、玻璃基板、机器人等概念炒作风险，强调相关业务尚未量产或与主营不符。",
            "万达旗下上海万达小贷70%股权将以约4.09亿元起拍价变卖，前两次拍卖均流拍。",
            "市场策略部分提示短期动量集中在半导体设备、算力通胀等方向，中东风险下有色金属和石油跷跷板延续。",
        ],
    },
    {
        "channel": "陆家嘴财经早餐",
        "status": "已定位",
        "title": "陆家嘴财经早餐2026年5月25日星期一",
        "url": "https://m.sohu.com/a/1027108295_99992453",
        "meta": "Wind万得 / 搜狐号文字版 / 2026-05-25 06:33；新浪财经转载页同步可回查",
        "items": [
            "本周国内外市场关注中国工业企业利润、5月PMI、央行MLF操作、长鑫科技科创板IPO上会、美伊谈判、美国PCE及多家公司财报。",
            "美伊谈判进入最后冲刺阶段，但双方对高浓缩铀、霍尔木兹海峡管理等核心条款说法不一，下一轮会谈可能在6月5日举行。",
            "DeepSeek宣布V4-Pro API永久降价至原价25%，并推进更大规模融资。",
            "商务部部长王文涛在苏州会见来华参加APEC贸易部长会议的联合国贸发会议代理秘书长，强调维护多边贸易体制。",
            "经济参考报称“六张网”近期将迎来规划和实施方案，仅2026年相关重点领域建设投资规模将超过7万亿元。",
            "海关总署表示将联合港澳研究编制并适时发布以粤港澳大湾区为整体的对外货物贸易统计数据。",
            "神舟二十三号飞船成功对接空间站天和核心舱径向端口，3名航天员随后进入空间站。",
            "中信证券认为美伊临近达成协议已被市场作为基准情形定价，宏观变量变化可能使风格逐步均衡化。",
            "A股半导体板块持续火爆，多家半导体、AI产业链公司披露减持计划，估算减持规模约126.92亿元。",
            "我国加快研究制定全国一体化算力网技术标准，已形成多项算力监测调度、算电协同、安全保护相关指导性文件。",
            "中国—东盟人工智能产业创新中心成立，将推动技术研发、产业生态、治理实践和区域能力建设。",
            "工业机器人出口表现强劲，4月份单月出口量突破2.5万台，同比增长接近90%。",
            "宜信良性清退类固收产品，预计4到6周内形成方案并与客户签订协议。",
            "AMD第6代EPYC CPU开始量产，并成为AMD与台积电2纳米技术合作的重要里程碑。",
            "集运市场多条航线爆舱，欧美线短期货量与运价可能维持高位，7月后需求预计分化。",
            "美股、英国股市、美债和金银油期货交易因假期调整交易时间；韩国存储芯片出口占比提升。",
            "Anthropic新一轮融资估值可能突破9000亿美元，SpaceX IPO预期推动太空ETF资金流入。",
            "科技创新债发行火热，截至5月24日发行规模达8012.78亿元。",
            "霍尔木兹海峡航运暗中恢复，印度时隔数月再度接收海湾液化天然气。",
        ],
    },
]

OVERLAPS = [
    ["美伊谈判进展与霍尔木兹海峡航运恢复", "财联社早报；财联社午间；新浪财经早报；陆家嘴早餐", "A", "四个已定位来源均出现，且直接关联油价、通胀预期、地缘风险和全球风险偏好。"],
    ["DeepSeek-V4-Pro API永久降价与AI模型成本竞争", "财联社早报；新浪财经早报；陆家嘴早餐", "A", "三源共同出现，适合作为AI应用、Token成本和国产模型生态主线。"],
    ["非法跨境证券期货基金经营整治与富途、老虎等处罚", "财联社早报；新浪财经早报", "B", "政策级别较高，涉及境外券商、跨境投资渠道和存量投资者清理安排。"],
    ["神舟二十三号发射并完成空间站对接", "财联社早报；陆家嘴早餐", "B", "两源明确出现，偏航天工程和商业航天映射。新浪财经有站内单篇转载，但未在已定位早报正文中检出。"],
    ["半导体链热度、华为麒麟芯片与大额减持", "财联社午间；新浪财经早报；陆家嘴早餐", "B", "同属半导体/AI硬件主线，但具体事件分别为华为芯片、板块减持和行业调研热度，不宜强行合并为单一事件。"],
    ["央行开展6000亿元1年期MLF操作", "财联社早报；陆家嘴早餐", "B", "流动性事件明确，但今天更多作为宏观日历和资金面背景。"],
    ["宜信类固收产品良性清退", "财联社早报；陆家嘴早餐", "B", "金融风险处置类事件，后续可观察是否外溢到财富管理和助贷行业监管。"],
    ["全国一体化算力网、词元经济与算电协同", "财联社早报；陆家嘴早餐", "B-", "两源均涉及算力/数据基础设施，但一个偏词元经济工作体系，一个偏全国一体化算力网技术标准。"],
    ["新型电网、绿电和AI数据中心用电需求", "财联社早报；新浪财经早报；陆家嘴早餐", "B-", "三源均触及电力基础设施或绿电资金流，但事件口径分散，需要作为主题候选而非单条新闻。"],
    ["APEC贸易部长会议与多边贸易体制", "财联社早报；陆家嘴早餐", "B-", "同处APEC苏州会议语境，但财联社为何立峰致辞，陆家嘴为王文涛会见贸发会议代理秘书长。"],
    ["韩国ETF市场开放与首批个股杠杆ETF", "新浪财经早报；陆家嘴早餐", "B-", "两源均涉及韩国资本市场制度变化和芯片权重股交易工具，属于海外市场结构变化候选。"],
    ["美联储步入沃什时代与美国货币政策路径", "新浪财经早报", "C", "宏观单源重点。涉及美联储主席更替、政策独立性、通胀框架和全球利率路径，即使单源也应进入候选池。"],
    ["本周中美宏观数据、MLF与全球交易日历", "陆家嘴早餐", "C", "宏观单源。涉及中国工业企业利润、5月PMI、央行MLF、美国PCE和海外市场休市安排。"],
    ["“六张网”规划与重点领域建设投资", "陆家嘴早餐", "C", "宏观单源。涉及重大基础设施、数智通信、能源和城市安全配套等投资主线。"],
    ["粤港澳大湾区整体外贸数据将适时发布", "陆家嘴早餐", "C", "宏观单源。涉及外贸统计口径、区域经济监测和开放数据体系。"],
    ["工业机器人出口高增", "陆家嘴早餐", "C", "宏观单源。4月工业机器人出口量突破2.5万台，同比增长接近90%，属于外贸和先进制造线索。"],
    ["集运市场多条航线爆舱与欧美线运价", "陆家嘴早餐", "C", "宏观单源。涉及全球贸易运输、运价和外需节奏。"],
    ["印度资本流出与卢比贬值压力", "陆家嘴早餐", "C", "宏观单源。涉及新兴市场资金流、汇率压力和外资持股变化。"],
    ["IMF警告欧盟政府债务压力", "陆家嘴早餐", "C", "宏观单源。涉及欧洲财政、国防能源养老金支出和债务可持续性。"],
    ["韩国原油进口下降与中东供应占比下滑", "陆家嘴早餐", "C", "宏观单源。涉及能源贸易、原油供应结构和中东风险传导。"],
    ["无水氢氟酸价格上行与半导体材料价格", "财联社早报", "C", "宏观单源。涉及存储需求、电子级化学品和上游材料价格传导。"],
    ["广东战略性新兴产业基金启动", "财联社午间", "C", "单一来源，规模1000亿元，偏产业政策和地方战略新兴产业资金。"],
    ["日经225突破64000点", "财联社午间", "C", "单一来源，但可作为海外权益风险偏好补充观察。"],
    ["科技创新债发行规模年内突破8000亿元", "陆家嘴早餐", "C", "单一来源，偏债券市场和科技金融支持工具。"],
]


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
    for margin, value in [("top", top), ("start", start), ("bottom", bottom), ("end", end)]:
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_width(table, width=9360, indent=120, col_widths=None):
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

    if col_widths:
        grid = table._tbl.tblGrid
        if grid is None:
            grid = OxmlElement("w:tblGrid")
            table._tbl.insert(0, grid)
        for child in list(grid):
            grid.remove(child)
        for width_value in col_widths:
            grid_col = OxmlElement("w:gridCol")
            grid_col.set(qn("w:w"), str(width_value))
            grid.append(grid_col)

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


def add_label_paragraph(doc, label, text="", style=None):
    paragraph = doc.add_paragraph(style=style)
    run = paragraph.add_run(label)
    set_run_font(run, bold=True)
    if text:
        detail = paragraph.add_run(text)
        set_run_font(detail)
    return paragraph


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
    normal.paragraph_format.line_spacing = 1.25

    for name, size, color, before, after in [
        ("Heading 1", 16, "2E74B5", 18, 10),
        ("Heading 2", 13, "2E74B5", 14, 7),
        ("Heading 3", 12, "1F4D78", 10, 5),
    ]:
        style = styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.25

    for name in ["List Bullet", "List Number"]:
        style = styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(10.5)
        style.paragraph_format.left_indent = Inches(0.375)
        style.paragraph_format.first_line_indent = Inches(-0.188)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.line_spacing = 1.25


def add_overview_table(doc):
    doc.add_heading("渠道来源概览", level=1)
    widths = [1350, 1050, 2700, 3150, 1110]
    headers = ["渠道", "状态", "标题/栏目", "链接", "备注"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_width(table, col_widths=widths)

    for index, header in enumerate(headers):
        cell = table.rows[0].cells[index]
        set_cell_width(cell, widths[index])
        set_cell_margins(cell)
        set_cell_shading(cell, "E8EEF5")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(header)
        set_run_font(run, size=9.5, bold=True)

    for source in SOURCES:
        row = [
            source["channel"],
            source["status"],
            source["title"],
            source["url"],
            source["meta"],
        ]
        cells = table.add_row().cells
        for index, text in enumerate(row):
            set_cell_width(cells[index], widths[index])
            set_cell_margins(cells[index])
            cells[index].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cells[index].paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if index in [0, 1] else WD_ALIGN_PARAGRAPH.LEFT
            run = paragraph.add_run(text)
            set_run_font(run, size=8.5)


def add_sources(doc):
    doc.add_heading("来源分条整理", level=1)
    for index, source in enumerate(SOURCES, start=1):
        doc.add_heading(f"{index}. {source['channel']}", level=2)
        add_label_paragraph(doc, "状态：", source["status"])
        add_label_paragraph(doc, "标题：", source["title"])
        add_label_paragraph(doc, "链接：", source["url"])
        add_label_paragraph(doc, "时间/来源：", source["meta"])
        for item in source["items"]:
            paragraph = doc.add_paragraph(style="List Bullet")
            run = paragraph.add_run(item)
            set_run_font(run, size=10.5)


def add_overlap_table(doc):
    doc.add_heading("多源重合与宏观候选初判", level=1)
    widths = [2500, 2500, 860, 3500]
    headers = ["事件主题", "出现来源", "优先级", "核查备注"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_width(table, col_widths=widths)

    for index, header in enumerate(headers):
        cell = table.rows[0].cells[index]
        set_cell_width(cell, widths[index])
        set_cell_margins(cell)
        set_cell_shading(cell, "E8EEF5")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(header)
        set_run_font(run, size=9.5, bold=True)

    for row in OVERLAPS:
        cells = table.add_row().cells
        for index, text in enumerate(row):
            set_cell_width(cells[index], widths[index])
            set_cell_margins(cells[index])
            cells[index].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cells[index].paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if index == 2 else WD_ALIGN_PARAGRAPH.LEFT
            run = paragraph.add_run(text)
            set_run_font(run, size=8.7)


def add_candidate_note(doc):
    doc.add_heading("候选池建议", level=1)
    lead = doc.add_paragraph()
    lead_run = lead.add_run("先建议从A类与B类前段里选三条。当前最稳的前三个候选是：")
    set_run_font(lead_run, bold=True)
    for item in [
        "美伊谈判进展与霍尔木兹海峡航运恢复。",
        "DeepSeek-V4-Pro API永久降价与AI模型成本竞争。",
        "非法跨境证券期货基金经营整治与富途、老虎等处罚。",
        "美联储步入沃什时代与美国货币政策路径。",
    ]:
        paragraph = doc.add_paragraph(style="List Number")
        run = paragraph.add_run(item)
        set_run_font(run, size=10.5)

    add_label_paragraph(
        doc,
        "待确认：",
        "如果你更想保留科技/产业线，也可以把第三条或第四条换成“神舟二十三号发射并完成空间站对接”或“半导体链热度、华为麒麟芯片与大额减持”。",
    )


def main():
    doc = Document()
    style_doc(doc)

    title = doc.add_paragraph()
    title.paragraph_format.space_after = Pt(3)
    run = title.add_run("2026-05-25 财经资讯渠道核查版")
    set_run_font(run, size=22, bold=True, color="0B2545")

    subtitle = doc.add_paragraph()
    run = subtitle.add_run("用途：核查今日固定来源、拆条归并并形成候选池；非最终入表稿。")
    set_run_font(run, size=11, color="555555")

    note = doc.add_paragraph()
    run = note.add_run("版权处理说明：本文档不整篇转载媒体全文，只做来源核查、分条整理、短摘式线索和多源重合初判；核查原文请打开对应链接。")
    set_run_font(run, size=10, color="9B1C1C", bold=True)

    add_candidate_note(doc)
    add_overlap_table(doc)
    add_overview_table(doc)
    add_sources(doc)

    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
