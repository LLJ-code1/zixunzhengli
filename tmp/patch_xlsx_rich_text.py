import html
import re
import tempfile
import zipfile
from pathlib import Path


XLSX = Path("outputs/2026-05-24/2026-05-24_TREE日报热点监测表_入表草稿.xlsx")
SHEET = "xl/worksheets/sheet1.xml"


RICH_CELLS = {
    "C3": {
        "text": "美国总统特朗普称，美国与伊朗已经基本谈成协议，最后环节和细节仍在商讨，相关表态同时提到霍尔木兹海峡开放。伊朗方面随后表示，特朗普关于霍尔木兹海峡的说法并不完整，海峡管理、航线规划、船舶通行时间和方式以及许可权仍由伊朗掌握。该事件直接牵动中东地缘风险、原油运输通道、油价和全球通胀预期，属于今日多源共同出现的海外风险主线。",
        "highlights": ["美伊", "霍尔木兹海峡", "中东地缘风险、原油运输通道、油价和全球通胀预期"],
    },
    "C4": {
        "text": "中共中央政治局委员、国务院副总理何立峰在苏州出席亚太经合组织贸易部长会议并致辞，提出加强新兴领域沟通对话、共同支持世界贸易组织改革、务实灵活推进区域经济一体化进程，并以中国式现代化新成就为亚太和全球经济发展注入更多正能量。该事件偏宏观外交与贸易政策，反映中国在APEC框架下继续推动区域经贸合作、规则协调和外部经贸关系稳定。",
        "highlights": ["何立峰", "亚太经合组织贸易部长会议", "世界贸易组织改革", "区域经济一体化"],
    },
    "C5": {
        "text": "商务部数据显示，近3年我国存量外资企业数量逐年上升，已超过53万家，存量外资超过3.6万亿美元，绝大多数存量外资企业选择深耕中国并持续扩大投资。2026年1至4月，全国新设立外商投资企业20113家，同比增长6.8%；实际使用外资金额2876.9亿元，同比下降10.3%。该条一方面体现外资企业设立和存量投资仍有韧性，另一方面也提示实际使用外资金额仍有同比压力，适合放在外资、开放政策和经营信心主线下跟踪。",
        "highlights": ["存量外资超过3.6万亿美元", "20113家，同比增长6.8%", "实际使用外资金额2876.9亿元，同比下降10.3%"],
    },
}


def run_xml(text, highlighted):
    escaped = html.escape(text)
    props = '<x:rPr><x:rFont val="Microsoft YaHei"/><x:sz val="10"/></x:rPr>'
    if highlighted:
        props = '<x:rPr><x:b/><x:color rgb="FFFF0000"/><x:rFont val="Microsoft YaHei"/><x:sz val="10"/></x:rPr>'
    return f'<x:r>{props}<x:t xml:space="preserve">{escaped}</x:t></x:r>'


def rich_xml(text, highlights):
    spans = []
    for phrase in highlights:
        start = text.find(phrase)
        if start != -1:
            spans.append((start, start + len(phrase)))
    spans.sort()

    merged = []
    for start, end in spans:
        if merged and start < merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))

    pos = 0
    runs = []
    for start, end in merged:
        if start > pos:
            runs.append(run_xml(text[pos:start], False))
        runs.append(run_xml(text[start:end], True))
        pos = end
    if pos < len(text):
        runs.append(run_xml(text[pos:], False))
    return "<x:is>" + "".join(runs) + "</x:is>"


def patch_cell(xml, cell, payload):
    pattern = re.compile(rf'<x:c r="{cell}"(?P<attrs>[^>]*)>.*?</x:c>', re.S)
    match = pattern.search(xml)
    if not match:
        raise RuntimeError(f"cell not found: {cell}")
    attrs = match.group("attrs")
    style = ""
    style_match = re.search(r'\s+s="([^"]+)"', attrs)
    if style_match:
        style = f' s="{style_match.group(1)}"'
    replacement = f'<x:c r="{cell}"{style} t="inlineStr">{rich_xml(payload["text"], payload["highlights"])}</x:c>'
    return pattern.sub(replacement, xml, count=1)


def main():
    with zipfile.ZipFile(XLSX, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    xml = files[SHEET].decode("utf-8")
    for cell, payload in RICH_CELLS.items():
        xml = patch_cell(xml, cell, payload)
    files[SHEET] = xml.encode("utf-8")

    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp_path = Path(tmp.name)
    with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)
    tmp_path.replace(XLSX)
    print(XLSX)


if __name__ == "__main__":
    main()
