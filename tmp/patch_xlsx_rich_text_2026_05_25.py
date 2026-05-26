import html
import re
import tempfile
import zipfile
from pathlib import Path


XLSX = Path("outputs/2026-05-25/2026-05-25_TREE日报热点监测表_入表草稿.xlsx")
SHEET = "xl/worksheets/sheet1.xml"

RICH_CELLS = {
    "C3": {
        "text": "美国与伊朗谈判进入关键阶段，协议框架、谅解备忘录和霍尔木兹海峡航运恢复安排是核心变量，但双方在高浓缩铀库存、海峡管理权和最终签署时间上仍有差异。美国和伊朗已就谅解备忘录框架达成一致，一旦签署，将在30天内全面恢复霍尔木兹海峡航运；白宫方面同时表示，距离正式签署协议仍需数日。该事件直接影响中东地缘风险、原油运输通道、油价、通胀预期和全球风险偏好，是今天最明确的宏观主线。",
        "highlights": [
            "美国与伊朗谈判",
            "协议框架、谅解备忘录和霍尔木兹海峡航运恢复安排",
            "高浓缩铀库存、海峡管理权和最终签署时间",
            "中东地缘风险、原油运输通道、油价、通胀预期和全球风险偏好",
        ],
    },
    "C4": {
        "text": "华为半导体业务负责人表示，今年秋季面世的麒麟手机芯片将采用逻辑折叠技术，性能预计大幅提升。A股半导体板块持续火热后，多家半导体及AI产业链公司披露减持计划，估算减持规模约126亿元至127亿元。该主题一方面反映国产芯片和先进封装、架构创新的产业催化，另一方面也提示板块交易拥挤、估值和股东减持压力，需要把技术进展和市场交易风险放在一起看。",
        "highlights": [
            "华为半导体",
            "麒麟手机芯片",
            "逻辑折叠技术",
            "减持规模约126亿元至127亿元",
            "国产芯片和先进封装、架构创新",
            "板块交易拥挤、估值和股东减持压力",
        ],
    },
    "C5": {
        "text": "凯文·沃什宣誓就任美联储主席，市场关注美联储独立性和后续货币政策路径。该条虽为单一来源，但属于明确的海外宏观事件，直接牵动美元利率、通胀框架、全球流动性预期和风险资产估值。若新任主席的政策倾向、与行政部门关系或对通胀目标的表述发生变化，可能影响美债收益率曲线、美元指数以及全球股债汇商的定价锚。",
        "highlights": [
            "凯文·沃什",
            "美联储主席",
            "美联储独立性和后续货币政策路径",
            "美元利率、通胀框架、全球流动性预期和风险资产估值",
            "美债收益率曲线、美元指数以及全球股债汇商",
        ],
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
