import html
import re
import tempfile
import zipfile
from pathlib import Path


XLSX = Path("outputs/2026-05-26/2026-05-26_TREE日报热点监测表_入表草稿.xlsx")
SHEET = "xl/worksheets/sheet1.xml"

RICH_CELLS = {
    "C3": {
        "text": "美国与伊朗谈判继续推进，市场关注核计划措辞、解除制裁、资产解冻以及霍尔木兹海峡通航安排。多方消息显示，双方对近期解决争端持乐观态度，卡塔尔方面称美伊已就伊朗被冻结金融资产问题达成谅解，可能于5月26日宣布达成协议。通航恢复预期带动全球油价大幅下跌，美油和布油主力合约跌幅均超过6%。该事件直接影响中东地缘风险、原油运输、通胀预期和全球风险偏好，是今天最明确的海外宏观主线。",
        "highlights": [
            "美国与伊朗谈判",
            "核计划措辞、解除制裁、资产解冻以及霍尔木兹海峡通航安排",
            "美伊已就伊朗被冻结金融资产问题达成谅解",
            "美油和布油主力合约跌幅均超过6%",
            "中东地缘风险、原油运输、通胀预期和全球风险偏好",
        ],
    },
    "C4": {
        "text": "华为正式发表“韬（τ）定律”，提出以“时间缩微”替代传统“几何缩微”，通过逻辑折叠等技术推动半导体与电子系统持续演进。新浪财经早报同步收录华为韬定律及行业解读线索，A股半导体、PCB和AI硬件链条继续成为市场关注焦点。该主题兼具国产芯片技术叙事、先进封装和AI服务器硬件升级逻辑，但同时需要注意前期热门科技赛道在高热度后出现分歧整理。",
        "highlights": [
            "华为正式发表“韬（τ）定律”",
            "时间缩微",
            "逻辑折叠",
            "A股半导体、PCB和AI硬件链条",
            "国产芯片技术叙事、先进封装和AI服务器硬件升级逻辑",
            "分歧整理",
        ],
    },
    "C5": {
        "text": "国家能源局发布1-4月全国电力工业统计数据，截至4月底，全国累计发电装机容量39.9亿千瓦，同比增长14.2%。其中太阳能发电装机容量12.5亿千瓦，同比增长26.2%；风电装机容量6.6亿千瓦，同比增长22.0%。该数据说明新能源装机仍保持高增速，电力系统扩容、绿电消纳、新型电力系统和电网投资仍是政策与产业跟踪重点，也能和AI数据中心、电力需求增长等中长期主线形成衔接。",
        "highlights": [
            "国家能源局发布1-4月全国电力工业统计数据",
            "全国累计发电装机容量39.9亿千瓦，同比增长14.2%",
            "太阳能发电装机容量12.5亿千瓦，同比增长26.2%",
            "风电装机容量6.6亿千瓦，同比增长22.0%",
            "电力系统扩容、绿电消纳、新型电力系统和电网投资",
            "AI数据中心、电力需求增长",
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
