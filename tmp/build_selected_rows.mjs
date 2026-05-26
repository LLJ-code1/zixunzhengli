import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "outputs/2026-05-24";
const outputPath = `${outputDir}/2026-05-24_TREE日报热点监测表_入表草稿.xlsx`;

const rows = [
  {
    date: "2026/5/24",
    title: "美伊协议接近达成，霍尔木兹海峡通航仍存不确定性",
    brief:
      "美国总统特朗普称，美国与伊朗已经基本谈成协议，最后环节和细节仍在商讨，相关表态同时提到霍尔木兹海峡开放。伊朗方面随后表示，特朗普关于霍尔木兹海峡的说法并不完整，海峡管理、航线规划、船舶通行时间和方式以及许可权仍由伊朗掌握。该事件直接牵动中东地缘风险、原油运输通道、油价和全球通胀预期，属于今日多源共同出现的海外风险主线。",
    source:
      "财联社早报：特朗普称美伊协议基本谈成，协议最后环节和细节仍在商讨；财联社同时提到伊朗方面称霍尔木兹海峡相关表态不完整。\n" +
      "新浪财经站内早报/新华财经：早报要点列出“特朗普称美伊协议基本谈成，内容包括开放霍尔木兹海峡；伊朗媒体称特朗普最新说法不完整”。\n" +
      "陆家嘴财经早餐/Wind万得：伊朗局势再度紧张，美国总统取消假期并紧急研讨对伊军事方案；同时提到霍尔木兹海峡航运受阻推高能源价格。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "√",
    sina: "√",
    ths: "",
  },
  {
    date: "2026/5/24",
    title: "何立峰出席APEC贸易部长会议，强调区域经济一体化和WTO改革",
    brief:
      "中共中央政治局委员、国务院副总理何立峰在苏州出席亚太经合组织贸易部长会议并致辞，提出加强新兴领域沟通对话、共同支持世界贸易组织改革、务实灵活推进区域经济一体化进程，并以中国式现代化新成就为亚太和全球经济发展注入更多正能量。该事件偏宏观外交与贸易政策，反映中国在APEC框架下继续推动区域经贸合作、规则协调和外部经贸关系稳定。",
    source:
      "财联社早报：何立峰在苏州出席APEC贸易部长会议并致辞，强调加强新兴领域沟通对话、支持WTO改革、推进区域经济一体化。\n" +
      "陆家嘴财经早餐/Wind万得：同样收录何立峰出席APEC贸易部长会议，并补充商务部部长王文涛会见马来西亚投资、贸易和工业部部长佐哈里，双方就深化中马经贸关系交换意见。\n" +
      "新浪财经站内早报：未在今日已定位早报中明确检出该条，暂不勾选。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "√",
    sina: "",
    ths: "",
  },
  {
    date: "2026/5/24",
    title: "前4月新设外资企业同比增长，存量外资企业深耕中国",
    brief:
      "商务部数据显示，近3年我国存量外资企业数量逐年上升，已超过53万家，存量外资超过3.6万亿美元，绝大多数存量外资企业选择深耕中国并持续扩大投资。2026年1至4月，全国新设立外商投资企业20113家，同比增长6.8%；实际使用外资金额2876.9亿元，同比下降10.3%。该条一方面体现外资企业设立和存量投资仍有韧性，另一方面也提示实际使用外资金额仍有同比压力，适合放在外资、开放政策和经营信心主线下跟踪。",
    source:
      "新浪财经站内早报/新华财经：商务部发布数据，近3年我国存量外资企业数量逐年上升，存量外资超过3.6万亿美元；2026年1至4月新设外资企业20113家，同比增长6.8%，实际使用外资金额2876.9亿元，同比下降10.3%。\n" +
      "陆家嘴财经早餐/Wind万得：收录今年前4月中国新设立外商投资企业20113家、同比增长6.8%；实际使用外资金额2876.9亿元、下降10.3%。\n" +
      "财联社早报：未在今日已定位早报中明确检出该条，暂不勾选。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "",
    sina: "√",
    ths: "",
  },
];

const sources = [
  [
    "财联社早报",
    "已定位",
    "https://www.cls.cn/detail/2379922",
    "2026-05-24 07:00；有声早报；今天用于财联社早餐+午餐列的财联社来源。",
  ],
  [
    "财联社午间",
    "暂未定位",
    "未找到公开文章页",
    "按“财联社5月24日午间新闻精选”等关键词暂未定位到，今天先不强行计入。",
  ],
  [
    "新浪财经站内早报",
    "替代口径",
    "https://finance.sina.com.cn/money/bond/2026-05-24/doc-inhyyaqq6858400.shtml",
    "原“新浪证券财经早报”未定位到当天正式页；先用新浪财经站内转载的新华财经早报核查。",
  ],
  [
    "新华财经原始页",
    "已定位",
    "https://m.cnfin.com/hs-lb/zixun/20260524/4416632_1.html",
    "新浪财经站内早报的原始内容来源之一，便于回查外资和美伊条目。",
  ],
  [
    "陆家嘴财经早餐",
    "已定位",
    "https://www.sohu.com/a/1026783282_99992453",
    "Wind万得搜狐号文字版，2026-05-24 06:08。",
  ],
];

function applyBaseFormat(range) {
  range.format = {
    font: { name: "Microsoft YaHei", size: 10 },
    wrapText: true,
    verticalAlignment: "middle",
  };
}

async function build() {
  await fs.mkdir(outputDir, { recursive: true });
  const workbook = Workbook.create();
  const sheet = workbook.worksheets.add("今日入表草稿");
  sheet.showGridLines = false;

  sheet.getRange("A1:J1").merge();
  sheet.getRange("A1").values = [["TREE日报热点监测表"]];
  sheet.getRange("A1").format = {
    font: { name: "Microsoft YaHei", size: 18, bold: true, color: "#000000" },
    fill: "#D9EAF7",
    horizontalAlignment: "center",
    verticalAlignment: "middle",
  };

  const headers = [
    "日期",
    "标题",
    "内容简述",
    "内容素材",
    "各大平台点评",
    "解读点评",
    "陆家嘴早餐",
    "财联社早餐+午餐",
    "新浪财经早报",
    "同花顺",
  ];
  sheet.getRange("A2:J2").values = [headers];
  sheet.getRange("A2:J2").format = {
    font: { name: "Microsoft YaHei", size: 11, bold: true, color: "#000000" },
    fill: "#EAF4FB",
    horizontalAlignment: "center",
    verticalAlignment: "middle",
    wrapText: true,
  };

  const values = rows.map((r) => [
    r.date,
    r.title,
    r.brief,
    r.source,
    r.platformCommentary,
    r.analysis,
    r.lujiazui,
    r.cls,
    r.sina,
    r.ths,
  ]);
  sheet.getRange("A3:J5").values = values;
  applyBaseFormat(sheet.getRange("A3:J5"));
  sheet.getRange("A3:A5").merge();
  sheet.getRange("A3:A5").format = {
    font: { name: "Microsoft YaHei", size: 12 },
    horizontalAlignment: "center",
    verticalAlignment: "middle",
  };
  sheet.getRange("B3:B5").format = {
    font: { name: "Microsoft YaHei", size: 10, bold: true },
    wrapText: true,
    verticalAlignment: "middle",
  };
  sheet.getRange("G3:J5").format = {
    font: { name: "Microsoft YaHei", size: 13 },
    horizontalAlignment: "center",
    verticalAlignment: "middle",
  };
  sheet.getRange("C3:F5").format = {
    font: { name: "Microsoft YaHei", size: 10 },
    wrapText: true,
    verticalAlignment: "top",
  };

  const widths = [100, 240, 420, 560, 340, 320, 78, 90, 90, 78];
  for (let i = 0; i < widths.length; i++) {
    const col = String.fromCharCode("A".charCodeAt(0) + i);
    sheet.getRange(`${col}1:${col}5`).format.columnWidthPx = widths[i];
  }
  sheet.getRange("A1:J1").format.rowHeightPx = 34;
  sheet.getRange("A2:J2").format.rowHeightPx = 34;
  sheet.getRange("A3:J3").format.rowHeightPx = 190;
  sheet.getRange("A4:J4").format.rowHeightPx = 180;
  sheet.getRange("A5:J5").format.rowHeightPx = 190;
  sheet.freezePanes.freezeRows(2);

  const src = workbook.worksheets.add("来源核查");
  src.showGridLines = false;
  src.getRange("A1:D1").values = [["渠道", "状态", "链接", "备注"]];
  src.getRange("A1:D1").format = {
    font: { name: "Microsoft YaHei", size: 11, bold: true },
    fill: "#EAF4FB",
    horizontalAlignment: "center",
    verticalAlignment: "middle",
  };
  src.getRange("A2:D6").values = sources;
  src.getRange("A2:D6").format = {
    font: { name: "Microsoft YaHei", size: 10 },
    wrapText: true,
    verticalAlignment: "middle",
  };
  const srcWidths = [170, 120, 520, 560];
  for (let i = 0; i < srcWidths.length; i++) {
    const col = String.fromCharCode("A".charCodeAt(0) + i);
    src.getRange(`${col}1:${col}6`).format.columnWidthPx = srcWidths[i];
  }
  src.getRange("A1:D1").format.rowHeightPx = 30;
  src.getRange("A2:D6").format.rowHeightPx = 58;
  src.freezePanes.freezeRows(1);

  const inspect = await workbook.inspect({
    kind: "table",
    range: "今日入表草稿!A1:J5",
    include: "values",
    tableMaxRows: 5,
    tableMaxCols: 10,
    tableMaxCellChars: 80,
  });
  console.log(inspect.ndjson);

  const xlsx = await SpreadsheetFile.exportXlsx(workbook);
  await xlsx.save(outputPath);
  console.log(outputPath);
}

await build();
