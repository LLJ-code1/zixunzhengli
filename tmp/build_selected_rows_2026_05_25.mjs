import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "outputs/2026-05-25";
const outputPath = `${outputDir}/2026-05-25_TREE日报热点监测表_入表草稿.xlsx`;
const previewPath = `${outputDir}/2026-05-25_TREE日报热点监测表_入表草稿_preview.png`;

const rows = [
  {
    date: "2026/5/25",
    title: "美伊谈判进入关键阶段，霍尔木兹海峡航运安排仍是核心变量",
    brief:
      "美国与伊朗谈判进入关键阶段，协议框架、谅解备忘录和霍尔木兹海峡航运恢复安排是核心变量，但双方在高浓缩铀库存、海峡管理权和最终签署时间上仍有差异。美国和伊朗已就谅解备忘录框架达成一致，一旦签署，将在30天内全面恢复霍尔木兹海峡航运；白宫方面同时表示，距离正式签署协议仍需数日。该事件直接影响中东地缘风险、原油运输通道、油价、通胀预期和全球风险偏好，是今天最明确的宏观主线。",
    source:
      "财联社早报：特朗普称美伊谈判有序推进，伊朗高浓缩铀库存和霍尔木兹海峡安排仍存在信息分歧。\n" +
      "财联社午间：美媒称美国和伊朗已就谅解备忘录框架达成一致，一旦签署，将在30天内全面恢复霍尔木兹海峡航运。\n" +
      "新浪财经早报：美伊协议仍未完全谈妥，白宫称距离签署协议尚需数日；事件带动油价和中东风险预期波动。\n" +
      "陆家嘴财经早餐/Wind万得：美伊谈判进入最后冲刺阶段，但双方对高浓缩铀、霍尔木兹海峡管理等核心条款说法不一。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "√",
    sina: "√",
    ths: "",
  },
  {
    date: "2026/5/25",
    title: "华为麒麟芯片拟采用逻辑折叠技术，半导体链热度与减持并行",
    brief:
      "华为半导体业务负责人表示，今年秋季面世的麒麟手机芯片将采用逻辑折叠技术，性能预计大幅提升。A股半导体板块持续火热后，多家半导体及AI产业链公司披露减持计划，估算减持规模约126亿元至127亿元。该主题一方面反映国产芯片和先进封装、架构创新的产业催化，另一方面也提示板块交易拥挤、估值和股东减持压力，需要把技术进展和市场交易风险放在一起看。",
    source:
      "财联社午间：华为半导体业务负责人表示，今年秋季面世的麒麟手机芯片将采用逻辑折叠技术，性能大幅提升。\n" +
      "新浪财经早报：半导体板块大涨后出现集中减持，7家半导体上市公司拟减持套现金额约127亿元。\n" +
      "陆家嘴财经早餐/Wind万得：A股半导体板块持续火爆，多家半导体、AI产业链公司披露减持计划，估算减持规模约126.92亿元。\n" +
      "说明：华为麒麟芯片为财联社午间明确来源；新浪和陆家嘴对应的是半导体链热度及减持风险，不等同于直接报道华为芯片。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "√",
    sina: "√",
    ths: "",
  },
  {
    date: "2026/5/25",
    title: "美联储步入沃什时代，市场关注政策独立性与利率路径",
    brief:
      "凯文·沃什宣誓就任美联储主席，市场关注美联储独立性和后续货币政策路径。该条虽为单一来源，但属于明确的海外宏观事件，直接牵动美元利率、通胀框架、全球流动性预期和风险资产估值。若新任主席的政策倾向、与行政部门关系或对通胀目标的表述发生变化，可能影响美债收益率曲线、美元指数以及全球股债汇商的定价锚。",
    source:
      "新浪财经早报/新浪环球市场播报：凯文·沃什宣誓就任美联储第17任主席，特朗普在就职仪式上表示希望沃什独立领导美联储；美联储声明显示，负责利率决策的联邦公开市场委员会也一致推选沃什担任委员会主席。报道称，沃什此前承诺对美联储进行数十年来最大改革，市场后续关注其政策独立性、利率决策和改革方向。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "",
    cls: "",
    sina: "√",
    ths: "",
  },
];

const sources = [
  [
    "财联社早报",
    "已定位",
    "https://www.cls.cn/detail/2380217",
    "2026-05-25 07:00；有声早报；用于财联社早餐+午餐列。",
  ],
  [
    "财联社午间",
    "已定位",
    "https://www.cls.cn/detail/2380448",
    "2026-05-25 12:07:16；午间新闻精选；用于财联社早餐+午餐列。",
  ],
  [
    "新浪财经早报",
    "已定位",
    "https://finance.sina.com.cn/stock/y/2026-05-25/doc-inhzafpq5918133.shtml",
    "新浪证券财经早报正式页，2026-05-25 07:50。",
  ],
  [
    "陆家嘴财经早餐",
    "已定位",
    "https://m.sohu.com/a/1027108295_99992453",
    "Wind万得搜狐号文字版，2026-05-25 06:33。",
  ],
  [
    "陆家嘴早餐备用转载",
    "备用回查",
    "https://finance.sina.com.cn/wm/2026-05-25/doc-inhzafpt5212710.shtml",
    "新浪财经转载页，仅作备用回查，不重复计数。",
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

  const widths = [100, 260, 460, 600, 300, 300, 78, 90, 90, 78];
  for (let i = 0; i < widths.length; i += 1) {
    const col = String.fromCharCode("A".charCodeAt(0) + i);
    sheet.getRange(`${col}1:${col}5`).format.columnWidthPx = widths[i];
  }
  sheet.getRange("A1:J1").format.rowHeightPx = 34;
  sheet.getRange("A2:J2").format.rowHeightPx = 34;
  sheet.getRange("A3:J3").format.rowHeightPx = 230;
  sheet.getRange("A4:J4").format.rowHeightPx = 250;
  sheet.getRange("A5:J5").format.rowHeightPx = 210;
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
  const srcWidths = [170, 120, 560, 560];
  for (let i = 0; i < srcWidths.length; i += 1) {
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
    tableMaxCellChars: 100,
  });
  console.log(inspect.ndjson);

  const errors = await workbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 300 },
    summary: "final formula error scan",
  });
  console.log(errors.ndjson);

  const preview = await workbook.render({
    sheetName: "今日入表草稿",
    range: "A1:J5",
    format: "png",
    scale: 1.25,
  });
  await fs.writeFile(previewPath, Buffer.from(await preview.arrayBuffer()));

  const xlsx = await SpreadsheetFile.exportXlsx(workbook);
  await xlsx.save(outputPath);
  console.log(outputPath);
  console.log(previewPath);
}

await build();
