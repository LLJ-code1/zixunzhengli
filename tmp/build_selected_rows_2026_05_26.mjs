import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "outputs/2026-05-26";
const outputPath = `${outputDir}/2026-05-26_TREE日报热点监测表_入表草稿.xlsx`;
const previewPath = `${outputDir}/2026-05-26_TREE日报热点监测表_入表草稿_preview.png`;

const rows = [
  {
    date: "2026/5/26",
    title: "美伊谈判取得新进展，霍尔木兹通航预期压低油价",
    brief:
      "美国与伊朗谈判继续推进，市场关注核计划措辞、解除制裁、资产解冻以及霍尔木兹海峡通航安排。多方消息显示，双方对近期解决争端持乐观态度，卡塔尔方面称美伊已就伊朗被冻结金融资产问题达成谅解，可能于5月26日宣布达成协议。通航恢复预期带动全球油价大幅下跌，美油和布油主力合约跌幅均超过6%。该事件直接影响中东地缘风险、原油运输、通胀预期和全球风险偏好，是今天最明确的海外宏观主线。",
    source:
      "财联社早报：外交部回应美伊协议进展称，对话谈判才是正道，武力解决没有出路；美伊仍在就核计划相关措辞和解除制裁问题进行磋商，美国官员称双方对近期解决争端持乐观态度，另有消息称双方就资产解冻问题达成谅解。\n" +
      "新浪财经早报：收录“深夜，美伊谈判，再传新进展！特朗普要求中东多国与以色列建交”“美国宣扬在重开霍尔木兹海峡协议方面的进展，美布两油下挫”“特朗普力促沙特承认以色列，以配合伊朗协议”等线索。\n" +
      "陆家嘴财经早餐/Wind万得：卡塔尔方面消息称，美伊已就伊朗被冻结金融资产问题达成谅解，可能于5月26日宣布达成协议；欧洲主要股指全线上涨，美伊就霍尔木兹海峡通航达成框架性协议预期升温，全球油价暴跌超5%，美油主力合约跌6.52%，布油主力合约跌6.56%。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "√",
    sina: "√",
    ths: "",
  },
  {
    date: "2026/5/26",
    title: "华为提出“韬（τ）定律”，半导体链交易热度延续",
    brief:
      "华为正式发表“韬（τ）定律”，提出以“时间缩微”替代传统“几何缩微”，通过逻辑折叠等技术推动半导体与电子系统持续演进。新浪财经早报同步收录华为韬定律及行业解读线索，A股半导体、PCB和AI硬件链条继续成为市场关注焦点。该主题兼具国产芯片技术叙事、先进封装和AI服务器硬件升级逻辑，但同时需要注意前期热门科技赛道在高热度后出现分歧整理。",
    source:
      "财联社早报：华为正式发表“韬（τ）定律”，提出以“时间缩微”替代“几何缩微”，通过逻辑折叠等创新技术推动半导体与电子系统持续演进。\n" +
      "财联社午报：PCB概念反复走强，摩根士丹利对英伟达下一代Rubin机架的拆解显示，PCB成为价值增幅显著的下游零部件；半导体、光纤、算力租赁等前期热门板块回调，科技赛道在昨日普涨后出现分歧整理。\n" +
      "新浪财经早报：收录“人民日报：华为正式发表半导体领域新定律”“2031年等效1.4纳米，华为提出的韬定律到底是什么？”“‘韬（τ）定律’有何影响？行业独家解读”“一个‘韬’字，带动板块大涨！今天，A股出现三大异象”等线索。\n" +
      "陆家嘴财经早餐/Wind万得：A股放量上攻，科创50涨5.88%，成交额3.23万亿元，半导体产业链核心爆发；三星电子实现全球首个900层级V-NAND原型系统，阿里达摩院玄铁9系列处理器完成对Android 16操作系统适配。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "√",
    sina: "√",
    ths: "",
  },
  {
    date: "2026/5/26",
    title: "国家能源局发布1-4月电力装机数据，风电光伏延续高增",
    brief:
      "国家能源局发布1-4月全国电力工业统计数据，截至4月底，全国累计发电装机容量39.9亿千瓦，同比增长14.2%。其中太阳能发电装机容量12.5亿千瓦，同比增长26.2%；风电装机容量6.6亿千瓦，同比增长22.0%。该数据说明新能源装机仍保持高增速，电力系统扩容、绿电消纳、新型电力系统和电网投资仍是政策与产业跟踪重点，也能和AI数据中心、电力需求增长等中长期主线形成衔接。",
    source:
      "财联社早报：国家能源局发布1-4月全国电力统计数据，截至4月底，全国累计发电装机容量39.9亿千瓦，同比增长14.2%；太阳能发电装机容量12.5亿千瓦，同比增长26.2%；风电装机容量6.6亿千瓦，同比增长22.0%。\n" +
      "财联社午报：电力板块表现活跃，国家能源局数据显示，截至4月底全国累计发电装机容量39.9亿千瓦，同比增长14.2%。\n" +
      "陆家嘴财经早餐/Wind万得：国家能源局数据显示，截至4月底，全国累计发电装机容量39.9亿千瓦，同比增长14.2%；太阳能、风电装机分别同比增长26.2%和22%。",
    platformCommentary: "",
    analysis: "",
    lujiazui: "√",
    cls: "√",
    sina: "",
    ths: "",
  },
];

const sources = [
  [
    "财联社早报",
    "已定位",
    "https://www.cls.cn/detail/2381183",
    "2026-05-26 07:00；有声早报；用于财联社早餐+午餐列。",
  ],
  [
    "财联社午报",
    "已定位",
    "https://www.cls.cn/detail/2381448",
    "2026-05-26 12:14；午报；用于财联社早餐+午餐列。",
  ],
  [
    "新浪财经早报",
    "已定位",
    "https://finance.sina.cn/zaobao/app.d.html",
    "移动早报聚合页，标题列表可回查；不是传统新浪证券单篇早报正文页。",
  ],
  [
    "陆家嘴财经早餐",
    "已定位",
    "https://m.sohu.com/a/1027588556_99992453",
    "Wind万得搜狐号文字版，2026-05-26。",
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

  const widths = [100, 260, 460, 610, 300, 300, 78, 90, 90, 78];
  for (let i = 0; i < widths.length; i += 1) {
    const col = String.fromCharCode("A".charCodeAt(0) + i);
    sheet.getRange(`${col}1:${col}5`).format.columnWidthPx = widths[i];
  }
  sheet.getRange("A1:J1").format.rowHeightPx = 34;
  sheet.getRange("A2:J2").format.rowHeightPx = 34;
  sheet.getRange("A3:J3").format.rowHeightPx = 250;
  sheet.getRange("A4:J4").format.rowHeightPx = 275;
  sheet.getRange("A5:J5").format.rowHeightPx = 225;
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
  src.getRange("A2:D5").values = sources;
  src.getRange("A2:D5").format = {
    font: { name: "Microsoft YaHei", size: 10 },
    wrapText: true,
    verticalAlignment: "middle",
  };
  const srcWidths = [170, 120, 560, 560];
  for (let i = 0; i < srcWidths.length; i += 1) {
    const col = String.fromCharCode("A".charCodeAt(0) + i);
    src.getRange(`${col}1:${col}5`).format.columnWidthPx = srcWidths[i];
  }
  src.getRange("A1:D1").format.rowHeightPx = 30;
  src.getRange("A2:D5").format.rowHeightPx = 62;
  src.freezePanes.freezeRows(1);

  const inspect = await workbook.inspect({
    kind: "table",
    range: "今日入表草稿!A1:J5",
    include: "values",
    tableMaxRows: 5,
    tableMaxCols: 10,
    tableMaxCellChars: 120,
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
