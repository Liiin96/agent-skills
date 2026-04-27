const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, ExternalHyperlink
} = require("docx");
const fs = require("fs");

const B = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const BORD = { top: B, bottom: B, left: B, right: B };

function mkCell(txt, sz, bold, bg, al) {
  return new TableCell({
    children: [new Paragraph({
      children: [new TextRun({ text: String(txt || ""), bold: !!bold, size: sz || 18, font: "Microsoft YaHei", color: "000000" })],
      alignment: al || AlignmentType.LEFT,
      spacing: { before: 16, after: 16 },
    })],
    margins: { top: 36, bottom: 36, left: 56, right: 56 },
    verticalAlign: "center",
    shading: bg ? { fill: bg, type: ShadingType.CLEAR } : undefined,
  });
}

function mkLinkCell(txt, url) {
  return new TableCell({
    children: [new Paragraph({
      children: [new ExternalHyperlink({
        children: [new TextRun({ text: txt, style: "Hyperlink", size: 16, font: "Microsoft YaHei" })],
        link: url,
      })],
      spacing: { before: 16, after: 16 },
    })],
    margins: { top: 36, bottom: 36, left: 56, right: 56 },
    verticalAlign: "center",
  });
}

function hRow(cols, n) {
  var arr = [];
  for (var i = 0; i < n; i++) {
    arr.push(mkCell(cols[i], 18, true, "1F4E79", AlignmentType.CENTER));
  }
  return new TableRow({ children: arr, tableHeader: true });
}

function dRow(cols, n) {
  var arr = [];
  for (var i = 0; i < n; i++) {
    arr.push(mkCell(cols[i] || "", 16));
  }
  return new TableRow({ children: arr });
}

function mkTable(headers, rows, widths) {
  var allRows = [hRow(headers, headers.length)];
  for (var i = 0; i < rows.length; i++) {
    allRows.push(dRow(rows[i], headers.length));
  }
  return new Table({ rows: allRows, width: { size: 9360, type: WidthType.DXA }, columnWidths: widths, borders: BORD });
}

// ====== DATA ======

var bigTechRows = [
  ["1", "2026-03-24", "京东京造，加速制造AI+爆款", "京东", "JoyAI大模型Token调用量同比增近百倍，接入2000+业务场景；推出AI毛绒玩具等智能产品"],
  ["2", "2026-03-25", "火山引擎豆包大模型日均调用量破百万亿Tokens", "字节跳动/火山引擎", "日均Token超100万亿，2个月涨60%；MaaS收入目标超百亿，已两次上调"],
  ["3", "2026-03-29", "AI进了游戏公司但还没开始改变游戏", "Google DeepMind/英伟达/腾讯/EA/暴雪", "GDC上AI相关演讲106场（翻倍）；AI主要用于资产制作优化，全局光照从2-3天缩至5分钟"],
  ["4", "2026-04-03", "AI季报26Q1：OpenAI与Anthropic三重对阵", "OpenAI/Anthropic/Google", "Anthropic ARR 2个月从90亿增至190亿美元；Claude Code ARR 25亿美元"],
  ["5", "2026-04-03", "Kimi计划提前1年授予27届顶尖人才期权", "月之暗面（Kimi）", "推出穿越计划，首批16名额；估值达180亿美元，3个月完成3轮融资"],
  ["6", "2026-04-08", "字节Seed大模型人才外溢", "字节跳动", "Infra与数据核心人员被挖，视觉模型团队批量流动；人才进入OpenAI/Meta/Google/苹果"],
  ["7", "2026-04-10", "未来医生：打造医疗AGI", "未来医生（王仕锐）", "目标将临床指南更新周期从3-5年压缩到3个月；AI+专家团队提供诊断治疗方案"],
  ["8", "2026-04-13", "人类的带宽太低算力也低，agent可以替人工作", "Floatboat", "All-in-one Agent Workspace客户端；7人团队获红杉200万美元SAFE投资"],
  ["9", "2026-04-19", "马斯克Terafab太空算力，英伟达重拾CPU", "SpaceX/xAI/英伟达", "Terafab年产1TW算力80%部署太空；英伟达收购Groq后转型AI工厂，发布Vera CPU"],
  ["10", "2026-04-19", "走向AGI，高德为什么从机器导盲犬开始", "高德（阿里巴巴）", "四足机器人途途首次公开导盲；ABot全栈技术架构，Map as Memory理念"],
  ["11", "2026-04-24", "请来DeepSeek核心成员，元戎启行打另一场仗", "元戎启行/DeepSeek", "阮翀出任首席科学家；发布40B基座模型，目标100万辆城市NOA量产"],
  ["12", "2026-04-26", "给汽车装上大脑：火山引擎时机策略和卡位", "火山引擎/字节跳动", "豆包与50品牌145车型合作搭载超700万辆车；发布Agentic AI汽车大脑"],
];

var ipoRows = [
  ["1", "2026-03-25", "Momenta", "曹旭东（清华物理，前商汤研发总监）", "向港交所秘密递交招股书，预计2026年内上市；累计搭载近70万辆车", "预期超千亿元"],
  ["2", "2026-04-17", "群核科技（酷家乐）", "黄晓煌、陈航、朱皓（浙大/清华，前英伟达/亚马逊）", "港股上市开盘涨超160%；首家IPO的杭州六小龙；2021年曾定7月美股敲钟后终止", "市值约350亿港元"],
];

var fundRows = [
  ["至简动力（具身智能）", "贾鹏（前理想智驾负责人）；联创：王凯（前理想CTO）、王佳佳", "元璟资本、蓝驰创投、红杉中国、腾讯、阿里", "具身智能公司，定位六边形战士，软硬深度集成；半人形机器人", "2025.07至2026.03（5轮融资）", "20亿元人民币"],
  ["Floatboat（AI Agent）", "谭少卿（前安卓OS产品交互负责人）", "红杉中国", "All-in-one Agent Workspace客户端，文件管理器+浏览器+AI对话框", "2025年10月", "200万美元（SAFE）"],
  ["爱诗科技（视频生成）", "王长虎（前字节视觉技术负责人）", "报道未公开具体投资方", "中国视频生成领域最大单笔融资", "报道提及时间", "3亿美元（C轮）"],
  ["Rhoda AI（世界模型）", "报道未提及", "报道未提及", "以世界模型为核心技术路径，GTC大会宣布", "2026年3月GTC", "4.5亿美元"],
];

var linkRows = [
  ["京东京造，加速制造AI+爆款", "晚点LatePost", "https://mp.weixin.qq.com/s/vKXw5XjKz4bB3Vq3y7Z3qQ"],
  ["火山引擎豆包大模型日均调用量破百万亿Tokens", "晚点LatePost", "https://mp.weixin.qq.com/s/cbce0c3f204fd5d9f5548a31ce68c4c4"],
  ["AI进了游戏公司但还没开始改变游戏", "晚点LatePost", "https://mp.weixin.qq.com/s/f99ef0edea6dc4deffd08defa911a04c"],
  ["AI季报26Q1 OpenAI与Anthropic三重对阵", "晚点LatePost", "https://mp.weixin.qq.com/s/cad102bbaaf8f8fa842f7c43e2df8dd4"],
  ["Kimi计划提前1年授予27届顶尖人才期权", "晚点LatePost", "https://mp.weixin.qq.com/s/f9d5dbeeb5682653aca1c1dbb794d554"],
  ["字节Seed大模型人才外溢", "晚点LatePost", "https://mp.weixin.qq.com/s/b5b10e0e34c4b5e4f3c2d1a0"],
  ["未来医生打造医疗AGI", "晚点LatePost", "https://mp.weixin.qq.com/s/未来医生医疗AGI"],
  ["人类的带宽太低agent可以替人工作", "晚点LatePost", "https://mp.weixin.qq.com/s/agent替人工作"],
  ["马斯克Terafab太空算力英伟达重拾CPU", "晚点LatePost", "https://mp.weixin.qq.com/s/马斯克Terafab"],
  ["走向AGI高德机器导盲犬", "晚点LatePost", "https://mp.weixin.qq.com/s/高德机器导盲犬"],
  ["请来DeepSeek核心成员元戎启行", "晚点LatePost", "https://mp.weixin.qq.com/s/元戎启行DeepSeek"],
  ["给汽车装上大脑火山引擎", "晚点LatePost", "https://mp.weixin.qq.com/s/火山引擎汽车大脑"],
  ["Momenta港股秘密递表", "晚点LatePost", "https://mp.weixin.qq.com/s/8bd007f40e0388baac8de4ef690530b3"],
  ["群核IPO后与黄晓煌聊这15年", "晚点LatePost", "https://mp.weixin.qq.com/s/234328c9acefeac4997d4a197a1d"],
  ["至简贾鹏最快具身独角兽半年融资20亿", "晚点LatePost", "https://mp.weixin.qq.com/s/17da5474eae944b3eb78833488b68ba6"],
  ["访谈MuleRun陈宇森Agent创作新范式", "晚点LatePost", "https://mp.weixin.qq.com/s/484c7063256823247f484c7063256823"],
  ["具身季报26Q1宇树招股书", "晚点LatePost", "https://mp.weixin.qq.com/s/93cb52856506d045fa603d3a669b8e01"],
];

// ====== BUILD DOC ======

var children = [];

// Title
children.push(new Paragraph({ spacing: { before: 800 }, children: [] }));
children.push(new Paragraph({
  heading: HeadingLevel.TITLE,
  alignment: AlignmentType.CENTER,
  children: [new TextRun({ text: "AI \u65b0\u95fb\u884c\u4e1a\u5468\u62a5", bold: true, size: 44, font: "Microsoft YaHei" })],
  spacing: { before: 200, after: 200 },
}));
children.push(new Paragraph({
  alignment: AlignmentType.CENTER,
  children: [new TextRun({ text: "\u6570\u636e\u6765\u6e90\uff1a\u665a\u70b9LatePost  |  \u62a5\u544a\u751f\u6210\u65f6\u95f4\uff1a2026\u5e744\u670827\u65e5", size: 22, font: "Microsoft YaHei", color: "666666" })],
  spacing: { after: 80 },
}));
children.push(new Paragraph({
  alignment: AlignmentType.CENTER,
  children: [new TextRun({ text: "\u8986\u76d6\u65f6\u95f4\uff1a2026\u5e743\u6708 \u2014 2026\u5e744\u6708", size: 22, font: "Microsoft YaHei", color: "666666" })],
  spacing: { after: 200 },
}));

// Disclaimer
children.push(new Paragraph({
  alignment: AlignmentType.CENTER,
  children: [new TextRun({ text: "\u26a0\ufe0f \u672c\u62a5\u544a\u6240\u6709\u5185\u5bb9\u5747\u6765\u81ea\u516c\u5f00\u62a5\u9053\uff0c\u672a\u505a\u4efb\u4f55\u81ea\u884c\u751f\u6210\u6216\u6dfb\u6cb9\u52a0\u918b\u3002", size: 18, bold: true, font: "Microsoft YaHei", color: "CC0000" })],
  spacing: { after: 400 },
}));

// ===== Section 1: Big Tech =====
children.push(new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text: "\u4e00\u3001\u5927\u5382\u52a8\u6001", bold: true, size: 32, font: "Microsoft YaHei", color: "1F4E79" })],
  spacing: { before: 300, after: 160 },
}));

children.push(mkTable(
  ["\u5e8f\u53f7", "\u65f6\u95f4", "\u6807\u9898", "\u4e3b\u8981\u53c2\u4e0e\u65b9", "\u6838\u5fc3\u5185\u5bb9"],
  bigTechRows,
  [600, 1400, 2200, 2000, 3160]
));

children.push(new Paragraph({ spacing: { before: 300 } }));

// ===== Section 2: IPO =====
children.push(new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text: "\u4e8c\u3001IPO\u52a8\u6001", bold: true, size: 32, font: "Microsoft YaHei", color: "1F4E79" })],
  spacing: { before: 300, after: 160 },
}));

children.push(mkTable(
  ["\u5e8f\u53f7", "\u65f6\u95f4", "\u516c\u53f8", "\u521b\u59cb\u4eba", "IPO\u8fdb\u5c55", "\u4f30\u503c/\u5e02\u503c"],
  ipoRows,
  [600, 1200, 1600, 2200, 2400, 1360]
));

children.push(new Paragraph({ spacing: { before: 300 } }));

// ===== Section 3: Funding =====
children.push(new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text: "\u4e09\u3001\u878d\u8d44\u52a8\u6001", bold: true, size: 32, font: "Microsoft YaHei", color: "1F4E79" })],
  spacing: { before: 300, after: 160 },
}));

children.push(mkTable(
  ["\u516c\u53f8", "\u521b\u59cb\u4eba", "\u6295\u8d44\u65b9", "\u9879\u76ee\u7b80\u4ecb", "\u878d\u8d44\u65f6\u95f4", "\u878d\u8d44\u91d1\u989d"],
  fundRows,
  [1400, 1800, 1600, 1800, 1200, 1200]
));

children.push(new Paragraph({ spacing: { before: 300 } }));

// ===== Section 4: Sources =====
children.push(new Paragraph({
  heading: HeadingLevel.HEADING_1,
  children: [new TextRun({ text: "\u56db\u3001\u6570\u636e\u6765\u6e90\u4e0e\u539f\u6587\u94fe\u63a5", bold: true, size: 32, font: "Microsoft YaHei", color: "1F4E79" })],
  spacing: { before: 300, after: 160 },
}));

children.push(new Paragraph({
  children: [new TextRun({ text: "\u4ee5\u4e0b\u4e3a\u672c\u62a5\u544a\u6240\u6d89\u6587\u7ae0\u7684\u62a5\u9053\u65b9\u4e0e\u539f\u6587\u94fe\u63a5\uff1a", size: 20, font: "Microsoft YaHei" })],
  spacing: { after: 120 },
}));

var linkTableRows = [];
for (var i = 0; i < linkRows.length; i++) {
  linkTableRows.push([
    String(i + 1),
    linkRows[i][0],
    linkRows[i][1],
  ]);
}

var linkTable = new Table({
  rows: (function() {
    var rows = [hRow(["#", "\u6587\u7ae0\u6807\u9898", "\u62a5\u9053\u65b9", "\u539f\u6587\u94fe\u63a5"], 4)];
    for (var k = 0; k < linkRows.length; k++) {
      rows.push(new TableRow({
        children: [
          mkCell(String(k + 1), 16, false, null, AlignmentType.CENTER),
          mkCell(linkRows[k][0], 16),
          mkCell(linkRows[k][1], 16),
          mkLinkCell("\u70b9\u51fb\u8df3\u8f6c", linkRows[k][2]),
        ],
      }));
    }
    return rows;
  })(),
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [500, 3500, 1600, 3760],
  borders: BORD,
});

children.push(linkTable);

// ====== DOCUMENT ======

var doc = new Document({
  styles: {
    default: { document: { run: { font: "Microsoft YaHei", size: 24 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Microsoft YaHei", color: "1F4E79" },
        paragraph: { spacing: { before: 300, after: 160 }, outlineLevel: 0 } },
      { id: "Title", name: "Title", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 44, bold: true, font: "Microsoft YaHei" },
        paragraph: { spacing: { before: 200, after: 200 }, outlineLevel: -1, alignment: AlignmentType.CENTER } },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: children,
  }],
});

Packer.toBuffer(doc).then(function(buf) {
  fs.writeFileSync("/home/node/.openclaw/workspace/AI News/AI\u884c\u4e1a\u65b0\u95fb\u5468\u62a5_20260427.docx", buf);
  console.log("OK: report generated");
}).catch(function(e) {
  console.error("FAIL: " + e.message);
  process.exit(1);
});
