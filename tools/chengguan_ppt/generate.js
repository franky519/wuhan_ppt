const fs = require("fs");
const path = require("path");
const PptxGenJS = require("pptxgenjs");

const pptx = new PptxGenJS();
const W = 10;
const H = 5.625;
const FONT = "Microsoft YaHei";
const COLORS = {
  red: "8F111B",
  redSoft: "B43C43",
  paper: "F6F1EB",
  card: "FFFDFC",
  ink: "1F1A17",
  muted: "6E665F",
  line: "D8CEC3",
  rose: "F3E3DF",
  rose2: "EFD4D0",
  sand: "EEE3D2",
  gold: "C8A15A",
  green: "446B58",
  teal: "4A7080",
  white: "FFFFFF",
  black: "000000"
};
const S = pptx.ShapeType;
const OUT_PATH = path.resolve(__dirname, "../../exports/chengguan_ai_控违查违交流会.pptx");

const sources = {
  luohu:
    "来源：深圳市罗湖区人民政府，《罗湖区规划土地监察局2023年工作总结》，2023；域名：szlh.gov.cn",
  baiyun:
    "来源：广州市城市管理和综合执法局，《数字城管》，2024；域名：cg.gz.gov.cn",
  gongshu:
    "来源：杭州政协网，《“智能侦查”添助力 “闭环处置”更给力》，2024；域名：hzzx.gov.cn",
  wuhanGov:
    "来源：武汉市人民政府，《武汉城管部门使用无人机查处违建》，2024；域名：wuhan.gov.cn",
  haizhu:
    "来源：广州市人民政府，《“鹰眼”赋能 城市治理变“智”理》，2025；域名：gz.gov.cn",
  pudong:
    "来源：上海市城市管理行政执法局，《直击引领区丨全国首创！浦东城管率先开启无人机城市监管新模式》，2024；域名：cgzf.sh.gov.cn",
  wuhanPlatform:
    "来源：武汉市城市管理执法委员会，《AI+无人机 武汉城管迭代升级智慧控查违》，2025；域名：cgw.wuhan.gov.cn",
  conghua:
    "来源：广州市从化区人民政府，《法治政府建设年度报告（部门）》，2026；域名：conghua.gov.cn"
};

const sourceBrief = {
  luohu: "罗湖2023工作总结｜szlh.gov.cn",
  baiyun: "白云数字城管｜cg.gz.gov.cn",
  gongshu: "拱墅“智能侦查”｜hzzx.gov.cn",
  wuhanGov: "武汉城管部门查处违建｜wuhan.gov.cn",
  haizhu: "海珠“鹰眼”试点｜gz.gov.cn",
  pudong: "浦东无人机城市监管新模式｜cgzf.sh.gov.cn",
  wuhanPlatform: "武汉智慧控查违升级｜cgw.wuhan.gov.cn",
  conghua: "从化法治政府建设报告｜conghua.gov.cn"
};

const fullSources = [
  "1. 深圳市罗湖区人民政府｜罗湖区规划土地监察局2023年工作总结\nhttps://www.szlh.gov.cn/zwgk/ghjh/jhzj/content/post_11097257.html",
  "2. 广州市城市管理和综合执法局｜数字城管\nhttps://cg.gz.gov.cn/ztzl/cgkj/szcg/content/post_9761693.html",
  "3. 杭州政协网｜“智能侦查”添助力 “闭环处置”更给力\nhttps://www.hzzx.gov.cn/cshz/content/2024-08/20/content_8775983.htm",
  "4. 武汉市人民政府｜武汉城管部门使用无人机查处违建\nhttps://www.wuhan.gov.cn/whyw/bmdt/202412/t20241217_2499371.shtml",
  "5. 广州市人民政府｜“鹰眼”赋能 城市治理变“智”理\nhttps://www.gz.gov.cn/zt/gzlfzgzld/gzgzlfz/content/post_10424696.html",
  "6. 上海市城市管理行政执法局｜直击引领区丨全国首创！浦东城管率先开启无人机城市监管新模式\nhttps://cgzf.sh.gov.cn/channel_8/20240415/95e2c01456aa4fd084b40f0252f83d8b.html",
  "7. 武汉市城市管理执法委员会｜AI+无人机 武汉城管迭代升级智慧控查违\nhttps://cgw.wuhan.gov.cn/CGYW_13530/CWKW_13556/202501/t20250102_2511707.shtml",
  "8. 广州市从化区人民政府｜法治政府建设年度报告（部门）\nhttps://www.conghua.gov.cn/zwgk/zjgb/yfxzbgbm/content/post_10661082.html"
];

function makeShadow(opacity = 0.1) {
  return {
    type: "outer",
    color: COLORS.black,
    blur: 2,
    offset: 1,
    angle: 45,
    opacity
  };
}

function baseText(size, color = COLORS.ink, bold = false) {
  return {
    fontFace: FONT,
    fontSize: size,
    color,
    bold,
    margin: 0,
    breakLine: false
  };
}

function addHeader(slide, section, title, pageNo) {
  slide.background = { color: COLORS.paper };
  slide.addShape(S.rect, {
    x: 0,
    y: 0,
    w: 2.2,
    h: 0.56,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addText(section, {
    x: 0.28,
    y: 0.14,
    w: 1.6,
    h: 0.2,
    fontFace: FONT,
    fontSize: 11,
    bold: true,
    color: COLORS.white,
    margin: 0
  });
  slide.addText(title, {
    x: 2.42,
    y: 0.12,
    w: 6.4,
    h: 0.22,
    fontFace: FONT,
    fontSize: 17,
    bold: true,
    color: COLORS.red,
    margin: 0
  });
  slide.addShape(S.line, {
    x: 0,
    y: 0.56,
    w: W,
    h: 0,
    line: { color: COLORS.line, width: 1 }
  });
  slide.addShape(S.ellipse, {
    x: 9.15,
    y: 0.08,
    w: 0.42,
    h: 0.42,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addText(String(pageNo).padStart(2, "0"), {
    x: 9.15,
    y: 0.17,
    w: 0.42,
    h: 0.12,
    fontFace: FONT,
    fontSize: 8,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
}

function addSourceBar(slide, sourceText) {
  slide.addShape(S.rect, {
    x: 0,
    y: 5.08,
    w: W,
    h: 0.545,
    fill: { color: COLORS.rose, transparency: 15 },
    line: { color: COLORS.line, width: 0.8 }
  });
  slide.addText(sourceText, {
    x: 0.32,
    y: 5.14,
    w: 9.1,
    h: 0.38,
    fontFace: FONT,
    fontSize: 6.7,
    color: COLORS.muted,
    margin: 0
  });
}

function addMiniNote(slide, text) {
  slide.addText(text, {
    x: 0.5,
    y: 4.92,
    w: 8.5,
    h: 0.15,
    fontFace: FONT,
    fontSize: 8,
    color: COLORS.muted,
    italic: true,
    margin: 0
  });
}

function addCard(slide, x, y, w, h, title, body, fill = COLORS.card, accent = COLORS.red) {
  slide.addShape(S.rect, {
    x,
    y,
    w,
    h,
    fill: { color: fill },
    line: { color: COLORS.line, width: 0.8 },
    shadow: makeShadow()
  });
  slide.addShape(S.rect, {
    x,
    y,
    w: 0.12,
    h,
    fill: { color: accent },
    line: { color: accent }
  });
  slide.addText(title, {
    x: x + 0.22,
    y: y + 0.14,
    w: w - 0.34,
    h: 0.22,
    fontFace: FONT,
    fontSize: 12.5,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  slide.addText(body, {
    x: x + 0.22,
    y: y + 0.42,
    w: w - 0.34,
    h: h - 0.56,
    fontFace: FONT,
    fontSize: 9.5,
    color: COLORS.muted,
    margin: 0,
    valign: "top"
  });
}

function addStatCard(slide, x, y, w, h, value, label, fill = COLORS.red, sub = "") {
  slide.addShape(S.rect, {
    x,
    y,
    w,
    h,
    fill: { color: fill },
    line: { color: fill },
    shadow: makeShadow(0.12)
  });
  slide.addText(value, {
    x: x + 0.16,
    y: y + 0.12,
    w: w - 0.32,
    h: 0.42,
    fontFace: FONT,
    fontSize: 23,
    bold: true,
    color: COLORS.white,
    margin: 0,
    align: "center"
  });
  slide.addText(label, {
    x: x + 0.14,
    y: y + 0.62,
    w: w - 0.28,
    h: 0.18,
    fontFace: FONT,
    fontSize: 9.5,
    color: COLORS.white,
    bold: true,
    margin: 0,
    align: "center"
  });
  if (sub) {
    slide.addText(sub, {
      x: x + 0.14,
      y: y + h - 0.22,
      w: w - 0.28,
      h: 0.12,
      fontFace: FONT,
      fontSize: 7.5,
      color: COLORS.white,
      margin: 0,
      align: "center"
    });
  }
}

function addBulletList(slide, x, y, w, items, size = 10, color = COLORS.ink, bulletColor = COLORS.red) {
  items.forEach((item, idx) => {
    const top = y + idx * 0.34;
    slide.addShape(S.rect, {
      x,
      y: top + 0.08,
      w: 0.07,
      h: 0.07,
      fill: { color: bulletColor },
      line: { color: bulletColor }
    });
    slide.addText(item, {
      x: x + 0.15,
      y: top,
      w: w - 0.15,
      h: 0.2,
      fontFace: FONT,
      fontSize: size,
      color,
      margin: 0
    });
  });
}

function addLabeledBlock(slide, x, y, w, label, text, labelColor = COLORS.red) {
  slide.addText(label, {
    x,
    y,
    w,
    h: 0.16,
    fontFace: FONT,
    fontSize: 8.5,
    bold: true,
    color: labelColor,
    margin: 0
  });
  slide.addText(text, {
    x,
    y: y + 0.16,
    w,
    h: 0.38,
    fontFace: FONT,
    fontSize: 9,
    color: COLORS.ink,
    margin: 0,
    valign: "top"
  });
}

function addTag(slide, x, y, text, fill = COLORS.red, color = COLORS.white, w = 0.92) {
  slide.addShape(S.rect, {
    x,
    y,
    w,
    h: 0.28,
    fill: { color: fill },
    line: { color: fill }
  });
  slide.addText(text, {
    x,
    y: y + 0.07,
    w,
    h: 0.1,
    fontFace: FONT,
    fontSize: 8.5,
    bold: true,
    color,
    align: "center",
    margin: 0
  });
}

function sourceLine(...keys) {
  return `来源：${keys.map((key) => sourceBrief[key]).join("； ")}`;
}

function addMatrixRow(slide, y, label, leftText, rightText, fill = COLORS.card) {
  slide.addShape(S.rect, {
    x: 0.55,
    y,
    w: 1.8,
    h: 0.47,
    fill: { color: COLORS.sand },
    line: { color: COLORS.line, width: 0.7 }
  });
  slide.addShape(S.rect, {
    x: 2.35,
    y,
    w: 3.55,
    h: 0.47,
    fill: { color: fill },
    line: { color: COLORS.line, width: 0.7 }
  });
  slide.addShape(S.rect, {
    x: 5.9,
    y,
    w: 3.55,
    h: 0.47,
    fill: { color: fill },
    line: { color: COLORS.line, width: 0.7 }
  });
  slide.addText(label, {
    x: 0.72,
    y: y + 0.13,
    w: 1.3,
    h: 0.12,
    fontFace: FONT,
    fontSize: 9,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  slide.addText(leftText, {
    x: 2.55,
    y: y + 0.1,
    w: 3.1,
    h: 0.18,
    fontFace: FONT,
    fontSize: 8.8,
    color: COLORS.ink,
    margin: 0
  });
  slide.addText(rightText, {
    x: 6.1,
    y: y + 0.1,
    w: 3.1,
    h: 0.18,
    fontFace: FONT,
    fontSize: 8.8,
    color: COLORS.ink,
    margin: 0
  });
}

function addStep(slide, x, y, w, h, num, title, body, fill = COLORS.card) {
  slide.addShape(S.rect, {
    x,
    y,
    w,
    h,
    fill: { color: fill },
    line: { color: COLORS.line, width: 0.8 },
    shadow: makeShadow(0.08)
  });
  slide.addShape(S.ellipse, {
    x: x + 0.12,
    y: y + 0.1,
    w: 0.28,
    h: 0.28,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addText(num, {
    x: x + 0.12,
    y: y + 0.17,
    w: 0.28,
    h: 0.08,
    fontFace: FONT,
    fontSize: 8,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
  slide.addText(title, {
    x: x + 0.48,
    y: y + 0.11,
    w: w - 0.58,
    h: 0.14,
    fontFace: FONT,
    fontSize: 10,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  slide.addText(body, {
    x: x + 0.16,
    y: y + 0.42,
    w: w - 0.32,
    h: 0.32,
    fontFace: FONT,
    fontSize: 8.2,
    color: COLORS.muted,
    margin: 0,
    valign: "top",
    align: "center"
  });
}

function addArrow(slide, x, y, w) {
  slide.addShape(S.chevron, {
    x,
    y,
    w,
    h: 0.24,
    fill: { color: COLORS.redSoft },
    line: { color: COLORS.redSoft }
  });
}

function addSplitPanel(slide, x, y, w, h, title, items, fill, titleColor, bulletColor) {
  slide.addShape(S.rect, {
    x,
    y,
    w,
    h,
    fill: { color: fill },
    line: { color: COLORS.line, width: 0.8 },
    shadow: makeShadow(0.08)
  });
  slide.addText(title, {
    x: x + 0.22,
    y: y + 0.18,
    w: w - 0.44,
    h: 0.2,
    fontFace: FONT,
    fontSize: 13,
    bold: true,
    color: titleColor,
    margin: 0
  });
  addBulletList(slide, x + 0.22, y + 0.52, w - 0.44, items, 10, COLORS.ink, bulletColor);
}

function slideCover() {
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.paper };
  slide.addShape(S.rect, {
    x: 0,
    y: 0,
    w: 0.88,
    h: H,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addText("城管系统交流材料 · 2026年3月", {
    x: 1.2,
    y: 0.72,
    w: 2.8,
    h: 0.18,
    fontFace: FONT,
    fontSize: 10,
    bold: true,
    color: COLORS.red,
    margin: 0
  });
  slide.addText(
    [
      { text: "AI 在控违查违中的应用", options: { ...baseText(25, COLORS.ink, true), breakLine: true } },
      { text: "案例、边界与本地切入点", options: baseText(23, COLORS.red, true) }
    ],
    {
      x: 1.2,
      y: 1.12,
      w: 5.8,
      h: 1.15,
      fontFace: FONT,
      margin: 0
    }
  );
  slide.addText("不是替代执法，而是让问题发现更早、证据固定更稳、处置闭环更快。", {
    x: 1.2,
    y: 2.48,
    w: 5.4,
    h: 0.36,
    fontFace: FONT,
    fontSize: 13.5,
    color: COLORS.muted,
    margin: 0
  });
  addTag(slide, 1.2, 3.12, "案例");
  addTag(slide, 2.28, 3.12, "边界");
  addTag(slide, 3.36, 3.12, "切口");
  slide.addShape(S.rect, {
    x: 6.9,
    y: 0.76,
    w: 2.35,
    h: 3.5,
    fill: { color: COLORS.card },
    line: { color: COLORS.line, width: 0.8 },
    shadow: makeShadow(0.12)
  });
  addCard(
    slide,
    7.18,
    1.02,
    1.8,
    0.82,
    "先看见",
    "从“群众投诉后再找”转向“系统持续感知”。",
    COLORS.rose,
    COLORS.red
  );
  addCard(
    slide,
    7.18,
    1.98,
    1.8,
    0.82,
    "再核实",
    "AI 把人从“找问题”里解放出来，人继续做事实认定。",
    COLORS.sand,
    COLORS.gold
  );
  addCard(
    slide,
    7.18,
    2.94,
    1.8,
    0.98,
    "闭环运行",
    "真正先进的不是单点设备，而是进入流程、制度和责任链条。",
    COLORS.rose,
    COLORS.redSoft
  );
  slide.addShape(S.line, {
    x: 1.2,
    y: 4.72,
    w: 7.95,
    h: 0,
    line: { color: COLORS.line, width: 1 }
  });
  slide.addText("主题对象：控违 / 查违业务骨干、管理者、试点推动者", {
    x: 1.2,
    y: 4.84,
    w: 4.6,
    h: 0.14,
    fontFace: FONT,
    fontSize: 9.5,
    color: COLORS.muted,
    margin: 0
  });
  slide.addText("目标：认知校准 → 现实验证 → 本地转化", {
    x: 6.05,
    y: 4.84,
    w: 2.95,
    h: 0.14,
    fontFace: FONT,
    fontSize: 9.5,
    bold: true,
    color: COLORS.red,
    align: "right",
    margin: 0
  });
}

function slide02() {
  const slide = pptx.addSlide();
  addHeader(slide, "01. 交流结构", "这场交流要回答的 3 个问题", 2);
  slide.addText("不是讲术语，而是帮现场形成三个判断。", {
    x: 0.62,
    y: 0.9,
    w: 4.8,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.5,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addCard(slide, 0.62, 1.35, 2.75, 2.22, "01｜AI 到底是什么", "它不是一个孤立的聊天机器人，而是一套可嵌入业务流程的能力。\n\n关键词：感知、理解、决策辅助。", COLORS.card, COLORS.red);
  addCard(slide, 3.62, 1.35, 2.75, 2.22, "02｜控违和查违差在哪", "控违更像异常检测，查违更像法律事实认定。\n\n同样叫 AI，成熟度并不一样。", COLORS.rose, COLORS.redSoft);
  addCard(slide, 6.62, 1.35, 2.75, 2.22, "03｜本地先从哪里切", "真正值得讨论的不是“要不要上”，而是先切哪个场景、怎么穿过约束。", COLORS.sand, COLORS.gold);
  addStatCard(slide, 0.74, 3.92, 2.45, 0.84, "10-15 分钟", "认知校准", COLORS.red);
  addStatCard(slide, 3.78, 3.92, 2.45, 0.84, "25-30 分钟", "案例拆解", COLORS.redSoft);
  addStatCard(slide, 6.82, 3.92, 2.45, 0.84, "15-20 分钟", "讨论转化", COLORS.green);
  addMiniNote(slide, "这份 PPT 更像“认知升级型座谈”的讲稿，不是技术扫盲。");
}

function slide03() {
  const slide = pptx.addSlide();
  addHeader(slide, "01. 认知校准", "先给结论：最该带走的 3 个判断", 3);
  slide.addText("先把判断立住，后面的案例才有抓手。", {
    x: 0.62,
    y: 0.92,
    w: 4.5,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.5,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addCard(slide, 0.62, 1.35, 8.76, 0.86, "判断一", "AI 不只是会聊天，而是一套能嵌入控违查违流程的能力体系。", COLORS.card, COLORS.red);
  addCard(slide, 0.62, 2.35, 8.76, 0.92, "判断二", "控违更接近规模化应用，查违更接近强辅助执法；两者的成熟度并不均匀。", COLORS.rose, COLORS.redSoft);
  addCard(slide, 0.62, 3.43, 8.76, 1.02, "判断三", "真正值得讨论的不是“要不要上 AI”，而是本地最适合从哪一个场景切入，怎样穿过法治、组织、数据、装备四个约束。", COLORS.sand, COLORS.gold);
  addSourceBar(slide, sourceLine("luohu", "baiyun", "pudong", "wuhanPlatform"));
}

function slide04() {
  const slide = pptx.addSlide();
  addHeader(slide, "01. 认知校准", "城管语境里的 AI，到底是什么", 4);
  slide.addText("一句话翻译：", {
    x: 0.62,
    y: 0.92,
    w: 1.2,
    h: 0.16,
    fontFace: FONT,
    fontSize: 11,
    color: COLORS.red,
    bold: true,
    margin: 0
  });
  slide.addText("最重要的不是“会说”，而是“会发现、会归类、会提醒、会留痕”。", {
    x: 0.62,
    y: 1.18,
    w: 4.2,
    h: 1.05,
    fontFace: FONT,
    fontSize: 25,
    bold: true,
    color: COLORS.ink,
    margin: 0,
    valign: "mid"
  });
  addCard(slide, 5.2, 0.98, 1.95, 1.32, "会发现", "无人机、遥感、图像比对先把疑似变化找出来。", COLORS.card, COLORS.red);
  addCard(slide, 7.28, 0.98, 1.95, 1.32, "会归类", "把“异常影像”翻译成可处理的业务线索。", COLORS.rose, COLORS.redSoft);
  addCard(slide, 5.2, 2.52, 1.95, 1.32, "会提醒", "形成工单、推送坐标、压缩发现到响应的时间。", COLORS.sand, COLORS.gold);
  addCard(slide, 7.28, 2.52, 1.95, 1.32, "会留痕", "把取证入口、流转过程和反馈动作沉淀下来。", COLORS.card, COLORS.green);
  slide.addShape(S.line, {
    x: 0.62,
    y: 3.98,
    w: 3.96,
    h: 0,
    line: { color: COLORS.red, width: 1.4 }
  });
  slide.addText("这也是它和普通办公助手最大的区别。", {
    x: 0.62,
    y: 4.12,
    w: 4,
    h: 0.18,
    fontFace: FONT,
    fontSize: 11.5,
    color: COLORS.muted,
    margin: 0
  });
}

function slide05() {
  const slide = pptx.addSlide();
  addHeader(slide, "01. 认知校准", "AI 落到业务里，其实是三层能力", 5);
  slide.addText("不要把它只理解成一个产品，更要理解成能力如何进入治理流程。", {
    x: 0.62,
    y: 0.9,
    w: 5.8,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.2,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  slide.addShape(S.rect, {
    x: 0.9,
    y: 1.48,
    w: 2.85,
    h: 0.85,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addShape(S.rect, {
    x: 1.2,
    y: 2.5,
    w: 2.25,
    h: 0.85,
    fill: { color: COLORS.redSoft },
    line: { color: COLORS.redSoft }
  });
  slide.addShape(S.rect, {
    x: 1.5,
    y: 3.52,
    w: 1.65,
    h: 0.85,
    fill: { color: COLORS.gold },
    line: { color: COLORS.gold }
  });
  slide.addText("感知能力", {
    x: 1.58,
    y: 1.77,
    w: 1.5,
    h: 0.14,
    fontFace: FONT,
    fontSize: 16,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
  slide.addText("理解能力", {
    x: 1.58,
    y: 2.79,
    w: 1.5,
    h: 0.14,
    fontFace: FONT,
    fontSize: 15,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
  slide.addText("决策辅助", {
    x: 1.65,
    y: 3.81,
    w: 1.35,
    h: 0.14,
    fontFace: FONT,
    fontSize: 14,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
  addCard(slide, 4.35, 1.38, 4.9, 0.92, "第一层｜看得见", "视觉识别、遥感图斑、语音与文本抽取，把原始信号转成“可观察对象”。", COLORS.card, COLORS.red);
  addCard(slide, 4.35, 2.42, 4.9, 0.92, "第二层｜连得上", "把识别结果接进业务流程，形成线索、坐标、工单和反馈要求。", COLORS.rose, COLORS.redSoft);
  addCard(slide, 4.35, 3.46, 4.9, 0.92, "第三层｜跑得稳", "不只是演示，而是常态、合法、可复盘地进入日常治理。", COLORS.sand, COLORS.gold);
}

function slide06() {
  const slide = pptx.addSlide();
  addHeader(slide, "01. 认知校准", "为什么说：控违成熟快于查违", 6);
  slide.addText("同样叫“AI+城管”，成熟度并不是均匀分布的。", {
    x: 0.62,
    y: 0.9,
    w: 4.8,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.2,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addCard(slide, 0.72, 1.38, 4.08, 2.72, "控违更成熟", "更像异常检测问题：\n有底图、有巡航、有比对机制，AI 就能先把“哪里疑似变了”找出来。", COLORS.card, COLORS.red);
  addCard(slide, 5.12, 1.38, 4.08, 2.72, "查违更复杂", "更像法律事实认定问题：\n审批手续、产权边界、建筑性质、程序合法性，最终都还要回到人。", COLORS.rose, COLORS.redSoft);
  slide.addShape(S.rect, {
    x: 1.02,
    y: 3.22,
    w: 3.3,
    h: 0.18,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addShape(S.rect, {
    x: 5.42,
    y: 3.22,
    w: 2.35,
    h: 0.18,
    fill: { color: COLORS.redSoft },
    line: { color: COLORS.redSoft }
  });
  slide.addText("更接近规模化应用", {
    x: 1.02,
    y: 3.44,
    w: 3.3,
    h: 0.14,
    fontFace: FONT,
    fontSize: 10,
    bold: true,
    color: COLORS.red,
    align: "center",
    margin: 0
  });
  slide.addText("更接近强辅助执法", {
    x: 5.2,
    y: 3.44,
    w: 2.85,
    h: 0.14,
    fontFace: FONT,
    fontSize: 10,
    bold: true,
    color: COLORS.redSoft,
    align: "center",
    margin: 0
  });
  addBulletList(slide, 1.05, 4.08, 3.4, ["常态巡航", "变化发现", "自动派单"], 10, COLORS.ink, COLORS.red);
  addBulletList(slide, 5.35, 4.08, 3.5, ["航拍取证", "坐标定位", "流转监督"], 10, COLORS.ink, COLORS.redSoft);
  addSourceBar(slide, sourceLine("baiyun", "pudong", "wuhanPlatform"));
}

function slide07() {
  const slide = pptx.addSlide();
  addHeader(slide, "02. 二分法框架", "控违 / 查违 对照矩阵", 7);
  slide.addShape(S.rect, {
    x: 2.35,
    y: 1.02,
    w: 3.55,
    h: 0.52,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addShape(S.rect, {
    x: 5.9,
    y: 1.02,
    w: 3.55,
    h: 0.52,
    fill: { color: COLORS.redSoft },
    line: { color: COLORS.redSoft }
  });
  slide.addText("控违", {
    x: 2.35,
    y: 1.18,
    w: 3.55,
    h: 0.12,
    fontFace: FONT,
    fontSize: 14,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
  slide.addText("查违", {
    x: 5.9,
    y: 1.18,
    w: 3.55,
    h: 0.12,
    fontFace: FONT,
    fontSize: 14,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
  addMatrixRow(slide, 1.62, "核心目标", "早发现、早介入、遏制新增", "核查、认定、查处、整改");
  addMatrixRow(slide, 2.14, "AI 最擅长", "变化发现、疑似识别、自动派单", "航拍取证、坐标定位、线索流转", COLORS.rose);
  addMatrixRow(slide, 2.66, "当前成熟度", "高", "中", COLORS.card);
  addMatrixRow(slide, 3.18, "可规模化", "较强", "有条件", COLORS.rose);
  addMatrixRow(slide, 3.7, "能否替代人工判断", "不能", "更不能", COLORS.card);
  addMiniNote(slide, "这张表的价值，不是做静态分类，而是帮助现场先分清“哪个环节更适合先试点”。");
  addSourceBar(slide, sourceLine("luohu", "baiyun", "pudong", "wuhanPlatform"));
}

function slide08() {
  const slide = pptx.addSlide();
  addHeader(slide, "02. 二分法框架", "真正要看的，是整条流程链", 8);
  slide.addText("技术不是一个孤点，而是要进入“识别—线索—工单—核查—处置—反馈”的链条。", {
    x: 0.62,
    y: 0.9,
    w: 6.8,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.2,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addStep(slide, 0.48, 1.72, 1.35, 1.4, "1", "识别", "无人机 / 遥感 / 图像比对", COLORS.card);
  addArrow(slide, 1.9, 2.31, 0.32);
  addStep(slide, 2.28, 1.72, 1.35, 1.4, "2", "线索", "变化区域、经纬度、疑似标签", COLORS.rose);
  addArrow(slide, 3.7, 2.31, 0.32);
  addStep(slide, 4.08, 1.72, 1.35, 1.4, "3", "工单", "推送属地、明确核查要求", COLORS.card);
  addArrow(slide, 5.5, 2.31, 0.32);
  addStep(slide, 5.88, 1.72, 1.35, 1.4, "4", "核查", "现场复核、补证、核实手续", COLORS.rose);
  addArrow(slide, 7.3, 2.31, 0.32);
  addStep(slide, 7.68, 1.72, 1.35, 1.4, "5", "处置", "立案、整改、依法查处", COLORS.card);
  slide.addShape(S.line, {
    x: 0.74,
    y: 3.62,
    w: 8.32,
    h: 0,
    line: { color: COLORS.line, width: 1.2 }
  });
  addCard(slide, 0.72, 3.86, 3.98, 0.86, "AI 更擅长前半程", "把“发现成本”打下来，让系统先看见问题。", COLORS.card, COLORS.red);
  addCard(slide, 5.02, 3.86, 3.98, 0.86, "人更关键在后半程", "事实认定、法律适用、程序完备，仍然需要执法人员完成。", COLORS.rose, COLORS.redSoft);
  addSourceBar(slide, sourceLine("baiyun", "pudong", "wuhanPlatform"));
}

function slide09() {
  const slide = pptx.addSlide();
  addHeader(slide, "03. 控违案例", "案例 1：罗湖 + 拱墅，说明控违为什么更容易先做起来", 9);
  addTag(slide, 0.72, 0.94, "深圳罗湖", COLORS.red, COLORS.white, 1.18);
  addTag(slide, 5.15, 0.94, "杭州拱墅", COLORS.redSoft, COLORS.white, 1.18);
  addCard(slide, 0.72, 1.3, 3.92, 3.25, "罗湖 2023", "技术组合：三维模型 + 无人机遥感 + 智能比对\n\n做到什么：常态化违建预警监测，结合“区级卫片”平台实现早发现、早制止、早整改。\n\n最值得记住：已经不是演示，而是融入日常治理流程。", COLORS.card, COLORS.red);
  addCard(slide, 5.15, 1.3, 3.92, 3.25, "拱墅 2024", "技术组合：AI + 无人机\n\n做到什么：盯住楼顶、女儿墙内侧、高层屋顶阳光房等地面难看见的区域。\n\n最值得记住：先把“肉眼看不见”的隐蔽新增锁定出来。", COLORS.rose, COLORS.redSoft);
  addStatCard(slide, 4.36, 2.06, 1.22, 0.92, "0 增量", "罗湖 2023", COLORS.red);
  addStatCard(slide, 4.36, 3.18, 1.22, 0.92, "死角锁定", "拱墅 2024", COLORS.gold);
  addSourceBar(slide, sourceLine("luohu", "gongshu"));
}

function slide10() {
  const slide = pptx.addSlide();
  addHeader(slide, "03. 控违案例", "案例 2：广州白云，把“识别—审核—派单”连成闭环", 10);
  slide.addText("白云案例的意义不在“飞起来”，而在“飞完以后能自动进入流程”。", {
    x: 0.62,
    y: 0.9,
    w: 6.6,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.2,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addStatCard(slide, 0.74, 1.42, 2.2, 1.12, "15 平方千米/天", "单个无人机机场日监测规模", COLORS.red);
  addStatCard(slide, 0.74, 2.74, 2.2, 1.12, "2 倍以上", "相对传统人工巡查效率提升", COLORS.redSoft);
  addCard(slide, 3.36, 1.3, 5.72, 1.16, "白云 2024 公开做法", "无人机按预设航线自动巡航，后台进行 AI 智能识别、比对分析和审核，再把疑似违法建设线索形成工单推送给属地镇街核查。", COLORS.card, COLORS.red);
  addStep(slide, 3.36, 2.88, 1.22, 1.15, "1", "自动巡航", "按预设航线飞", COLORS.rose);
  addArrow(slide, 4.62, 3.35, 0.28);
  addStep(slide, 4.95, 2.88, 1.22, 1.15, "2", "AI 识别", "筛出疑似变化", COLORS.card);
  addArrow(slide, 6.21, 3.35, 0.28);
  addStep(slide, 6.54, 2.88, 1.22, 1.15, "3", "审核", "后台复看与比对", COLORS.rose);
  addArrow(slide, 7.8, 3.35, 0.28);
  addStep(slide, 8.13, 2.88, 1.22, 1.15, "4", "派单", "推送镇街核查", COLORS.card);
  addMiniNote(slide, "这是典型的“控违自动化前端”：先把识别和进入流程这两件事做扎实。");
  addSourceBar(slide, sources.baiyun);
}

function slide11() {
  const slide = pptx.addSlide();
  addHeader(slide, "03. 控违案例", "案例 3：武汉 + 海珠，开始追求平台化与当天闭环", 11);
  addCard(slide, 0.62, 1.08, 4.6, 3.55, "武汉长江新区 2024", "体系：10 套智能机场、32 个重点监测区域、11 条巡查航线。\n\n频率：无人机每 10 天自动巡航一次，镜头精度 0.2 米。\n\n结果：2024 年内发现 1517 处疑似违建，其中 53 处认定为违建并已拆除。", COLORS.card, COLORS.red);
  addStatCard(slide, 0.9, 2.92, 1.02, 0.82, "10", "机场", COLORS.red);
  addStatCard(slide, 2.02, 2.92, 1.02, 0.82, "32", "区域", COLORS.redSoft);
  addStatCard(slide, 3.14, 2.92, 1.02, 0.82, "11", "航线", COLORS.gold);
  addStatCard(slide, 4.26, 2.92, 0.7, 0.82, "0.2m", "精度", COLORS.green);
  addCard(slide, 5.48, 1.08, 3.9, 3.55, "广州海珠 2025", "试点目标非常直接：\n\n当天飞行 → 当天对比 → 当天推送线索 → 当天处理。\n\n这说明最成熟的控违端追求的不是“更炫的设备”，而是把时间压缩到当日闭环。", COLORS.rose, COLORS.redSoft);
  addTag(slide, 6.08, 2.86, "当天飞", COLORS.red, COLORS.white, 0.92);
  addTag(slide, 7.08, 2.86, "当天比", COLORS.redSoft, COLORS.white, 0.92);
  addTag(slide, 8.08, 2.86, "当天推", COLORS.gold, COLORS.white, 0.92);
  addTag(slide, 7.08, 3.28, "当天处", COLORS.green, COLORS.white, 0.92);
  addSourceBar(slide, sourceLine("wuhanGov", "haizhu"));
}

function slide12() {
  const slide = pptx.addSlide();
  addHeader(slide, "03. 控违结论", "为什么控违更像“异常检测”问题", 12);
  slide.addText("控违更容易先做起来，不是因为它更简单，而是因为它面对的是“变化”，不是“争议”。", {
    x: 0.62,
    y: 0.9,
    w: 8.6,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.2,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addCard(slide, 0.72, 1.4, 1.56, 1.08, "底图", "要知道以前长什么样。", COLORS.card, COLORS.red);
  addArrow(slide, 2.35, 1.84, 0.34);
  addCard(slide, 2.76, 1.4, 1.56, 1.08, "巡航", "要持续拿到新的画面。", COLORS.rose, COLORS.redSoft);
  addArrow(slide, 4.39, 1.84, 0.34);
  addCard(slide, 4.8, 1.4, 1.56, 1.08, "比对", "把新旧画面自动对上。", COLORS.card, COLORS.gold);
  addArrow(slide, 6.43, 1.84, 0.34);
  addCard(slide, 6.84, 1.4, 1.56, 1.08, "阈值", "把疑似变化筛出来。", COLORS.rose, COLORS.green);
  addCard(slide, 0.72, 2.92, 4.08, 1.48, "为什么能规模化", "只要底图稳定、巡航频率可控、比对阈值可调，系统就能持续把“哪里像是新增了”先找出来。真正被打下来的，是发现成本。", COLORS.card, COLORS.red);
  addCard(slide, 5.12, 2.92, 4.08, 1.48, "为什么仍然不能跳过人", "它找到的是“变化”，不是“最终结论”。是否违建、适用哪条法、程序怎么走，仍然要回到人来判断。", COLORS.rose, COLORS.redSoft);
  addSourceBar(slide, sourceLine("baiyun", "wuhanGov", "haizhu"));
}

function slide13() {
  const slide = pptx.addSlide();
  addHeader(slide, "04. 查违案例", "案例 4：上海浦东，AI 已经能把疑似线索变成可核查入口", 13);
  addCard(slide, 0.62, 1.08, 4.16, 3.52, "浦东 2024", "建成由 16 个数字机场组成的无人机综合监管网络，覆盖浦东 80% 适航区域、约 850 平方公里。\n\n典型场景：AI 识别出别墅顶楼疑似新增违建，经研判审核形成工单推送；第二天执法人员按精准坐标和现场照片进行核查。", COLORS.card, COLORS.red);
  addStatCard(slide, 0.94, 2.94, 1.02, 0.82, "16", "数字机场", COLORS.red);
  addStatCard(slide, 2.06, 2.94, 1.02, 0.82, "80%", "适航覆盖", COLORS.redSoft);
  addStatCard(slide, 3.18, 2.94, 1.02, 0.82, "850", "平方公里", COLORS.gold);
  addCard(slide, 5.12, 1.08, 4.2, 1.04, "这件事的价值", "AI 已经能完成“发现—研判—工单化”的前半程，把问题变成一个明确、可核查的案件入口。", COLORS.rose, COLORS.redSoft);
  addStep(slide, 5.12, 2.42, 1.78, 1.22, "1", "常态巡检", "无人机持续看", COLORS.card);
  addArrow(slide, 6.98, 2.92, 0.28);
  addStep(slide, 7.3, 2.42, 1.78, 1.22, "2", "AI 识别", "锁定疑似新增", COLORS.rose);
  addArrow(slide, 6.98, 3.8, 0.28);
  addStep(slide, 5.12, 3.66, 1.78, 1.22, "3", "研判工单", "推送中队核查", COLORS.card);
  addArrow(slide, 7.3, 4.16, 0.28);
  addStep(slide, 7.62, 3.66, 1.46, 1.22, "4", "次日核实", "人到场定性", COLORS.rose);
  addSourceBar(slide, sources.pudong);
}

function slide14() {
  const slide = pptx.addSlide();
  addHeader(slide, "04. 查违案例", "案例 5：武汉平台闭环，AI 不止是拍一张照片", 14);
  slide.addText("如果白云像“自动化前端”，武汉更像“平台式运行”。", {
    x: 0.62,
    y: 0.9,
    w: 6.2,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.2,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addStep(slide, 0.7, 1.6, 1.42, 1.2, "1", "上传画面", "执法端采集", COLORS.card);
  addArrow(slide, 2.18, 2.07, 0.32);
  addStep(slide, 2.56, 1.6, 1.42, 1.2, "2", "AI 识别", "精准锁定变化", COLORS.rose);
  addArrow(slide, 4.04, 2.07, 0.32);
  addStep(slide, 4.42, 1.6, 1.42, 1.2, "3", "线索生成", "自动转案件入口", COLORS.card);
  addArrow(slide, 5.9, 2.07, 0.32);
  addStep(slide, 6.28, 1.6, 1.42, 1.2, "4", "任务派发", "直达基层", COLORS.rose);
  addArrow(slide, 7.76, 2.07, 0.32);
  addStep(slide, 8.14, 1.6, 1.12, 1.2, "5", "监督反馈", "闭环跟踪", COLORS.card);
  addCard(slide, 0.72, 3.22, 4.16, 1.28, "平台化意味着什么", "不是“多一个设备”，而是识别、线索、派发、核查、处置监督被整合成一套持续运行的机制。", COLORS.card, COLORS.red);
  addCard(slide, 5.1, 3.22, 4.16, 1.28, "这也是查违里最现实的价值", "AI 先把证据入口和流转效率做稳，让执法人员少花时间找问题，多花时间做有效判断。", COLORS.rose, COLORS.redSoft);
  addSourceBar(slide, sourceLine("wuhanGov", "wuhanPlatform"));
}

function slide15() {
  const slide = pptx.addSlide();
  addHeader(slide, "04. 查违边界", "最关键的边界：AI 能看出“像不像”，不能直接判“违不违法”", 15);
  addSplitPanel(
    slide,
    0.72,
    1.2,
    3.92,
    3.62,
    "AI 已经能稳定做",
    ["航拍取证", "变化识别", "电子证据入口", "坐标定位", "工单流转与监督"],
    COLORS.card,
    COLORS.green,
    COLORS.green
  );
  slide.addText("≠", {
    x: 4.7,
    y: 2.18,
    w: 0.64,
    h: 0.64,
    fontFace: FONT,
    fontSize: 36,
    bold: true,
    color: COLORS.red,
    align: "center",
    margin: 0
  });
  addSplitPanel(
    slide,
    5.36,
    1.2,
    3.92,
    3.62,
    "仍必须由人完成",
    ["审批手续核实", "产权边界确认", "建筑性质判断", "法律适用", "立案处罚与执行"],
    COLORS.rose,
    COLORS.red,
    COLORS.red
  );
  addSourceBar(slide, sourceLine("pudong", "wuhanPlatform", "conghua"));
}

function slide16() {
  const slide = pptx.addSlide();
  addHeader(slide, "05. 范式变化", "AI 正在把城管执法往另一种治理范式推进", 16);
  addCard(slide, 0.72, 1.24, 3.96, 3.4, "过去：经验巡查型", "群众投诉了、媒体曝光了、巡查碰到了，系统才进入处置流程。\n\n问题往往是事件驱动、线索零散、发现时间滞后。", COLORS.card, COLORS.red);
  addCard(slide, 5.28, 1.24, 3.96, 3.4, "现在：感知 / 证据 / 闭环驱动", "一部分治理能力被转成持续感知能力，识别、派单、核查、反馈被压成一个更稳定的闭环。", COLORS.rose, COLORS.redSoft);
  addBulletList(slide, 1.0, 3.32, 3.42, ["投诉后再动", "靠人眼和经验", "发现成本高", "闭环速度慢"], 10, COLORS.ink, COLORS.red);
  addBulletList(slide, 5.56, 3.32, 3.42, ["系统先看见", "证据入口更稳", "时间被压缩", "责任链更清楚"], 10, COLORS.ink, COLORS.green);
  slide.addShape(S.line, {
    x: 4.8,
    y: 1.54,
    w: 0,
    h: 2.86,
    line: { color: COLORS.line, width: 1.2, dash: "dash" }
  });
  addSourceBar(slide, sourceLine("luohu", "baiyun", "pudong", "wuhanPlatform"));
}

function slide17() {
  const slide = pptx.addSlide();
  addHeader(slide, "06. 本地落地", "真正的难点，不是买到设备，而是穿过 4 类约束", 17);
  slide.addShape(S.ellipse, {
    x: 4.12,
    y: 2.12,
    w: 1.78,
    h: 1.12,
    fill: { color: COLORS.red },
    line: { color: COLORS.red }
  });
  slide.addText("落地不是\n买设备", {
    x: 4.12,
    y: 2.38,
    w: 1.78,
    h: 0.34,
    fontFace: FONT,
    fontSize: 16,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
  addCard(slide, 0.72, 1.12, 3.0, 1.26, "法治约束", "非现场执法程序怎么走？\n电子证据的固定、传输、采信如何合规？", COLORS.card, COLORS.red);
  addCard(slide, 6.28, 1.12, 3.0, 1.26, "组织约束", "谁来牵头？\n巡查、审核、派单、核查、反馈的责任边界怎么划？", COLORS.rose, COLORS.redSoft);
  addCard(slide, 0.72, 3.42, 3.0, 1.26, "数据约束", "底图、历史影像、权限数据、审批数据能不能接得上？", COLORS.sand, COLORS.gold);
  addCard(slide, 6.28, 3.42, 3.0, 1.26, "装备约束", "飞行审批、机场布点、运维能力、算法准确率谁来兜底？", COLORS.card, COLORS.green);
  addSourceBar(slide, sourceLine("conghua", "wuhanPlatform"));
}

function addSourceEntry(slide, x, y, w, h, text, fill, accent) {
  const [title, url] = text.split("\n");
  slide.addShape(S.rect, {
    x,
    y,
    w,
    h,
    fill: { color: fill },
    line: { color: COLORS.line, width: 0.8 },
    shadow: makeShadow(0.06)
  });
  slide.addShape(S.rect, {
    x,
    y,
    w: 0.1,
    h,
    fill: { color: accent },
    line: { color: accent }
  });
  slide.addText(title, {
    x: x + 0.16,
    y: y + 0.12,
    w: w - 0.28,
    h: 0.24,
    fontFace: FONT,
    fontSize: 8.4,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  slide.addText(url, {
    x: x + 0.16,
    y: y + 0.48,
    w: w - 0.28,
    h: 0.18,
    fontFace: FONT,
    fontSize: 6.1,
    color: COLORS.muted,
    margin: 0
  });
}

function slide18() {
  const slide = pptx.addSlide();
  addHeader(slide, "07. 讨论入口", "讨论题 1：本地最痛的环节，到底在哪里", 18);
  slide.addText("如果先不谈技术，只从流程看，哪个环节最耗人、最耗时、最容易反复？", {
    x: 0.62,
    y: 0.92,
    w: 7.6,
    h: 0.28,
    fontFace: FONT,
    fontSize: 17,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addCard(slide, 0.72, 1.7, 2.02, 1.88, "发现难", "新增违建总是靠投诉、靠碰见，系统无法持续看见。", COLORS.card, COLORS.red);
  addCard(slide, 2.96, 1.7, 2.02, 1.88, "取证难", "屋顶、夹层、死角够不着，现场取证成本太高。", COLORS.rose, COLORS.redSoft);
  addCard(slide, 5.2, 1.7, 2.02, 1.88, "派单慢", "线索到了，但坐标、责任、时效要求不够清晰。", COLORS.sand, COLORS.gold);
  addCard(slide, 7.44, 1.7, 2.02, 1.88, "复核压力大", "疑似很多，真正要落案的少，人工筛选太耗精力。", COLORS.card, COLORS.green);
  addCard(slide, 1.24, 4.02, 7.56, 0.82, "引导方式", "先找最痛点，再选 AI 切口。否则很容易买了设备，却没解决最痛的业务问题。", COLORS.rose, COLORS.red);
}

function slide19() {
  const slide = pptx.addSlide();
  addHeader(slide, "07. 讨论入口", "讨论题 2：如果只能先做一小步，先做控违还是先做查违", 19);
  addCard(slide, 0.72, 1.26, 4.08, 3.48, "先做控违", "更适合在这些情况下切入：\n\n1. 新增违建压力更大\n2. 高发区域相对集中\n3. 希望先把发现成本打下来\n4. 更看重“早发现、早介入”\n\n更容易快速出效果。", COLORS.card, COLORS.red);
  addCard(slide, 5.2, 1.26, 4.08, 3.48, "先做查违", "更适合在这些情况下切入：\n\n1. 存量案件多、核查压力大\n2. 取证死角明显\n3. 更想先优化工单与监督\n4. 有较强的法治风控意识\n\n更像“辅助执法能力建设”。", COLORS.rose, COLORS.redSoft);
  slide.addShape(S.ellipse, {
    x: 4.38,
    y: 2.48,
    w: 1.22,
    h: 0.72,
    fill: { color: COLORS.gold },
    line: { color: COLORS.gold }
  });
  slide.addText("先选\n最容易跑通的一步", {
    x: 4.38,
    y: 2.7,
    w: 1.22,
    h: 0.2,
    fontFace: FONT,
    fontSize: 10,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
}

function slide20() {
  const slide = pptx.addSlide();
  addHeader(slide, "07. 讨论入口", "讨论题 3：如果真要上，最大的顾虑是什么", 20);
  slide.addText("把担心讲出来，讨论才会从“想象 AI”进入“治理约束”。", {
    x: 0.62,
    y: 0.92,
    w: 6.8,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13.2,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  addCard(slide, 0.72, 1.48, 1.68, 1.3, "设备投入", "机场、终端、运维预算怎么配。", COLORS.card, COLORS.red);
  addCard(slide, 2.62, 1.48, 1.68, 1.3, "飞行审批", "航线、空域、频次如何常态化。", COLORS.rose, COLORS.redSoft);
  addCard(slide, 4.52, 1.48, 1.68, 1.3, "数据接入", "底图、历史影像、审批信息是否联通。", COLORS.sand, COLORS.gold);
  addCard(slide, 6.42, 1.48, 1.68, 1.3, "算法准确率", "误报、漏报由谁复核、谁担责。", COLORS.card, COLORS.green);
  addCard(slide, 8.32, 1.48, 1.0, 1.3, "证据合法性", "能不能采信。", COLORS.rose, COLORS.red);
  addCard(slide, 1.42, 3.38, 7.16, 1.18, "建议的讨论姿态", "不要把问题问成“AI 好不好”。\n更有价值的问法是：哪一个顾虑最可能卡住本地第一步，我们准备怎么提前设计兜底机制？", COLORS.card, COLORS.red);
}

function slide21() {
  const slide = pptx.addSlide();
  slide.background = { color: COLORS.red };
  slide.addText("最后带走 3 句话", {
    x: 0.78,
    y: 0.72,
    w: 3.0,
    h: 0.2,
    fontFace: FONT,
    fontSize: 12,
    bold: true,
    color: COLORS.rose2,
    margin: 0
  });
  slide.addText("AI 在城管里最有价值的，不是替代执法，而是让问题发现更早、证据固定更稳、处置闭环更快。", {
    x: 0.78,
    y: 1.14,
    w: 8.3,
    h: 0.72,
    fontFace: FONT,
    fontSize: 22,
    bold: true,
    color: COLORS.white,
    margin: 0
  });
  addCard(slide, 0.82, 2.32, 2.72, 1.54, "金句一", "控违更像异常检测，所以 AI 成熟得更快。", COLORS.card, COLORS.red);
  addCard(slide, 3.64, 2.32, 2.72, 1.54, "金句二", "查违更像法律认定，所以 AI 只能强辅助，不能包办。", COLORS.rose, COLORS.redSoft);
  addCard(slide, 6.46, 2.32, 2.72, 1.54, "金句三", "真正先进的城管，不一定是人巡得更多，而是系统先看见、人员再核实、流程能闭环。", COLORS.sand, COLORS.gold);
  slide.addShape(S.line, {
    x: 0.82,
    y: 4.36,
    w: 8.36,
    h: 0,
    line: { color: COLORS.rose2, width: 1 }
  });
  slide.addText("更合适的表达姿态：不是来“教大家 AI”，而是来一起讨论哪些已经到了能用的时候，哪些还必须谨慎。", {
    x: 0.82,
    y: 4.56,
    w: 8.36,
    h: 0.28,
    fontFace: FONT,
    fontSize: 11.5,
    color: COLORS.white,
    margin: 0
  });
  slide.addShape(S.ellipse, {
    x: 9.08,
    y: 0.42,
    w: 0.44,
    h: 0.44,
    fill: { color: COLORS.white, transparency: 15 },
    line: { color: COLORS.white, transparency: 15 }
  });
  slide.addText("21", {
    x: 9.08,
    y: 0.54,
    w: 0.44,
    h: 0.1,
    fontFace: FONT,
    fontSize: 8,
    bold: true,
    color: COLORS.white,
    align: "center",
    margin: 0
  });
}

function slide22() {
  const slide = pptx.addSlide();
  addHeader(slide, "08. 附录", "参考来源汇总", 22);
  slide.addText("正文案例均来自 2023 年后的公开材料，便于后续继续核验。", {
    x: 0.62,
    y: 0.88,
    w: 6.8,
    h: 0.18,
    fontFace: FONT,
    fontSize: 13,
    bold: true,
    color: COLORS.ink,
    margin: 0
  });
  for (let i = 0; i < 4; i += 1) {
    addSourceEntry(slide, 0.62, 1.28 + i * 0.92, 4.15, 0.82, fullSources[i], COLORS.card, COLORS.red);
    addSourceEntry(slide, 5.08, 1.28 + i * 0.92, 4.15, 0.82, fullSources[i + 4], COLORS.rose, COLORS.redSoft);
  }
  slide.addText("补充说明：概念归纳与讨论引导语来自 chenggaun.md，对照案例事实来自 chengguan_case.md。", {
    x: 0.62,
    y: 5.02,
    w: 8.6,
    h: 0.16,
    fontFace: FONT,
    fontSize: 8.5,
    color: COLORS.muted,
    margin: 0
  });
}

async function build() {
  pptx.layout = "LAYOUT_16x9";
  pptx.author = "OpenAI Codex";
  pptx.company = "Wuhan AI Course";
  pptx.subject = "城管 AI 控违查违交流会";
  pptx.title = "AI 在控违查违中的应用：案例、边界与本地切入点";
  pptx.lang = "zh-CN";
  pptx.theme = {
    headFontFace: FONT,
    bodyFontFace: FONT,
    lang: "zh-CN"
  };

  slideCover();
  slide02();
  slide03();
  slide04();
  slide05();
  slide06();
  slide07();
  slide08();
  slide09();
  slide10();
  slide11();
  slide12();
  slide13();
  slide14();
  slide15();
  slide16();
  slide17();
  slide18();
  slide19();
  slide20();
  slide21();
  slide22();

  fs.mkdirSync(path.dirname(OUT_PATH), { recursive: true });
  await pptx.writeFile({ fileName: OUT_PATH });
  console.log(`Wrote PPTX: ${OUT_PATH}`);
}

build().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
