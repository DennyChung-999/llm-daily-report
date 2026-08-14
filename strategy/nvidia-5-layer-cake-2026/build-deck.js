const pptxgen = require("pptxgenjs");

const C = {
  ink: "12181C",
  dark: "0E1418",
  dark2: "1A2227",
  white: "FFFFFF",
  surf: "F1F3F4",
  surf2: "E4E8EA",
  muted: "5D686F",
  mutedD: "97A2A9",
  copper: "AE5F30",
  copperL: "D08A5C",
  copperW: "F4E7DD",
  verd: "2E7A6C",
  verdW: "E0EDEA",
  oxide: "8F3527",
  rule: "CCD3D7",
  ruleD: "2C363C",
};
const F = { cjk: "Microsoft JhengHei", num: "Cambria" };
const W = 13.33, H = 7.5, M = 0.62;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.author = "Strategy Research";
pres.title = "AI 五層蛋糕投資地圖";

let page = 0;

/* ---------- helpers ---------- */

function newSlide(dark) {
  const s = pres.addSlide();
  s.background = { color: dark ? C.dark : C.white };
  return s;
}

// five-layer indicator: L5 top -> L1 bottom, active band in copper
function stack(s, active, dark) {
  const x = 11.95, top = 0.42, bw = 0.72, bh = 0.135, gap = 0.055;
  const names = [5, 4, 3, 2, 1];
  names.forEach((n, i) => {
    const on = n === active;
    s.addShape(pres.ShapeType.rect, {
      x, y: top + i * (bh + gap), w: bw, h: bh,
      fill: { color: on ? C.copper : dark ? C.ruleD : C.surf2 },
      line: { color: on ? C.copper : dark ? C.ruleD : C.surf2, width: 0.5 },
    });
  });
  if (active) {
    s.addText("L" + active, {
      x: 11.05, y: top + (5 - active) * (bh + gap) - 0.06, w: 0.82, h: 0.26,
      align: "right", margin: 0,
      fontSize: 13, bold: true, color: C.copper, fontFace: F.num,
    });
  }
}

function header(s, o) {
  const dark = !!o.dark;
  s.addText(o.eyebrow, {
    x: M, y: 0.36, w: 9.5, h: 0.26, margin: 0,
    fontSize: 10.5, bold: true, charSpacing: 2.4,
    color: C.copper, fontFace: F.num,
  });
  s.addText(o.title, {
    x: M, y: 0.66, w: o.titleW || 11.0, h: o.titleH || 0.78, margin: 0,
    fontSize: o.titleSize || 30, bold: true,
    color: dark ? C.white : C.ink, fontFace: F.cjk,
  });
  if (o.lede) {
    s.addText(o.lede, {
      x: M, y: (o.ledeY || 1.42), w: o.ledeW || 11.6, h: 0.5, margin: 0,
      fontSize: 13.5, color: dark ? C.mutedD : C.muted, fontFace: F.cjk,
      lineSpacingMultiple: 1.25,
    });
  }
  if (o.layer) stack(s, o.layer, dark);
}

function footer(s, dark) {
  page += 1;
  s.addText("AI 五層蛋糕投資地圖 · 2026 年 8 月 · 僅供投資決策參考，不構成投資建議", {
    x: M, y: 7.0, w: 9.0, h: 0.26, margin: 0,
    fontSize: 8.5, color: dark ? "6B767D" : "97A2A9", fontFace: F.cjk,
  });
  s.addText(String(page), {
    x: 12.0, y: 7.0, w: 0.71, h: 0.26, margin: 0, align: "right",
    fontSize: 9, color: dark ? "6B767D" : "97A2A9", fontFace: F.num,
  });
}

function card(s, o) {
  s.addShape(pres.ShapeType.rect, {
    x: o.x, y: o.y, w: o.w, h: o.h,
    fill: { color: o.fill || C.surf },
    line: { color: o.line || o.fill || C.surf, width: 1 },
  });
}

function statTile(s, o) {
  card(s, { x: o.x, y: o.y, w: o.w, h: o.h, fill: o.fill || C.surf, line: o.line });
  s.addText(o.value, {
    x: o.x + 0.22, y: o.y + 0.16, w: o.w - 0.44, h: 0.62, margin: 0,
    fontSize: o.vSize || 30, bold: true, color: o.vColor || C.copper, fontFace: F.num,
  });
  s.addText(o.label, {
    x: o.x + 0.22, y: o.y + 0.82, w: o.w - 0.44, h: o.labelH || 0.62, margin: 0,
    fontSize: 11.5, color: o.tColor || C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.15,
  });
  if (o.src) {
    s.addText(o.src, {
      x: o.x + 0.22, y: o.y + o.h - 0.36, w: o.w - 0.44, h: 0.26, margin: 0,
      fontSize: 9, color: o.sColor || C.muted, fontFace: F.cjk,
    });
  }
}

function bullets(s, items, o) {
  s.addText(
    items.map((t, i) => ({
      text: t,
      options: { bullet: true, breakLine: i !== items.length - 1 },
    })),
    {
      x: o.x, y: o.y, w: o.w, h: o.h, margin: 0, valign: "top",
      fontSize: o.size || 13, color: o.color || C.ink, fontFace: F.cjk,
      paraSpaceAfter: o.gap === undefined ? 7 : o.gap, lineSpacingMultiple: 1.2,
    }
  );
}

function tbl(s, rows, o) {
  s.addTable(rows, {
    x: o.x, y: o.y, w: o.w,
    colW: o.colW,
    rowH: o.rowH,
    fontSize: o.size || 11,
    fontFace: F.cjk,
    color: C.ink,
    border: { type: "solid", color: C.rule, pt: 0.5 },
    valign: "middle",
    autoPage: false,
  });
}

function head(cells, opts = {}) {
  return cells.map((t) => ({
    text: t,
    options: {
      bold: true, color: C.ink, fill: { color: C.surf2 },
      fontSize: opts.size || 10.5, valign: "middle",
    },
  }));
}

function callout(s, o) {
  card(s, { x: o.x, y: o.y, w: o.w, h: o.h, fill: o.pos ? C.verdW : C.copperW, line: o.pos ? C.verdW : C.copperW });
  s.addShape(pres.ShapeType.rect, {
    x: o.x, y: o.y, w: 0.045, h: o.h,
    fill: { color: o.pos ? C.verd : C.copper }, line: { color: o.pos ? C.verd : C.copper, width: 0 },
  });
  let ty = o.y + 0.16;
  if (o.label) {
    s.addText(o.label, {
      x: o.x + 0.28, y: ty, w: o.w - 0.56, h: 0.24, margin: 0,
      fontSize: 9.5, bold: true, charSpacing: 1.6,
      color: o.pos ? C.verd : C.copper, fontFace: F.num,
    });
    ty += 0.3;
  }
  s.addText(o.text, {
    x: o.x + 0.28, y: ty, w: o.w - 0.56, h: o.y + o.h - ty - 0.14, margin: 0,
    fontSize: o.size || 13, color: C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.25,
  });
}

const chartFrame = {
  showLegend: false,
  showValue: true,
  dataLabelPosition: "outEnd",
  dataLabelColor: C.ink,
  dataLabelFontSize: 11,
  dataLabelFontFace: F.num,
  dataLabelFontBold: true,
  catAxisLabelColor: C.muted,
  catAxisLabelFontSize: 11,
  catAxisLabelFontFace: F.cjk,
  valAxisLabelColor: C.muted,
  valAxisLabelFontSize: 10,
  valAxisLabelFontFace: F.num,
  catGridLine: { style: "none" },
  valGridLine: { color: C.rule, size: 0.5 },
  catAxisLineShow: false,
  valAxisLineShow: false,
  chartColors: [C.copper],
  barGapWidthPct: 55,
};

/* ============ S1 — Title ============ */
{
  const s = newSlide(true);
  s.addText("全球戰略投資報告  ·  PRIVATE EQUITY", {
    x: M, y: 1.15, w: 8.6, h: 0.3, margin: 0,
    fontSize: 11, bold: true, charSpacing: 3, color: C.copper, fontFace: F.num,
  });
  s.addText("AI 五層蛋糕", {
    x: M, y: 1.62, w: 8.4, h: 1.05, margin: 0,
    fontSize: 54, bold: true, color: C.white, fontFace: F.cjk,
  });
  s.addText("從電子到現金流的資本配置藍圖", {
    x: M, y: 2.7, w: 8.4, h: 0.6, margin: 0,
    fontSize: 26, color: C.copperL, fontFace: F.cjk,
  });
  s.addText(
    "以 NVIDIA 黃仁勳「能源—晶片—基礎設施—模型—應用」框架，拆解私募基金在本輪 AI 建設週期中該站的位置、該迴避的層級，以及該要求的合約結構。",
    { x: M, y: 3.5, w: 6.9, h: 1.0, margin: 0, fontSize: 13.5, color: C.mutedD, fontFace: F.cjk, lineSpacingMultiple: 1.35 }
  );

  const meta = [
    ["對象", "PE 投資委員會 / LP 配置委員會"],
    ["資料截止", "2026 年 8 月上旬"],
    ["核心結論", "做多瓶頸層，不做多敘事"],
  ];
  meta.forEach(([k, v], i) => {
    const y = 5.05 + i * 0.56;
    s.addText(k, { x: M, y, w: 1.35, h: 0.3, margin: 0, fontSize: 9.5, bold: true, charSpacing: 1.4, color: C.copper, fontFace: F.num });
    s.addText(v, { x: M + 1.5, y: y - 0.03, w: 5.3, h: 0.34, margin: 0, fontSize: 13, bold: true, color: C.white, fontFace: F.cjk });
  });

  // hero: the five-layer stack
  const layers = [
    ["L5", "應用", "經濟價值產生之處", 2],
    ["L4", "模型", "基礎模型與推論", 2],
    ["L3", "基礎設施", "資料中心・機電・散熱", 4],
    ["L2", "晶片", "GPU・HBM・先進封裝", 4],
    ["L1", "能源", "併網電力・輸配電設備", 5],
  ];
  const bx = 7.95, bw = 4.76, bh = 0.72, bg = 0.14, by0 = 1.55;
  layers.forEach((L, i) => {
    const y = by0 + i * (bh + bg);
    const hot = L[3] === 5;
    s.addShape(pres.ShapeType.rect, {
      x: bx, y, w: bw, h: bh,
      fill: { color: hot ? "3A2318" : C.dark2 },
      line: { color: hot ? C.copper : C.ruleD, width: hot ? 1.5 : 1 },
    });
    s.addText(L[0], { x: bx + 0.22, y: y + 0.05, w: 0.5, h: 0.3, margin: 0, fontSize: 12, bold: true, color: C.copper, fontFace: F.num });
    s.addText(L[1], { x: bx + 0.78, y: y + 0.03, w: 1.5, h: 0.33, margin: 0, fontSize: 15, bold: true, color: C.white, fontFace: F.cjk });
    s.addText(L[2], { x: bx + 0.78, y: y + 0.37, w: 2.6, h: 0.3, margin: 0, fontSize: 10, color: C.mutedD, fontFace: F.cjk });
    for (let b = 0; b < 5; b++) {
      s.addShape(pres.ShapeType.rect, {
        x: bx + 3.52 + b * 0.22, y: y + 0.29, w: 0.15, h: 0.15,
        fill: { color: b < L[3] ? (hot ? C.copper : C.mutedD) : C.ruleD },
        line: { color: b < L[3] ? (hot ? C.copper : C.mutedD) : C.ruleD, width: 0.5 },
      });
    }
  });
  s.addText("瓶頸強度", { x: bx + 3.3, y: 1.22, w: 1.4, h: 0.24, margin: 0, fontSize: 9, color: C.mutedD, fontFace: F.cjk });
  s.addText("↑  2026 年當下的瓶頸層", {
    x: bx, y: 5.85, w: bw, h: 0.3, margin: 0, align: "right",
    fontSize: 11, bold: true, color: C.copper, fontFace: F.cjk,
  });
  s.addNotes("開場：這份報告不是「AI 很重要」的簡報，而是回答一個具體問題——私募基金的錢應該放在五層的哪一層，用什麼結構放。");
  footer(s, true);
}

/* ============ S2 — 核心命題 ============ */
{
  const s = newSlide(true);
  header(s, { dark: true, eyebrow: "00 — CORE THESIS", title: "核心命題" });
  s.addText(
    [
      { text: "五層蛋糕不是一條價值鏈，而是一組「約束層級」。\n", options: { bold: true, color: C.white } },
      { text: "超額報酬歸屬於當下的瓶頸層，而非最上層。", options: { bold: true, color: C.copperL } },
    ],
    { x: M, y: 1.6, w: 11.9, h: 1.0, margin: 0, fontSize: 26, fontFace: F.cjk, lineSpacingMultiple: 1.3 }
  );
  s.addText(
    "私募基金的正確策略，不是押注 AI 會贏，而是把資本部署在「無論 AI 應用層何時兌現、都必須先被建造出來的實體瓶頸」上，並用合約結構把上層的兌現風險隔離出去。",
    { x: M, y: 2.78, w: 11.9, h: 0.75, margin: 0, fontSize: 14, color: C.mutedD, fontFace: F.cjk, lineSpacingMultiple: 1.3 }
  );

  const stats = [
    ["≈$1兆", "2026 年全球資料中心資本支出", "Dell'Oro"],
    ["1.4%", "美國主要市場資料中心空置率", "JLL / CBRE"],
    ["160週", "大型變壓器交期上限", "pv magazine"],
    ["39%", "能歸因出 AI 帶來 EBIT 的企業", "企業調查"],
  ];
  stats.forEach(([v, l, src], i) => {
    const x = M + i * 3.05;
    statTile(s, {
      x, y: 3.85, w: 2.85, h: 1.95, value: v, label: l, src,
      fill: C.dark2, line: C.ruleD, vColor: C.copperL, tColor: C.white, sColor: "7D888F", vSize: 32,
    });
  });
  s.addNotes("這一頁是整份報告的壓縮。四個數字分別對應：需求規模、供給緊張、瓶頸所在、以及最終驗證指標。");
  footer(s, true);
}

/* ============ S3 — 框架再詮釋 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "01 — FRAMEWORK", layer: 0,
    title: "同一個框架，兩種讀法",
    lede: "多數解讀把五層當成價值鏈，隱含「每一層都依比例受惠」。這個假設在投資上是錯的。",
  });

  const boxes = [
    {
      x: M, mark: "✕", title: "讀成「價值鏈」", sub: "市場共識",
      fill: C.surf, tc: C.muted,
      items: [
        "上游 → 下游，五層依比例受惠",
        "結論：每層都買一點，跨層分散",
        "問題：分散的是產業，不是風險",
        "結果：在已完全定價的層級付溢價",
      ],
    },
    {
      x: 6.95, mark: "✓", title: "讀成「約束層級」", sub: "本報告立場",
      fill: C.copperW, tc: C.copper,
      items: [
        "系統產出受限於最緊的一層",
        "經濟租集中在瓶頸層，直到被資本解除",
        "每層的 capex 就是下一層的營收",
        "結論：部署在瓶頸遷移路徑的前一站",
      ],
    },
  ];
  boxes.forEach((b) => {
    card(s, { x: b.x, y: 2.15, w: 5.76, h: 2.62, fill: b.fill, line: b.fill });
    s.addText(b.sub, { x: b.x + 0.32, y: 2.34, w: 5.1, h: 0.26, margin: 0, fontSize: 9.5, bold: true, charSpacing: 1.6, color: b.tc, fontFace: F.num });
    s.addText([
      { text: b.mark + "   ", options: { color: b.tc } },
      { text: b.title, options: { color: C.ink } },
    ], { x: b.x + 0.32, y: 2.62, w: 5.1, h: 0.42, margin: 0, fontSize: 19, bold: true, fontFace: F.cjk });
    bullets(s, b.items, { x: b.x + 0.32, y: 3.2, w: 5.12, h: 1.95, size: 12.5, gap: 9 });
  });

  callout(s, {
    x: M, y: 5.14, w: 12.09, h: 1.5,
    label: "推論",
    text: "報酬不是平均分配的，是輪動的。2023–24 年瓶頸在 GPU 與 CoWoS，經濟租歸晶片商；2025–26 年下移到電力，過去被視為低成長的工業資產現在擁有訂價權。",
    size: 13,
  });
  s.addNotes("這一頁是全篇的分歧點。如果 IC 接受右邊的讀法，後面的配置建議就是自然推論。");
  footer(s);
}

/* ============ S4 — 瓶頸遷移 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "01.3 — BOTTLENECK MIGRATION",
    title: "瓶頸的遷移路徑：2023 → 2028",
    lede: "私募基金的部署節奏應領先瓶頸一站。現在買已完全定價的變壓器產能，報酬有限。",
  });

  const steps = [
    ["2023–24", "L2", "GPU · CoWoS", "先進封裝產能", "租金 → 晶片設計商\n與晶圓代工", false],
    ["2025–26", "L1", "併網電力", "變壓器 · 開關 · 輪機", "租金 → 電力設備商\n機電承包 · powered land", true],
    ["2026–27", "L2·L3", "HBM · 可交付產能", "記憶體與封裝", "租金 → 記憶體三強\n封測 · 資料中心平台", false],
    ["2027–28（預期）", "L5", "變現能力", "企業導入與 ROI 證明", "租金 → 能把 token\n轉成 EBIT 的應用商", false],
  ];
  const cw = 2.92, gapx = 0.14;
  steps.forEach((st, i) => {
    const x = M + i * (cw + gapx);
    const hot = st[5];
    card(s, { x, y: 2.2, w: cw, h: 1.85, fill: hot ? C.copperW : C.surf, line: hot ? C.copper : C.surf });
    s.addText(st[1], { x: x + 0.26, y: 2.36, w: 1.2, h: 0.26, margin: 0, fontSize: 10.5, bold: true, color: hot ? C.copper : C.muted, fontFace: F.num });
    s.addText(st[2], { x: x + 0.26, y: 2.66, w: cw - 0.5, h: 0.42, margin: 0, fontSize: 16, bold: true, color: C.ink, fontFace: F.cjk });
    s.addText(st[3], { x: x + 0.26, y: 3.12, w: cw - 0.5, h: 0.34, margin: 0, fontSize: 11.5, color: C.muted, fontFace: F.cjk });
    if (hot) {
      s.addText("現在", { x: x + cw - 1.0, y: 2.34, w: 0.75, h: 0.28, margin: 0, align: "right", fontSize: 11, bold: true, color: C.copper, fontFace: F.cjk });
    }
    // marker + period
    s.addShape(hot ? pres.ShapeType.ellipse : pres.ShapeType.ellipse, {
      x: x + cw / 2 - 0.09, y: 4.34, w: 0.18, h: 0.18,
      fill: { color: hot ? C.copper : C.white },
      line: { color: hot ? C.copper : C.muted, width: 1.5 },
    });
    s.addText(st[0], { x, y: 4.62, w: cw, h: 0.3, margin: 0, align: "center", fontSize: 13, bold: true, color: hot ? C.copper : C.ink, fontFace: F.num });
    s.addText(st[4], { x, y: 4.95, w: cw, h: 0.62, margin: 0, align: "center", fontSize: 10.5, color: C.muted, fontFace: F.cjk, lineSpacingMultiple: 1.2 });
  });
  // timeline rule
  s.addShape(pres.ShapeType.line, {
    x: M, y: 4.43, w: 12.09, h: 0,
    line: { color: C.rule, width: 1.25 },
  });

  callout(s, {
    x: M, y: 5.75, w: 12.09, h: 0.92,
    label: "配置意涵", pos: true,
    text: "現在應布局的是 2027–28 才會變成瓶頸的環節——資料中心運維人力、電力工程服務，以及應用層的變現載體。",
    size: 13,
  });
  footer(s);
}

/* ============ S5 — 記分卡 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "01.5 — SCORECARD",
    title: "五層記分卡",
    lede: "同時評估「機會有多大」與「私募基金進不進得去」——後者才是配置的真正約束。",
  });

  const rows = [
    head(["評估項目", "L1 能源", "L2 晶片", "L3 基礎設施", "L4 模型", "L5 應用"]),
    ["成長動能", "高且長（10年+）", "極高但週期性", "極高", "營收極高／獲利極差", "高，兌現不均"],
    ["瓶頸嚴重度", "5 / 5", "4 / 5", "4 / 5", "2 / 5", "2 / 5（需求端）"],
    ["PE 可及性", "高", "低", "高", "極低", "中高"],
    ["技術折舊風險", "低（20–30 年）", "極高（3–6 年）", "中", "極高", "中"],
    ["現金流可見度", "高（PPA、take-or-pay）", "中", "高（預租 96%）", "低", "中"],
    ["目標毛 IRR 門檻", "15–20%", "20–25%", "18–25%", "—", "25–35%"],
  ];
  const grade = ["綜合評等", "A", "B−", "A", "D", "A−"];
  const gradeColor = [C.ink, C.verd, C.muted, C.verd, C.oxide, C.verd];
  rows.push(
    grade.map((t, i) => ({
      text: t,
      options: { bold: true, fontSize: i === 0 ? 11 : 15, color: gradeColor[i], fill: { color: C.surf }, fontFace: i === 0 ? F.cjk : F.num, valign: "middle" },
    }))
  );

  tbl(s, rows, { x: M, y: 2.18, w: 12.09, colW: [2.05, 2.05, 1.95, 2.14, 2.0, 1.9], rowH: 0.45, size: 11 });

  callout(s, {
    x: M, y: 6.0, w: 12.09, h: 0.78,
    text: "L2 的機會最大、可及性最差；L4 兩者皆差。私募資本的實際戰場是 L1、L3、L5。",
    size: 13,
  });
  footer(s);
}

/* ============ S6 — 建議配置 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "08 — ALLOCATION",
    title: "建議配置",
    lede: "以 20–30 億美元多策略 AI 主題授權為例。L1＋L3 提供下檔保護，L5 提供 alpha，L4 原則迴避。",
  });

  const alloc = [
    ["L1", "能源與電力", "30–35%", "核心壓艙石", C.copper],
    ["L2", "晶片供應鏈", "5–10%", "機會型", C.copperL],
    ["L3", "基礎設施", "30–35%", "核心＋現金流", C.copper],
    ["L4", "模型", "0–5%", "原則迴避", C.oxide],
    ["L5", "應用", "15–20%", "超額報酬來源", C.verd],
    ["—", "現金／機會準備", "5–10%", "逆週期彈藥", C.muted],
  ];
  const tw = 1.93, tgap = 0.1;
  alloc.forEach((a, i) => {
    const x = M + i * (tw + tgap);
    card(s, { x, y: 2.2, w: tw, h: 2.3, fill: C.surf, line: C.surf });
    s.addText(a[0], { x: x + 0.18, y: 2.34, w: tw - 0.36, h: 0.28, margin: 0, fontSize: 11, bold: true, color: a[4], fontFace: F.num });
    s.addText(a[2], { x: x + 0.18, y: 2.64, w: tw - 0.36, h: 0.52, margin: 0, fontSize: 21, bold: true, color: a[4], fontFace: F.num });
    s.addText(a[1], { x: x + 0.18, y: 3.2, w: tw - 0.36, h: 0.62, margin: 0, fontSize: 12.5, bold: true, color: C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.1 });
    s.addText(a[3], { x: x + 0.18, y: 3.96, w: tw - 0.36, h: 0.4, margin: 0, fontSize: 10.5, color: C.muted, fontFace: F.cjk });
  });

  const rows = [
    head(["層級", "主要工具", "目標毛 IRR", "持有期"]),
    ["L1 能源與電力", "Infra equity、平台型 buy-and-build、專案股權", "15–20%", "5–10 年"],
    ["L2 晶片供應鏈", "分拆案、精密零組件、材料、封測服務", "20–25%", "4–6 年"],
    ["L3 基礎設施", "資料中心平台、機電／散熱／施工／運維併購", "18–25%", "4–7 年"],
    ["L4 模型", "次級市場折價、結構化優先股；不做直接控股", "—", "—"],
    ["L5 應用", "垂直 AI 併購、Services-as-Software", "25–35%", "4–6 年"],
  ];
  tbl(s, rows, { x: M, y: 4.72, w: 12.09, colW: [2.6, 5.79, 1.9, 1.8], rowH: 0.34, size: 11 });
  s.addNotes("重點不在權重本身，而在 L4 為何是 0–5%：它不具備 LBO 條件，也無法控股與退出。");
  footer(s);
}

/* ============ S7 — L1 瓶頸 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "02 — LAYER 1 · ENERGY", layer: 1,
    title: "第一層：瓶頸不在發電",
    lede: "市場把「能源層」等同於發電，因此把錢推向 IPP 與核能股。這是錯誤的瓶頸定位。",
  });

  s.addText("約束的真實順序", { x: M, y: 2.2, w: 5.4, h: 0.34, margin: 0, fontSize: 15, bold: true, color: C.ink, fontFace: F.cjk });
  const order = [
    ["1", "輸配電設備", "最硬的瓶頸，交期以年計", true],
    ["2", "併網許可與排隊順位", "資本無法加速的行政流程", false],
    ["3", "合格機電工程人力", "無法進口、無法自動化", false],
    ["4", "發電本身", "四者中最不緊：燃氣 12–18 個月可部署", false],
  ];
  order.forEach((o, i) => {
    const y = 2.66 + i * 0.78;
    s.addShape(pres.ShapeType.ellipse, {
      x: M, y, w: 0.42, h: 0.42,
      fill: { color: o[3] ? C.copper : C.surf2 },
      line: { color: o[3] ? C.copper : C.surf2, width: 1 },
    });
    s.addText(o[0], { x: M, y: y + 0.045, w: 0.42, h: 0.32, margin: 0, align: "center", fontSize: 13, bold: true, color: o[3] ? C.white : C.muted, fontFace: F.num });
    s.addText(o[1], { x: M + 0.6, y: y - 0.02, w: 4.6, h: 0.32, margin: 0, fontSize: 14.5, bold: true, color: C.ink, fontFace: F.cjk });
    s.addText(o[2], { x: M + 0.6, y: y + 0.3, w: 4.9, h: 0.3, margin: 0, fontSize: 11, color: C.muted, fontFace: F.cjk });
  });

  s.addChart(
    pres.ChartType.bar,
    [{ name: "交期（週）", labels: ["中壓開關設備", "變電站級變壓器", "大型 GSU 變壓器", "燃氣輪機"], values: [60, 110, 150, 182] }],
    Object.assign({}, chartFrame, {
      x: 6.5, y: 2.16, w: 6.2, h: 3.05,
      barDir: "bar",
      showTitle: true,
      title: "設備交期（週，2026）",
      titleColor: C.ink,
      titleFontSize: 13,
      titleFontFace: F.cjk,
      valAxisMaxVal: 200,
      dataLabelFormatCode: "0",
    })
  );

  callout(s, {
    x: M, y: 5.72, w: 12.09, h: 0.95,
    label: "配置結論",
    text: "不要買電子（發電），要買「把電子送到機櫃」的能力——設備、工程、併網權。需求端佐證：2019–2025 年 GSU 變壓器需求成長 274%，變電站變壓器成長 116%。",
    size: 12.5,
  });
  footer(s);
}

/* ============ S8 — L1 價值捕捉 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "02.3 — WHERE VALUE ACCRUES", layer: 1,
    title: "價值捕捉在哪裡",
    lede: "「現在擁有電力，比擁有土地更重要」——資本買不到併網排隊順位。",
  });

  const rows = [
    head(["子環節", "護城河", "PE 可及性", "說明"]),
    ["Powered land（已取得併網容量的土地）", "★★★★★", "高", "資本買不到排隊順位"],
    ["變壓器／開關設備製造與維修翻新", "★★★★★", "高", "高度分散、多為家族企業，教科書級 buy-and-build"],
    ["高／中壓電氣承包、變電站 EPC", "★★★★☆", "高", "人力密集、在地化、訂單能見度 3–5 年"],
    ["調試、測試、繼電保護服務", "★★★★☆", "高", "輕資產、高毛利、經常性"],
    ["表後（behind-the-meter）發電平台", "★★★★☆", "中高", "繞過併網排隊"],
    ["大型 IPP／公用事業", "★★☆☆☆", "低", "多為上市公司，估值已反映"],
    ["SMR／新核能", "★★★☆☆", "低", "期限錯配嚴重，屬創投而非 buyout"],
  ];
  tbl(s, rows, { x: M, y: 2.14, w: 12.09, colW: [4.35, 1.5, 1.44, 4.8], rowH: 0.42, size: 11 });

  const deals = [
    ["電力設備製造併購平台", "18–22% IRR · 2.2–2.8x", "EV 3–8 億美元起"],
    ["電氣工程服務整合", "20–25% IRR", "EV 1–5 億美元"],
    ["Powered land／開發平台", "20–30% IRR", "分階段，以併網許可為里程碑"],
    ["表後發電專案", "12–16%（合約化後）", "需 take-or-pay ＋母公司保證"],
  ];
  s.addText("交易類型與目標報酬", { x: M, y: 5.44, w: 6, h: 0.3, margin: 0, fontSize: 13, bold: true, color: C.ink, fontFace: F.cjk });
  deals.forEach((d, i) => {
    const x = M + i * 3.05;
    card(s, { x, y: 5.8, w: 2.85, h: 0.95, fill: C.surf, line: C.surf });
    s.addText(d[0], { x: x + 0.18, y: 5.9, w: 2.5, h: 0.3, margin: 0, fontSize: 11.5, bold: true, color: C.ink, fontFace: F.cjk });
    s.addText(d[1], { x: x + 0.18, y: 6.2, w: 2.5, h: 0.26, margin: 0, fontSize: 11.5, bold: true, color: C.copper, fontFace: F.num });
    s.addText(d[2], { x: x + 0.18, y: 6.44, w: 2.5, h: 0.26, margin: 0, fontSize: 9.5, color: C.muted, fontFace: F.cjk });
  });
  footer(s);
}

/* ============ S9 — L2 繞道 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "03 — LAYER 2 · CHIPS", layer: 2,
    title: "第二層：最高獲利，但 PE 幾乎進不去",
    lede: "本層的核心矛盾：獲利最豐厚，卻幾乎沒有可 LBO 的標的。正確做法是站在份額中立的供應鏈上。",
  });

  const facts = [
    ["9,750億", "2026 年全球半導體市場（+25% YoY）"],
    ["完全售罄", "TSMC CoWoS-S 與 -L；前三大客戶鎖定逾 85%"],
    ["80% → 75%", "NVIDIA AI 加速器市占，2026 年底預估"],
  ];
  facts.forEach((f, i) => {
    const x = M + i * 4.09;
    statTile(s, { x, y: 2.14, w: 3.89, h: 1.35, value: f[0], label: f[1], vSize: 24, labelH: 0.5 });
  });

  callout(s, {
    x: M, y: 3.68, w: 12.09, h: 0.86,
    text: "超大規模業者的自研 ASIC 持續蠶食份額。對 PE 的意涵不是「押誰贏」——無論誰贏，先進封裝、HBM、電源模組、散熱、測試、載板的需求都會增加。",
    size: 13,
  });

  s.addText("繞道路徑：份額中立的供應鏈", { x: M, y: 4.72, w: 6, h: 0.3, margin: 0, fontSize: 14, bold: true, color: C.ink, fontFace: F.cjk });
  const paths = [
    ["企業集團分拆", "非核心半導體零組件、材料事業", "EV 2–10 億"],
    ["設備次系統供應商", "真空、氣體輸送、射頻電源、溫控", "EV 1–5 億"],
    ["特殊材料與化學品", "光阻、CMP 研磨液、封裝基板", "EV 2–8 億"],
    ["測試封裝、二手設備翻新", "高毛利、經常性", "EV 1–3 億"],
    ["晶圓再生、耗材、零件清洗", "極度分散，適合 roll-up", "EV 0.5–2 億"],
  ];
  paths.forEach((p, i) => {
    const x = M + i * 2.44;
    card(s, { x, y: 5.1, w: 2.25, h: 1.5, fill: C.surf, line: C.surf });
    s.addText(p[0], { x: x + 0.16, y: 5.22, w: 1.95, h: 0.6, margin: 0, fontSize: 12, bold: true, color: C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.05 });
    s.addText(p[1], { x: x + 0.16, y: 5.82, w: 1.95, h: 0.55, margin: 0, fontSize: 9.5, color: C.muted, fontFace: F.cjk, lineSpacingMultiple: 1.1 });
    s.addText(p[2], { x: x + 0.16, y: 6.32, w: 1.95, h: 0.24, margin: 0, fontSize: 10, bold: true, color: C.copper, fontFace: F.num });
  });
  s.addNotes("週期警語：2026 年應假設進入的是週期高點，以谷底 EBITDA 設定槓桿，建議不超過 3.5x。");
  footer(s);
}

/* ============ S10 — GPU 殘值 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "03.4 — RESIDUAL VALUE", layer: 2,
    title: "GPU 殘值：整個資本結構的核心假設",
    lede: "這是本報告認為最被低估的系統性風險，且直接決定第三層資產的估值。",
  });

  const cols = [
    {
      x: M, title: "支持殘值堅挺", tc: C.verd, fill: C.verdW,
      items: [
        "H100 一年期租賃指數一年上漲約 36%（$1.95 → $2.65／hr）",
        "CoreWeave 簽出延伸至 2029 年的 A100 合約",
        "電力短缺使舊世代 GPU 因「已併網」而保有價值",
        "NVIDIA 動員逾 5,000 億美元第三方資本，提供最高約 25% 殘值支撐",
      ],
    },
    {
      x: 6.95, title: "支持殘值崩跌", tc: C.oxide, fill: C.copperW,
      items: [
        "H100 隨選價由 2024 年底約 $8/hr 跌至約 $2.53，現貨低至 $1.43",
        "二手 H100 由高峰 $25–30k 跌至 $15–20k",
        "Blackwell 不會享有 Hopper 目前因缺電而支撐的殘值",
        "市場指控超大規模業者延長折舊年限，低估折舊達 1,760 億美元",
      ],
    },
  ];
  cols.forEach((c) => {
    card(s, { x: c.x, y: 2.14, w: 5.76, h: 2.75, fill: c.fill, line: c.fill });
    s.addText(c.title, { x: c.x + 0.3, y: 2.3, w: 5.1, h: 0.36, margin: 0, fontSize: 16, bold: true, color: c.tc, fontFace: F.cjk });
    bullets(s, c.items, { x: c.x + 0.3, y: 2.76, w: 5.16, h: 2.0, size: 11.5, gap: 8 });
  });

  callout(s, {
    x: M, y: 5.14, w: 12.09, h: 1.55,
    label: "分析師判斷",
    text: "兩者可同時為真。目前的殘值堅挺主要來自電力短缺（L1 瓶頸），而非晶片本身的耐久性。一旦 L1 瓶頸鬆動（約 2027–28 年新增併網容量到位），舊世代 GPU 的殘值支撐將快速消失。\n行動指引：任何涉及 GPU 資產的投資，必須以「殘值歸零」情境測試，且不得將回收依賴於第 4 年之後的殘值。",
    size: 12.5,
  });
  footer(s);
}

/* ============ S11 — L3 供需 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "04 — LAYER 3 · INFRASTRUCTURE", layer: 3,
    title: "第三層：從需求驅動轉為供給受限",
    lede: "1.4% 空置率不是「租得掉」的問題，而是「沒有東西可租」。價值歸屬於能交付新產能的人。",
  });

  const stats = [
    ["1.4%", "主要市場空置率（北維 0.5%）", "JLL / CBRE"],
    ["96%", "2026 年交付產能已預租", "JLL"],
    ["$6,900億", "五大超大規模業者 2026 capex 共識", "賣方共識"],
    ["94%", "capex 占營運現金流（2023 年僅 40%）", "賣方分析"],
  ];
  stats.forEach((f, i) => {
    const x = M + i * 3.05;
    statTile(s, { x, y: 2.14, w: 2.85, h: 1.72, value: f[0], label: f[1], src: f[2], vSize: 28, labelH: 0.55 });
  });

  const rows = [
    head(["資產型態", "資本化率（JLL Q1 2026）", "建置成本", "風險特徵", "PE 適配度"]),
    ["Hyperscale 穩定期資產", "5.5–6.5%", "—", "類債券，交易對手集中", "Core infra／保險資金"],
    ["Colocation", "6.0–7.0%", "—", "客戶分散但 churn 較高", "Core-plus"],
    [
      { text: "Powered shell", options: { bold: true } },
      { text: "7.0–8.0%", options: { bold: true, color: C.verd } },
      "$11–14M／MW",
      "不承擔 IT 折舊風險",
      { text: "★ 最佳風險調整報酬", options: { bold: true, color: C.verd } },
    ],
    ["AI 最佳化（液冷、含 IT）", "—", "$15–20M／MW", "承擔 GPU 世代風險", "僅在合約完全覆蓋下可行"],
  ];
  tbl(s, rows, { x: M, y: 4.1, w: 12.09, colW: [2.9, 2.4, 1.95, 2.44, 2.4], rowH: 0.44, size: 11 });

  callout(s, {
    x: M, y: 6.06, w: 12.09, h: 0.7, pos: true,
    text: "Powered shell 捕捉了 L1 的稀缺性溢價，卻不承擔 L2 的技術折舊風險，而資本化率反而最高——這是市場定價的錯置。",
    size: 12.5,
  });
  footer(s);
}

/* ============ S12 — 1GW 單位經濟學 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "04.3 — UNIT ECONOMICS", layer: 3,
    title: "1 GW 全鏈模型：單價是唯一真正重要的變數",
    lede: "分析師自建模型。$37bn capex、500k GPU、85% 利用率、5 年壽命、殘值歸零、未槓桿。",
  });

  const rows = [
    head(["合約單價", "年營收", "年 EBITDA", "回收期", "未槓桿 IRR"]),
    ["$4.50", "$16.8bn", "$15.5bn", "2.4 年", { text: "約 31%", options: { bold: true } }],
    [
      { text: "$3.50（基準）", options: { bold: true } },
      { text: "$13.0bn", options: { bold: true } },
      { text: "$11.8bn", options: { bold: true } },
      { text: "3.1 年", options: { bold: true } },
      { text: "約 18%", options: { bold: true, color: C.verd } },
    ],
    ["$3.00", "$11.2bn", "$10.0bn", "3.7 年", "約 11%"],
    ["$2.50", "$9.3bn", "$8.1bn", "4.6 年", { text: "約 3%", options: { bold: true, color: C.oxide } }],
    [{ text: "$2.31（兩平）", options: { color: C.oxide } }, "$8.6bn", "$7.4bn", "5.0 年", { text: "0%", options: { bold: true, color: C.oxide } }],
  ];
  tbl(s, rows, { x: M, y: 2.2, w: 5.85, colW: [1.35, 1.1, 1.2, 1.0, 1.2], rowH: 0.45, size: 11 });

  s.addChart(
    pres.ChartType.bar,
    [{ name: "未槓桿 IRR", labels: ["$2.31", "$2.50", "$3.00", "$3.50", "$4.50"], values: [0, 3, 11, 18, 31] }],
    Object.assign({}, chartFrame, {
      x: 6.75, y: 2.12, w: 5.96, h: 3.15,
      barDir: "bar",
      showTitle: true,
      title: "未槓桿 IRR 對合約單價的敏感度（%）",
      titleColor: C.ink,
      titleFontSize: 13,
      titleFontFace: F.cjk,
      valAxisMaxVal: 35,
      dataLabelFormatCode: '0"%"',
      chartColors: [C.copper],
    })
  );

  callout(s, {
    x: M, y: 5.44, w: 12.09, h: 1.28,
    label: "三個必須被記住的結論",
    text: "一、單價下跌 29%（$3.50 → $2.50），IRR 從 18% 崩至 3%——這不是一個有安全邊際的資產類別。\n二、損益兩平約在 $2.31／GPU-hr；對照現況，合約價約 $2.65、隨選價約 $2.53、現貨低至 $1.43。\n三、因此 PE 唯一可承作的形式是合約完全覆蓋；未簽約的投機性產能不具風險調整合理性。",
    size: 12,
  });
  s.addNotes("首要監控指標：GPU 一年期合約價與隨選價的價差。價差收斂＝供給趕上需求＝這個模型全面失效。");
  footer(s);
}

/* ============ S13 — 無聊的高報酬區 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "04.5 — THE SWEET SPOT", layer: 3,
    title: "「無聊的」高報酬區：PE 真正的甜蜜點",
    lede: "分散、家族經營、真實 EBITDA、5–10 年需求能見度、可承載債務、不受 GPU 世代更替影響。",
  });

  const segs = [
    ["液冷元件", "CDU、分歧管、快接頭、冷板", "8–12x"],
    ["資料中心機電施工", "人力瓶頸、在地化、訂單能見度長", "6–9x"],
    ["模組化預製機電機組", "縮短工期是客戶最大痛點", "9–13x"],
    ["資料中心運維與駐廠", "輕資產、經常性、隨裝置容量成長", "8–11x"],
    ["配電內部設備", "busway、PDU、UPS、BBU", "9–12x"],
    ["結構化布線與光纖施工", "高度分散，roll-up 首選", "6–9x"],
    ["園區間／都會光纖", "AI 訓練叢集跨園區化", "12–16x"],
    ["調試、測試與認證", "法規與保險要求上升", "9–12x"],
  ];
  segs.forEach((g, i) => {
    const col = i % 4, row = Math.floor(i / 4);
    const x = M + col * 3.05, y = 2.2 + row * 1.42;
    card(s, { x, y, w: 2.85, h: 1.22, fill: C.surf, line: C.surf });
    s.addText(g[0], { x: x + 0.2, y: y + 0.14, w: 2.45, h: 0.32, margin: 0, fontSize: 13, bold: true, color: C.ink, fontFace: F.cjk });
    s.addText(g[1], { x: x + 0.2, y: y + 0.48, w: 2.45, h: 0.44, margin: 0, fontSize: 10, color: C.muted, fontFace: F.cjk, lineSpacingMultiple: 1.1 });
    s.addText(g[2] + "  EBITDA", { x: x + 0.2, y: y + 0.92, w: 2.45, h: 0.24, margin: 0, fontSize: 10.5, bold: true, color: C.copper, fontFace: F.num });
  });

  callout(s, {
    x: M, y: 5.2, w: 12.09, h: 1.5, pos: true,
    label: "本報告最務實的一項建議",
    text: "與其在擁擠的資料中心平台競標中付出 5.5% 資本化率，不如在上述 6–12x EBITDA 的工業服務資產上，用同一個 AI 需求主題賺取兩倍以上的風險調整報酬。\n\n風險：這些子產業對同一個變數（超大規模 capex）敏感，組合內看似分散、實則同一因子。",
    size: 12.5,
  });
  footer(s);
}

/* ============ S14 — Neocloud 抵押品 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "04.4 — NEOCLOUD", layer: 3,
    title: "Neocloud：抵押品設計的基本錯誤",
    lede: "Backlog 是訂單，不是營收，更不是現金流。",
  });

  const obs = [
    ["$1,290億", "CoreWeave 2026 Q2 合約積壓，六週內增加 $296 億"],
    ["$590億", "同期市值——市場爭議在於營收爬坡能否追上"],
    ["$26億", "已完成的 GPU 抵押貸款"],
  ];
  obs.forEach((o, i) => {
    const x = M + i * 4.09;
    statTile(s, { x, y: 2.14, w: 3.89, h: 1.4, value: o[0], label: o[1], vSize: 25, labelH: 0.55 });
  });

  s.addText("Backlog 品質必須驗證的三件事", { x: M, y: 3.78, w: 6, h: 0.3, margin: 0, fontSize: 14, bold: true, color: C.ink, fontFace: F.cjk });
  const checks = [
    ["交付能力", "能否取得電力與機櫃如期上線？（回到 L1 瓶頸）"],
    ["交易對手信用", "客戶是投資等級的超大規模業者，還是尚未獲利的 AI 實驗室？"],
    ["合約條款", "是否為 take-or-pay？有無母公司保證？終止條款如何？"],
  ];
  checks.forEach((c, i) => {
    const y = 4.16 + i * 0.62;
    s.addShape(pres.ShapeType.ellipse, { x: M, y: y + 0.04, w: 0.34, h: 0.34, fill: { color: C.copper }, line: { color: C.copper, width: 0 } });
    s.addText(String(i + 1), { x: M, y: y + 0.07, w: 0.34, h: 0.28, margin: 0, align: "center", fontSize: 11, bold: true, color: C.white, fontFace: F.num });
    s.addText(c[0], { x: M + 0.52, y, w: 2.2, h: 0.4, margin: 0, fontSize: 13, bold: true, color: C.ink, fontFace: F.cjk });
    s.addText(c[1], { x: M + 2.8, y: y + 0.02, w: 9.2, h: 0.4, margin: 0, fontSize: 12, color: C.muted, fontFace: F.cjk });
  });

  callout(s, {
    x: M, y: 6.06, w: 12.09, h: 0.72,
    label: "結構性缺陷",
    text: "GPU 抵押品的價值與借款人的違約情境高度正相關：產業下行時，GPU 殘值與 neocloud 償債能力同時惡化。若要參與，債權是唯一合理的位置，且必須要求 GPU 以外的抵押。",
    size: 12,
  });
  footer(s);
}

/* ============ S15 — L4 迴避 ============ */
{
  const s = newSlide(true);
  header(s, {
    dark: true, eyebrow: "05 — LAYER 4 · MODELS", layer: 4,
    title: "第四層：對私募基金而言，這是應該迴避的一層",
    lede: "營收高速成長、估值高速膨脹、單位價格高速下跌、資本消耗高速擴大——對創投是機會，對收購型基金是結構性不適配。",
  });

  const why = [
    ["無法承載債務", "現金流為負、資產無殘值、營收合約性低 → 無 LBO 可能"],
    ["無法控股", "標的具戰略性，創辦人與雲端業者掌握控制權"],
    ["無法退出", "依賴 IPO 窗口或更大一輪私募；基金期限與之錯配"],
  ];
  why.forEach((w, i) => {
    const x = M + i * 4.09;
    card(s, { x, y: 2.42, w: 3.89, h: 1.5, fill: C.dark2, line: C.ruleD });
    s.addText(w[0], { x: x + 0.26, y: 2.62, w: 3.4, h: 0.38, margin: 0, fontSize: 17, bold: true, color: C.oxide === "8F3527" ? "E08A7C" : C.oxide, fontFace: F.cjk });
    s.addText(w[1], { x: x + 0.26, y: 3.06, w: 3.4, h: 0.72, margin: 0, fontSize: 11.5, color: C.mutedD, fontFace: F.cjk, lineSpacingMultiple: 1.2 });
  });

  s.addText("若 LP 要求前沿曝險：四條可接受路徑（合計上限 5%）", {
    x: M, y: 4.18, w: 8, h: 0.32, margin: 0, fontSize: 14, bold: true, color: C.white, fontFace: F.cjk,
  });
  const paths = [
    ["次級市場折價承接", "向早期員工／基金以 20–40% 折價買入"],
    ["結構化優先股", "清算優先權、棘輪、下檔保護"],
    ["GP stake", "投資專注 AI 的頂級創投 GP，取得資訊流"],
    ["模型層的鎬與鏟", "資料標註、評測、推論最佳化、模型路由"],
  ];
  paths.forEach((p, i) => {
    const x = M + i * 3.05;
    card(s, { x, y: 4.58, w: 2.85, h: 1.15, fill: C.dark2, line: C.ruleD });
    s.addText(p[0], { x: x + 0.2, y: 4.72, w: 2.45, h: 0.32, margin: 0, fontSize: 12.5, bold: true, color: C.copperL, fontFace: F.cjk });
    s.addText(p[1], { x: x + 0.2, y: 5.06, w: 2.45, h: 0.56, margin: 0, fontSize: 10, color: C.mutedD, fontFace: F.cjk, lineSpacingMultiple: 1.15 });
  });

  s.addText(
    "核心建議：不要投資模型，投資服務模型公司的基礎設施軟體與服務——它們享有 L4 的成長率，卻具備 PE 需要的財務特徵。",
    { x: M, y: 6.02, w: 12.09, h: 0.62, margin: 0, fontSize: 14, bold: true, color: C.copperL, fontFace: F.cjk, lineSpacingMultiple: 1.2 }
  );
  footer(s, true);
}

/* ============ S16 — L5 兌現落差 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "06 — LAYER 5 · APPLICATIONS", layer: 5,
    title: "第五層：兌現落差就是機會",
    lede: "企業預期 agentic AI 帶來 171% 報酬，但只有 39% 能在損益表上證明它。",
  });

  card(s, { x: M, y: 2.2, w: 5.76, h: 2.05, fill: C.surf, line: C.surf });
  s.addText("171%", { x: M + 0.34, y: 2.42, w: 5.0, h: 0.85, margin: 0, fontSize: 54, bold: true, color: C.muted, fontFace: F.num });
  s.addText("企業預期的 agentic AI 平均報酬率（美國 192%）", { x: M + 0.34, y: 3.3, w: 5.0, h: 0.55, margin: 0, fontSize: 12.5, color: C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.15 });

  card(s, { x: 6.95, y: 2.2, w: 5.76, h: 2.05, fill: C.copperW, line: C.copper });
  s.addText("39%", { x: 7.29, y: 2.42, w: 5.0, h: 0.85, margin: 0, fontSize: 54, bold: true, color: C.copper, fontFace: F.num });
  s.addText("實際能歸因出 EBIT 影響的企業比例", { x: 7.29, y: 3.3, w: 5.0, h: 0.55, margin: 0, fontSize: 12.5, bold: true, color: C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.15 });

  callout(s, {
    x: M, y: 4.44, w: 12.09, h: 1.02, pos: true,
    label: "為何這是 PE 的機會",
    text: "落差不代表 AI 無效，而代表多數企業缺乏把技術轉換成組織與流程變革的執行能力。控股、換管理層、重組流程、以現金流為導向強制執行——這正是私募基金的核心能力，也是五層中唯一擁有真正 alpha 的位置。",
    size: 12.5,
  });

  const mkt = [
    ["$2,065億", "2026 年 AI agent 軟體支出（Gartner）"],
    ["+82%", "2027 年成長至 $3,763 億"],
    ["62.7%", "垂直 AI agent 至 2030 年 CAGR"],
    ["65%", "LLM 原生垂直 AI 公司毛利率（Bessemer）"],
  ];
  mkt.forEach((m, i) => {
    const x = M + i * 3.05;
    card(s, { x, y: 5.62, w: 2.85, h: 1.08, fill: C.surf, line: C.surf });
    s.addText(m[0], { x: x + 0.2, y: 5.74, w: 2.45, h: 0.42, margin: 0, fontSize: 20, bold: true, color: C.copper, fontFace: F.num });
    s.addText(m[1], { x: x + 0.2, y: 6.18, w: 2.45, h: 0.44, margin: 0, fontSize: 10, color: C.muted, fontFace: F.cjk, lineSpacingMultiple: 1.1 });
  });
  footer(s);
}

/* ============ S17 — Services-as-Software ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "06.3 — SERVICES-AS-SOFTWARE", layer: 5,
    title: "首選策略：Services-as-Software",
    lede: "以 6–10x EBITDA 收購勞力密集的專業服務業，用 AI 重寫成本結構。",
  });

  callout(s, {
    x: M, y: 2.14, w: 12.09, h: 0.92,
    label: "策略定義",
    text: "收購 BPO、後台處理、會計事務所、理賠公司、MSP、醫療帳務、翻譯與本地化、法遵作業等標的，以 AI 將人力成本降低 20–40%，使 EBITDA 利潤率由 12–18% 提升至 25–35%。",
    size: 12.5,
  });

  const rows = [
    head(["維度", "Services-as-Software", "直接投資 AI 軟體"]),
    ["進場倍數", { text: "6–10x EBITDA", options: { bold: true, color: C.verd } }, "15–30x ARR"],
    ["現金流", "第一天即為正", "多為負"],
    ["債務承載", "可（3.5–4.5x）", "幾乎不可"],
    ["價值創造來源", { text: "營運改善（可控）", options: { bold: true } }, "營收成長（不可控）"],
    ["AI 失敗時的下檔", "仍是一家正常的服務公司", { text: "歸零風險", options: { color: C.oxide } }],
    ["倍數擴張潛力", "有（利潤率結構性提升）", "已在進場價反映"],
  ];
  tbl(s, rows, { x: M, y: 3.28, w: 7.5, colW: [2.1, 2.9, 2.5], rowH: 0.43, size: 11.5 });

  card(s, { x: 8.42, y: 3.28, w: 4.29, h: 3.0, fill: C.verdW, line: C.verdW });
  s.addText("為何優越", { x: 8.72, y: 3.44, w: 3.7, h: 0.34, margin: 0, fontSize: 15, bold: true, color: C.verd, fontFace: F.cjk });
  s.addText(
    "這是一個「AI 賦能」而非「AI 押注」的策略——下檔由既有現金流保護，上檔由 AI 帶來的利潤率結構性提升驅動。",
    { x: 8.72, y: 3.86, w: 3.7, h: 0.9, margin: 0, fontSize: 12, color: C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.25 }
  );
  s.addText("關鍵風險", { x: 8.72, y: 4.86, w: 3.7, h: 0.3, margin: 0, fontSize: 12, bold: true, color: C.ink, fontFace: F.cjk });
  bullets(s, [
    "組織變革速度：利潤率提升可能延後 12–24 個月",
    "人力削減的法規與工會限制",
    "客戶要求分享節省（假設回饋 30–40%）",
  ], { x: 8.72, y: 5.2, w: 3.72, h: 1.0, size: 10.5, gap: 6, color: C.muted });

  s.addText(
    "另兩種模式：垂直 AI 併購平台（買資料與通路，不買模型）；實體 AI 選擇權配置（投機器人供應鏈中已有真實營收的零組件與整合服務，不投本體）。",
    { x: M, y: 6.42, w: 12.09, h: 0.42, margin: 0, fontSize: 11.5, color: C.muted, fontFace: F.cjk }
  );
  footer(s);
}

/* ============ S18 — 防守面 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "06.5 — DEFENSE",
    title: "你最大的 AI 曝險，是已經持有的東西",
    lede: "軟體收購中位數倍數已從 2021 年的 6.4x 跌至 2026 年的 3.2x。買方已把「AI 風險」列為獨立盡調工作流。",
  });

  s.addChart(
    pres.ChartType.bar,
    [{ name: "軟體收購中位數倍數", labels: ["2021", "2022", "2026 YTD"], values: [6.4, 5.8, 3.2] }],
    Object.assign({}, chartFrame, {
      x: M, y: 2.2, w: 5.5, h: 2.6,
      barDir: "col",
      showTitle: true,
      title: "軟體收購中位數倍數（x 營收）",
      titleColor: C.ink,
      titleFontSize: 13,
      titleFontFace: F.cjk,
      valAxisMaxVal: 8,
      dataLabelFormatCode: '0.0"x"',
      chartColors: [C.copper],
      barGapWidthPct: 90,
    })
  );

  card(s, { x: 6.5, y: 2.2, w: 6.21, h: 2.6, fill: C.surf, line: C.surf });
  s.addText("買方現在會問的一句話", { x: 6.8, y: 2.4, w: 5.6, h: 0.3, margin: 0, fontSize: 12, bold: true, color: C.muted, fontFace: F.cjk });
  s.addText("「一個 AI agent\n能否複製這個產品的核心功能？」", {
    x: 6.8, y: 2.76, w: 5.6, h: 1.0, margin: 0, fontSize: 20, bold: true, color: C.ink, fontFace: F.cjk, lineSpacingMultiple: 1.25,
  });
  s.addText("退出環境同步惡化：2026 年退出積壓創紀錄、IPO 窗口窄，GP 大量轉向接續基金與次級市場。", {
    x: 6.8, y: 3.9, w: 5.6, h: 0.7, margin: 0, fontSize: 11.5, color: C.muted, fontFace: F.cjk, lineSpacingMultiple: 1.2,
  });

  s.addText("未來 90 天行動", { x: M, y: 5.0, w: 6, h: 0.32, margin: 0, fontSize: 15, bold: true, color: C.ink, fontFace: F.cjk });
  const acts = [
    ["1", "全組合分級", "軟體與資訊服務公司分為：被 AI 增強／中性／被 AI 取代"],
    ["2", "被取代級：立即退出", "接受折價優於接受 2028 年的歸零"],
    ["3", "被增強級：加速導入", "退出時證明利潤率結構性提升——買方唯一願給溢價的敘事"],
    ["4", "重估 2019–21 年資產", "誠實承認估值缺口不會靠等待收斂"],
  ];
  acts.forEach((a, i) => {
    const x = M + i * 3.05;
    card(s, { x, y: 5.4, w: 2.85, h: 1.3, fill: C.copperW, line: C.copperW });
    s.addText(a[0], { x: x + 0.2, y: 5.5, w: 0.5, h: 0.3, margin: 0, fontSize: 13, bold: true, color: C.copper, fontFace: F.num });
    s.addText(a[1], { x: x + 0.2, y: 5.8, w: 2.45, h: 0.32, margin: 0, fontSize: 12.5, bold: true, color: C.ink, fontFace: F.cjk });
    s.addText(a[2], { x: x + 0.2, y: 6.12, w: 2.45, h: 0.52, margin: 0, fontSize: 9.5, color: C.muted, fontFace: F.cjk, lineSpacingMultiple: 1.1 });
  });
  footer(s);
}

/* ============ S19 — 換租測試 ============ */
{
  const s = newSlide(true);
  header(s, { dark: true, eyebrow: "07.1 — THE TEST", title: "換租測試" });
  s.addText(
    "融資結構出現循環性：晶片商投資／貸款給雲端業者與 AI 實驗室，後者以該資金購買晶片與租用產能，產生的「營收」再支撐前者的估值。難以分辨需求是真實的、還是自我強化的。",
    { x: M, y: 1.62, w: 12.09, h: 0.72, margin: 0, fontSize: 13.5, color: C.mutedD, fontFace: F.cjk, lineSpacingMultiple: 1.3 }
  );

  card(s, { x: M, y: 2.5, w: 12.09, h: 1.55, fill: "2A1A12", line: C.copper });
  s.addText("本報告不預測崩盤。但任何 AI 相關的私募投資，都必須通過：", {
    x: M + 0.4, y: 2.7, w: 11.3, h: 0.32, margin: 0, fontSize: 12.5, color: C.mutedD, fontFace: F.cjk,
  });
  s.addText("假設現有交易對手在第 3 年消失，這項資產在租金下降 40%、\n且需要 12 個月空租期的情況下，是否仍能償付債務？", {
    x: M + 0.4, y: 3.06, w: 11.3, h: 0.85, margin: 0, fontSize: 19, bold: true, color: C.white, fontFace: F.cjk, lineSpacingMultiple: 1.3,
  });

  const res = [
    ["通過", "這是基礎設施投資", C.verd, "5CB3A2"],
    ["未通過", "這是對超大規模業者 capex 的槓桿押注，應以創投而非 infra 的定價與規模承作", C.oxide, "E08A7C"],
  ];
  res.forEach((r, i) => {
    const x = M + i * 6.15;
    card(s, { x, y: 4.25, w: 5.94, h: 1.15, fill: C.dark2, line: C.ruleD });
    s.addText(r[0], { x: x + 0.28, y: 4.42, w: 5.3, h: 0.34, margin: 0, fontSize: 16, bold: true, color: r[3], fontFace: F.cjk });
    s.addText(r[1], { x: x + 0.28, y: 4.78, w: 5.3, h: 0.55, margin: 0, fontSize: 12, color: C.mutedD, fontFace: F.cjk, lineSpacingMultiple: 1.2 });
  });

  s.addText("三項配套紀律", { x: M, y: 5.52, w: 6, h: 0.3, margin: 0, fontSize: 13, bold: true, color: C.white, fontFace: F.cjk });
  const rules = [
    "追蹤「客戶的」折舊年限假設變動——延長＝獲利品質下降的早期訊號",
    "避免抵押品與違約情境正相關的結構（GPU 抵押貸款為典型反例）",
    "以終端客戶而非直接客戶計算穿透式集中度，單一交易對手上限 20%",
  ];
  bullets(s, rules, { x: M, y: 5.86, w: 12.09, h: 0.85, size: 12, gap: 4, color: C.mutedD });
  s.addNotes("這一頁是 IC 可以直接拿去用的決策規則。三項紀律的價值高於任何對 AI 前景的判斷。");
  footer(s, true);
}

/* ============ S20 — 三情境 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "09 — SCENARIOS",
    title: "三情境與關鍵不對稱",
    lede: "機率為分析師主觀判斷。重點不在哪個情境會發生，而在各配置在不同情境下的存活能力。",
  });

  const rows = [
    head(["", "基準情境　55%", "加速情境　20%", "消化情境　25%"]),
    ["描述", "capex 續增但 2027 年放緩；應用層逐步兌現", "應用層變現快於預期，capex 再加速", "2027–28 進入消化期，capex 持平至 −20~30%"],
    ["L1 能源", "強", "極強", "中性（訂單延後但不取消）"],
    ["L2 晶片", "強但週期性", "極強", { text: "弱（庫存修正劇烈）", options: { color: C.oxide } }],
    ["L3 合約化", "強", "極強", "中性（合約保護有效）"],
    ["L3 未合約化／neocloud", "中", "強", { text: "極弱（違約與資產重整）", options: { color: C.oxide, bold: true } }],
    ["L4 模型", "中（價格戰持續）", "強", { text: "極弱（融資窗口關閉）", options: { color: C.oxide, bold: true } }],
    ["L5 應用", "中（逐步兌現）", "極強", { text: "中至強（成本壓力加速導入）", options: { color: C.verd, bold: true } }],
  ];
  tbl(s, rows, { x: M, y: 2.14, w: 12.09, colW: [2.75, 3.1, 2.5, 3.74], rowH: 0.44, size: 11 });

  callout(s, {
    x: M, y: 5.72, w: 12.09, h: 1.0, pos: true,
    label: "關鍵不對稱",
    text: "消化情境對本報告建議的配置（L1 工業服務＋L3 合約化＋L5 Services-as-Software）傷害有限，卻對市場共識的配置（neocloud 股權、未合約化產能、L4 直接投資）造成毀滅性打擊。這個不對稱性就是本配置的核心價值。",
    size: 12.5,
  });
  footer(s);
}

/* ============ S21 — 監控儀表板 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "09.2 — MONITORING",
    title: "監控儀表板：領先指標與觸發閾值",
    lede: "指標 1、2、4、10 每月更新；其餘每季。指標 1 與 12 應直接進入投資委員會的固定議程。",
  });

  const rows = [
    head(["#", "指標", "目前狀態（2026/8）", "警戒閾值", "觸發後的行動"]),
    ["1", { text: "GPU 合約價 vs 隨選價價差", options: { bold: true } }, "$2.65 vs $2.53，現貨低至 $1.43", { text: "收斂至 0 或轉負", options: { bold: true, color: C.oxide } }, "立即停止所有未合約化產能投資"],
    ["2", "超大規模 capex 指引修正", "2026 $690bn／2027 $870bn，上調中", "連續兩季下調", "暫停 L2、L3 新增部位"],
    ["3", "capex／營運現金流", "約 94%", ">100% 且發債增加", "縮短債務期限、提高擔保要求"],
    ["4", "超大規模信用利差", "五家中四家落後大盤", "相對利差再擴 50 bps", "重估換租測試"],
    ["5", "主要市場空置率", "1.4%（北維 0.5%）", "升破 3%", "powered shell 溢價消失"],
    ["6", "次年交付產能預租率", "96%", "跌破 85%", "需求動能轉弱的最早訊號"],
    ["7–8", "變壓器／燃氣輪機交期", "75–160 週／3–4 年", "縮短逾 25%", "L1 瓶頸鬆動，考慮退出設備商"],
    ["9", "CoWoS／HBM 預訂", "完全售罄；HBM 積壓達 52 週", "出現可用產能", "L2 週期見頂訊號"],
    ["10", "二手 H100 成交價", "$15,000–20,000", "跌破 $10,000", "重估所有含 IT 資產"],
    ["11", "折舊年限假設", "已有延長爭議", "任一大型業者再度延長", "獲利品質下降的早期訊號"],
    ["12", { text: "企業能歸因 EBIT 的比例", options: { bold: true } }, "39%", { text: "升破 55%／跌破 30%", options: { bold: true, color: C.verd } }, "升破＝加碼應用層；跌破＝償債基礎鬆動"],
  ];
  tbl(s, rows, { x: M, y: 2.14, w: 12.09, colW: [0.55, 2.9, 3.2, 2.34, 3.1], rowH: 0.375, size: 9.5 });
  footer(s);
}

/* ============ S22 — 路線圖 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "10 — ROADMAP",
    title: "執行路線圖",
    lede: "先防守，再部署，最後保留逆週期彈藥。",
  });

  const phases = [
    {
      t: "0–6 個月", h: "防守與定位", fill: C.copperW, tc: C.copper,
      items: [
        "現有組合 AI 可替代性壓力測試",
        "建立穿透式終端客戶曝險計算",
        "建立 12 項指標監控機制",
        "鎖定 2–3 個 L1／L3 工業服務平台，完成 LOI",
        "招募 2 位產業 operating partner",
      ],
    },
    {
      t: "6–18 個月", h: "核心部署", fill: C.surf, tc: C.ink,
      items: [
        "L1 電力設備／工程服務平台首購＋2–3 件 add-on（15–20%）",
        "L3 機電／散熱／運維平台建立（15–20%）",
        "2–3 件 Services-as-Software 收購並導入 AI 改造（10–15%）",
        "建立 powered shell／表後發電專案管道",
        "與 1–2 家主權基金建立共同投資關係",
      ],
    },
    {
      t: "18–36 個月", h: "收割與逆週期", fill: C.verdW, tc: C.verd,
      items: [
        "L1／L3 平台第一次部分變現，實現 DPI",
        "依情境訊號決定是否啟動逆週期部署",
        "Services-as-Software 以「利潤率結構性提升」敘事退出",
        "重新評估 L2 部位是否已進入週期高點",
        "保留 10% 乾火藥",
      ],
    },
  ];
  phases.forEach((p, i) => {
    const x = M + i * 4.09;
    card(s, { x, y: 2.2, w: 3.89, h: 4.05, fill: p.fill, line: p.fill });
    s.addText(p.t, { x: x + 0.3, y: 2.4, w: 3.3, h: 0.32, margin: 0, fontSize: 12, bold: true, charSpacing: 1.2, color: p.tc, fontFace: F.num });
    s.addText(p.h, { x: x + 0.3, y: 2.72, w: 3.3, h: 0.42, margin: 0, fontSize: 19, bold: true, color: C.ink, fontFace: F.cjk });
    bullets(s, p.items, { x: x + 0.3, y: 3.26, w: 3.32, h: 2.85, size: 11, gap: 9 });
  });

  s.addText("主權資本是最清晰的退出路徑：在其無法自行執行的中型工業資產建立平台，再整體出售給尋求規模部署的主權基金。", {
    x: M, y: 6.44, w: 12.09, h: 0.4, margin: 0, fontSize: 11.5, color: C.muted, fontFace: F.cjk,
  });
  footer(s);
}

/* ============ S23 — 結論 ============ */
{
  const s = newSlide(true);
  header(s, { dark: true, eyebrow: "CLOSING", title: "三句話" });

  const closes = [
    ["1", "五層蛋糕的正確用法是找出當下的瓶頸，而不是把資金平均攤在五層上。", "2026 年的瓶頸在電力與電力設備，2028 年的瓶頸會在應用層的變現能力。"],
    ["2", "私募基金的比較優勢，不在於比別人更看好 AI，而在於能買下並改造那些「無論 AI 成敗都必須存在」的事業。", "電力工程、機電施工、資料中心運維，以及可被 AI 重寫成本結構的專業服務業——進場倍數合理、現金流為正、可承載債務、有真實的 AI 需求連結。"],
    ["3", "最大的風險不是 AI 失敗，而是用錯誤的資本結構去持有正確的資產。", "換租測試、穿透式集中度、避免抵押品與違約情境正相關——這三項紀律的價值，高於任何對 AI 前景的判斷。"],
  ];
  closes.forEach((c, i) => {
    const y = 1.75 + i * 1.68;
    s.addText(c[0], { x: M, y: y - 0.06, w: 0.7, h: 0.7, margin: 0, fontSize: 40, bold: true, color: C.copper, fontFace: F.num });
    s.addText(c[1], { x: M + 0.85, y, w: 11.2, h: 0.72, margin: 0, fontSize: 17, bold: true, color: C.white, fontFace: F.cjk, lineSpacingMultiple: 1.25 });
    s.addText(c[2], { x: M + 0.85, y: y + 0.76, w: 11.2, h: 0.62, margin: 0, fontSize: 12, color: C.mutedD, fontFace: F.cjk, lineSpacingMultiple: 1.25 });
  });
  footer(s, true);
}

/* ============ S24 — 資料與免責 ============ */
{
  const s = newSlide();
  header(s, {
    eyebrow: "APPENDIX — DATA QUALITY",
    title: "資料信心度與使用說明",
    lede: "AI 領域的二手數據矛盾嚴重。本報告對每項關鍵數據標註信心度，低信心者僅取方向不取絕對值。",
  });

  const rows = [
    head(["信心度", "代表數據", "來源類型", "使用方式"]),
    [{ text: "高", options: { bold: true, color: C.verd } }, "空置率 1.4%／預租 96%／私募基礎設施募資 $2,507 億／Anthropic 估值近 $1 兆", "JLL、CBRE、S&P Global、CNBC", "可直接引用"],
    [{ text: "中高", options: { bold: true } }, "資料中心 capex ≈$1 兆／變壓器交期／超大規模發債 $1,360 億", "Dell'Oro、pv magazine、Man Group", "可引用，注意口徑差異"],
    [{ text: "中", options: { bold: true, color: C.copper } }, "半導體市場規模／CoWoS 售罄／GPU 租賃價／企業 EBIT 歸因 39%", "產業預測與調查", "建議自行向 neocloud 詢價驗證 GPU 價格"],
    [{ text: "低", options: { bold: true, color: C.oxide } }, "OpenAI／Anthropic ARR 數字／表外承諾 $1.65 兆", "二手彙整平台、獨立研究", { text: "僅取方向，不取絕對值", options: { bold: true } }],
  ];
  tbl(s, rows, { x: M, y: 2.14, w: 12.09, colW: [1.3, 4.6, 2.99, 3.2], rowH: 0.62, size: 11 });

  card(s, { x: M, y: 5.1, w: 12.09, h: 1.55, fill: C.surf, line: C.surf });
  s.addText("使用說明", { x: M + 0.34, y: 5.26, w: 5, h: 0.3, margin: 0, fontSize: 13, bold: true, color: C.ink, fontFace: F.cjk });
  bullets(s, [
    "本報告為產業結構與資本配置之策略分析，非投資建議，不構成任何證券之要約或推介。",
    "單位經濟學模型（1 GW 全鏈）、配置權重、情境機率為分析師自行推導，非引用外部研究；假設已完整揭露於完整版報告。",
    "資料截止於 2026 年 8 月上旬。所有前瞻性陳述均涉及不確定性，實際結果可能有重大差異。",
  ], { x: M + 0.34, y: 5.6, w: 11.4, h: 0.95, size: 11, gap: 5, color: C.muted });
  footer(s);
}

pres.writeFile({ fileName: process.argv[2] || "ai-five-layer-cake-pe.pptx" }).then((f) => console.log("wrote", f));
