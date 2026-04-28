const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

// Icons
const { FaUser, FaChartBar, FaList, FaPills, FaLayerGroup,
        FaBullseye, FaChartLine, FaPercentage, FaUsers,
        FaCalendarCheck, FaClipboardList, FaRocket, FaComments } = require("react-icons/fa");

// Brand colors (no # prefix per pptxgenjs rules)
const C = {
  blue:      "0000BE",
  blueLight: "3344C8",
  blueDark:  "00007A",
  accent:    "FF005D",
  burg:      "7F0035",
  white:     "FFFFFF",
  bg:        "F3F5FC",
  dark:      "0D0D3B",
  muted:     "7B8BB2",
  green:     "12B76A",
  amber:     "F79009",
  red:       "F04438",
  textDark:  "1A1A2E",
};

async function icon(IconComp, color = "#FFFFFF", size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComp, { color, size: String(size) })
  );
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// Shadow factory (fresh obj each call - required by pptxgenjs)
const sh = () => ({ type: "outer", blur: 8, offset: 2, angle: 135, color: "000000", opacity: 0.10 });

async function build() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title = "Apresentação Medicamentos Especiais";

  // ─── SLIDE 1 — Quem sou eu ───────────────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.dark };

    // Left: blue accent band
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.5, h: 5.625, fill: { color: C.blue } });
    // Accent stripe
    sl.addShape(pres.shapes.RECTANGLE, { x: 3.5, y: 0, w: 0.08, h: 5.625, fill: { color: C.accent } });

    // Name area on blue
    sl.addText("Farmacêutica\nResponsável", { x: 0.4, y: 0.6, w: 2.9, h: 0.8, fontSize: 11, color: "AABBEE", bold: false, margin: 0 });
    sl.addText("Ana Carolina\nMendes", { x: 0.4, y: 1.25, w: 2.9, h: 1.1, fontSize: 28, color: C.white, bold: true, margin: 0, lineSpacingMultiple: 1.1 });

    // Divider
    sl.addShape(pres.shapes.LINE, { x: 0.4, y: 2.55, w: 2.8, h: 0, line: { color: C.accent, width: 2 } });

    // Meta info on blue
    const metas = [
      "Gerente de Contas — Medicamentos Especiais",
      "8 anos na empresa",
      "Região Nordeste / Matriz Fortaleza",
    ];
    let my = 2.75;
    for (const m of metas) {
      sl.addText(m, { x: 0.4, y: my, w: 2.9, h: 0.35, fontSize: 10, color: "C8D4F5", margin: 0 });
      my += 0.38;
    }

    // Right side bullets
    sl.addText("Sobre a minha carteira", { x: 3.8, y: 0.45, w: 5.8, h: 0.45, fontSize: 16, color: C.white, bold: true, margin: 0 });

    const bullets = [
      { icon: FaChartBar, label: "R$ 48,7M em faturamento 2025" },
      { icon: FaPills,    label: "2,3 milhões de unidades vendidas" },
      { icon: FaUsers,    label: "1.847 clientes ativos na carteira" },
      { icon: FaBullseye, label: "104% de atingimento da meta anual" },
    ];
    let by = 1.15;
    for (const b of bullets) {
      const ic = await icon(b.icon, "#FF005D", 256);
      sl.addImage({ data: ic, x: 3.8, y: by + 0.02, w: 0.28, h: 0.28 });
      sl.addText(b.label, { x: 4.2, y: by, w: 5.4, h: 0.32, fontSize: 13, color: C.white, margin: 0 });
      by += 0.72;
    }

    // Bottom tag
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.25, w: 10, h: 0.375, fill: { color: C.blueDark } });
    sl.addText("Apresentação à Nova Diretoria — Abril 2026", { x: 0.5, y: 5.27, w: 9, h: 0.33, fontSize: 9, color: "7B9BE0", italic: true, margin: 0 });
  }

  // ─── SLIDE 2 — Carteira em números ───────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("Minha Carteira em Números", { x: 0.5, y: 0.3, w: 9, h: 0.55, fontSize: 22, bold: true, color: C.blue, margin: 0 });
    sl.addText("Snapshot — acumulado 2025", { x: 0.5, y: 0.82, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    const kpis = [
      { val: "R$ 48,7M",    sub: "Faturamento total 2025",   yoy: "+12,4% vs 2024", col: C.blue   },
      { val: "2,3 Mi",      sub: "Unidades vendidas",        yoy: "+8,1% vs 2024",  col: C.blueLight },
      { val: "1.847",       sub: "Clientes ativos",          yoy: "+6,3% vs 2024",  col: C.accent },
    ];

    let kx = 0.5;
    for (const k of kpis) {
      sl.addShape(pres.shapes.RECTANGLE, { x: kx, y: 1.25, w: 2.9, h: 3.5, fill: { color: C.white }, shadow: sh() });
      sl.addShape(pres.shapes.RECTANGLE, { x: kx, y: 1.25, w: 2.9, h: 0.12, fill: { color: k.col } });
      sl.addText(k.val, { x: kx + 0.15, y: 1.75, w: 2.6, h: 1.2, fontSize: 42, bold: true, color: k.col, align: "center", margin: 0 });
      sl.addText(k.sub, { x: kx + 0.15, y: 3.1, w: 2.6, h: 0.4, fontSize: 12, color: C.textDark, align: "center", margin: 0 });
      sl.addShape(pres.shapes.LINE, { x: kx + 0.5, y: 3.6, w: 1.9, h: 0, line: { color: "E0E4F0", width: 0.75 } });
      sl.addText(k.yoy, { x: kx + 0.15, y: 3.7, w: 2.6, h: 0.3, fontSize: 11, color: C.green, bold: true, align: "center", margin: 0 });
      kx += 3.15;
    }

    sl.addText("*Números fictícios para fins de apresentação", { x: 0.5, y: 5.3, w: 9, h: 0.25, fontSize: 8, color: C.muted, italic: true, margin: 0 });
  }

  // ─── SLIDE 3 — Agenda ─────────────────────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.dark };

    sl.addText("O que veremos hoje", { x: 0.5, y: 0.3, w: 9, h: 0.55, fontSize: 24, bold: true, color: C.white, margin: 0 });
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 0.9, w: 1.2, h: 0.06, fill: { color: C.accent } });

    const blocks = [
      { num: "01", title: "Visão da Carteira",    sub: "Mercado & posicionamento",   col: C.blue,    ic: FaLayerGroup },
      { num: "02", title: "Resultados 2025",      sub: "Metas, receita & margem",    col: C.green,   ic: FaChartLine  },
      { num: "03", title: "1º Trimestre 2026",    sub: "Ritmo atual & scorecard",    col: C.amber,   ic: FaCalendarCheck },
      { num: "04", title: "Agenda & Próximos Passos", sub: "Oportunidades & desafios", col: C.accent, ic: FaRocket    },
    ];

    let bx = 0.5;
    for (const b of blocks) {
      sl.addShape(pres.shapes.RECTANGLE, { x: bx, y: 1.35, w: 2.15, h: 3.5, fill: { color: "15153A" }, shadow: sh() });
      sl.addShape(pres.shapes.RECTANGLE, { x: bx, y: 1.35, w: 2.15, h: 0.08, fill: { color: b.col } });
      sl.addText(b.num, { x: bx + 0.1, y: 1.55, w: 1.9, h: 0.55, fontSize: 36, bold: true, color: b.col, margin: 0 });
      const ic = await icon(b.ic, "#" + b.col, 256);
      sl.addImage({ data: ic, x: bx + 1.5, y: 1.6, w: 0.4, h: 0.4 });
      sl.addShape(pres.shapes.LINE, { x: bx + 0.1, y: 2.25, w: 1.9, h: 0, line: { color: "2A2A5A", width: 0.75 } });
      sl.addText(b.title, { x: bx + 0.1, y: 2.4, w: 1.9, h: 0.7, fontSize: 13, bold: true, color: C.white, margin: 0 });
      sl.addText(b.sub, { x: bx + 0.1, y: 3.15, w: 1.9, h: 0.7, fontSize: 10, color: C.muted, margin: 0, lineSpacingMultiple: 1.3 });
      bx += 2.25;
    }
  }

  // ─── SLIDE 4 — Market share ───────────────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("Market Share — Medicamentos Especiais", { x: 0.5, y: 0.3, w: 9, h: 0.55, fontSize: 20, bold: true, color: C.blue, margin: 0 });
    sl.addText("Nordeste · Distribuição por operadora · 2025", { x: 0.5, y: 0.82, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    // Donut
    sl.addChart(pres.charts.DOUGHNUT, [{
      name: "Share",
      labels: ["Nossa Fatia", "Concorrente A", "Concorrente B", "Outros"],
      values: [23, 31, 27, 19],
    }], {
      x: 0.5, y: 1.15, w: 5.5, h: 4.1,
      chartColors: [C.blue, "CBD5E1", "94A3B8", "E2E8F0"],
      holeSize: 60,
      showPercent: true,
      dataLabelColor: C.textDark,
      dataLabelFontSize: 11,
      showLegend: true,
      legendPos: "b",
      legendFontSize: 10,
      chartArea: { fill: { color: C.bg } },
    });

    // Stats right
    const stats = [
      { val: "23%",    label: "Nossa participação 2025", color: C.blue },
      { val: "↑ 1,8pp", label: "vs mesmo período 2024", color: C.green },
      { val: "3.200",  label: "Total prescritores na região", color: C.blueLight },
    ];
    let sy = 1.4;
    for (const s of stats) {
      sl.addShape(pres.shapes.RECTANGLE, { x: 6.3, y: sy, w: 3.2, h: 0.95, fill: { color: C.white }, shadow: sh() });
      sl.addText(s.val, { x: 6.45, y: sy + 0.08, w: 1.2, h: 0.5, fontSize: 22, bold: true, color: s.color, margin: 0 });
      sl.addText(s.label, { x: 6.45, y: sy + 0.52, w: 2.9, h: 0.35, fontSize: 9, color: C.muted, margin: 0 });
      sy += 1.1;
    }
  }

  // ─── SLIDE 5 — Composição da carteira ────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("Composição da Carteira por Segmento", { x: 0.5, y: 0.3, w: 9, h: 0.55, fontSize: 20, bold: true, color: C.blue, margin: 0 });
    sl.addText("Participação em receita · 2025", { x: 0.5, y: 0.82, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    sl.addChart(pres.charts.BAR, [{
      name: "Receita (R$ Mi)",
      labels: ["Oncologia", "Imunologia", "Cardiologia", "Neurologia", "Outros"],
      values: [17.0, 13.6, 8.8, 5.8, 3.5],
    }], {
      x: 0.5, y: 1.15, w: 6, h: 4.1,
      barDir: "bar",
      barGapWidthPct: 40,
      chartColors: [C.blue, C.blueLight, "6680D4", "8FA0E0", C.muted],
      showValue: true,
      dataLabelPosition: "outEnd",
      dataLabelColor: C.textDark,
      dataLabelFontSize: 10,
      catAxisLabelColor: C.textDark,
      valAxisLabelColor: C.muted,
      valGridLine: { color: "E0E4F0", size: 0.5 },
      catGridLine: { style: "none" },
      chartArea: { fill: { color: C.bg } },
      showLegend: false,
    });

    // Right: key insight cards
    const ins = [
      { col: C.blue,      title: "Oncologia lidera",       body: "35% da receita total;\ncrescimento de 14% vs 2024" },
      { col: C.blueLight, title: "Imuno em expansão",      body: "28% da carteira;\n+5 novos laboratórios em 2025" },
      { col: C.accent,    title: "Cardio alavancagem",     body: "Potencial de R$ 3Mi\nnão explorado na região" },
    ];
    let iy = 1.15;
    for (const i of ins) {
      sl.addShape(pres.shapes.RECTANGLE, { x: 6.75, y: iy, w: 2.8, h: 1.2, fill: { color: C.white }, shadow: sh() });
      sl.addShape(pres.shapes.RECTANGLE, { x: 6.75, y: iy, w: 0.07, h: 1.2, fill: { color: i.col } });
      sl.addText(i.title, { x: 6.95, y: iy + 0.1, w: 2.4, h: 0.3, fontSize: 11, bold: true, color: i.col, margin: 0 });
      sl.addText(i.body, { x: 6.95, y: iy + 0.42, w: 2.4, h: 0.65, fontSize: 9, color: C.textDark, margin: 0, lineSpacingMultiple: 1.3 });
      iy += 1.32;
    }
  }

  // ─── SLIDE 6 — Meta vs Realizado 2025 ────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.dark };

    sl.addText("Meta vs Realizado — 2025", { x: 0.5, y: 0.28, w: 9, h: 0.52, fontSize: 22, bold: true, color: C.white, margin: 0 });
    sl.addText("Faturamento total acumulado", { x: 0.5, y: 0.77, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    // Big achievement number
    sl.addText("104%", { x: 1, y: 1.15, w: 4, h: 1.6, fontSize: 88, bold: true, color: C.green, align: "center", margin: 0 });
    sl.addText("de atingimento da meta", { x: 1, y: 2.75, w: 4, h: 0.4, fontSize: 13, color: "B0C4FF", align: "center", margin: 0 });

    // Progress bars
    const bars = [
      { label: "Meta", val: 46.8, pct: 100, col: "2A2A5A" },
      { label: "Realizado", val: 48.7, pct: 104, col: C.green },
    ];
    let bry = 1.4;
    for (const b of bars) {
      sl.addText(b.label, { x: 5.4, y: bry, w: 1.5, h: 0.3, fontSize: 10, color: C.muted, margin: 0 });
      sl.addText(`R$ ${b.val}M`, { x: 8.5, y: bry, w: 1.1, h: 0.3, fontSize: 10, color: C.white, bold: true, align: "right", margin: 0 });
      // Track
      sl.addShape(pres.shapes.RECTANGLE, { x: 5.4, y: bry + 0.32, w: 4.1, h: 0.38, fill: { color: "2A2A5A" } });
      // Fill (cap at 100% width)
      const fw = Math.min((b.pct / 110) * 4.1, 4.1);
      sl.addShape(pres.shapes.RECTANGLE, { x: 5.4, y: bry + 0.32, w: fw, h: 0.38, fill: { color: b.col } });
      bry += 1.05;
    }

    // SCA note
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.4, y: 3.1, w: 4.1, h: 1.9, fill: { color: "15153A" } });
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.4, y: 3.1, w: 0.06, h: 1.9, fill: { color: C.accent } });
    sl.addText([
      { text: "Situação: ", options: { bold: true, color: C.green } },
      { text: "Fechamos 2025 em 104% da meta.\n", options: { color: "C8D4F5" } },
      { text: "Complicação: ", options: { bold: true, color: C.amber } },
      { text: "Set/Out desafiadores com ruptura de fornecedor.\n", options: { color: "C8D4F5" } },
      { text: "Ação: ", options: { bold: true, color: C.blue } },
      { text: "Antecipação de pedidos em outubro compensou o impacto.", options: { color: "C8D4F5" } },
    ], { x: 5.55, y: 3.18, w: 3.85, h: 1.75, fontSize: 10, margin: 0, lineSpacingMultiple: 1.4 });
  }

  // ─── SLIDE 7 — Evolução de receita 2025 ──────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("Evolução de Receita — Mês a Mês 2025", { x: 0.5, y: 0.28, w: 9, h: 0.52, fontSize: 20, bold: true, color: C.blue, margin: 0 });
    sl.addText("Faturamento em R$ Milhões", { x: 0.5, y: 0.77, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    sl.addChart(pres.charts.AREA, [{
      name: "Receita (R$ Mi)",
      labels: ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"],
      values: [3.4, 3.1, 3.8, 4.2, 4.0, 3.7, 4.1, 3.9, 3.2, 4.5, 5.2, 5.6],
    }], {
      x: 0.5, y: 1.15, w: 9, h: 3.9,
      chartColors: [C.blue],
      lineSize: 2.5,
      lineSmooth: true,
      showValue: false,
      catAxisLabelColor: C.textDark,
      valAxisLabelColor: C.muted,
      valGridLine: { color: "E0E4F0", size: 0.5 },
      catGridLine: { style: "none" },
      chartArea: { fill: { color: C.bg } },
      showLegend: false,
    });

    // Callout annotations
    const notes = [
      { x: 0.65, y: 1.2, txt: "Ruptura\nfornecedor", col: C.red    },
      { x: 7.55, y: 1.0, txt: "Black Friday\n+ estoque",  col: C.green  },
    ];
    for (const n of notes) {
      sl.addShape(pres.shapes.RECTANGLE, { x: n.x, y: n.y, w: 1.45, h: 0.55, fill: { color: n.col }, shadow: sh() });
      sl.addText(n.txt, { x: n.x + 0.06, y: n.y + 0.04, w: 1.33, h: 0.48, fontSize: 8, color: C.white, bold: true, align: "center", margin: 0 });
    }
  }

  // ─── SLIDE 8 — Margem e lucratividade ────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("Margem e Lucratividade — 2025", { x: 0.5, y: 0.28, w: 9, h: 0.52, fontSize: 20, bold: true, color: C.blue, margin: 0 });
    sl.addText("Receita bruta (barras) vs Margem % (linha) por trimestre", { x: 0.5, y: 0.77, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    sl.addChart([
      {
        type: pres.charts.BAR,
        data: [{ name: "Receita (R$ Mi)", labels: ["1T25","2T25","3T25","4T25"], values: [10.3, 11.9, 11.2, 15.3] }],
        options: { barDir: "col", chartColors: [C.blue], chartArea: { fill: { color: C.bg } }, barGapWidthPct: 50 },
      },
      {
        type: pres.charts.LINE,
        data: [{ name: "Margem %", labels: ["1T25","2T25","3T25","4T25"], values: [18.2, 19.4, 17.8, 21.3] }],
        options: { chartColors: [C.accent], lineSize: 2.5, secondaryValAxis: true },
      },
    ], {
      x: 0.5, y: 1.1, w: 9, h: 4.1,
      valAxisLabelColor: C.muted,
      catAxisLabelColor: C.textDark,
      valGridLine: { color: "E0E4F0", size: 0.5 },
      catGridLine: { style: "none" },
      showLegend: true,
      legendPos: "t",
      legendFontSize: 10,
      chartArea: { fill: { color: C.bg } },
    });
  }

  // ─── SLIDE 9 — Volume e clientes ativos ──────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("Volume & Clientes Ativos — 2025", { x: 0.5, y: 0.28, w: 9, h: 0.52, fontSize: 20, bold: true, color: C.blue, margin: 0 });

    // 2 KPI cards
    const kpis = [
      { val: "2,3 Mi",  sub: "Unidades vendidas",  trend: "+8,1% vs 2024", col: C.blue,      data: [1.8,1.85,1.9,2.0,2.05,2.0,2.05,2.1,2.0,2.15,2.25,2.3] },
      { val: "1.847",   sub: "Clientes ativos",     trend: "+6,3% vs 2024", col: C.blueLight, data: [1580,1610,1650,1680,1700,1710,1720,1750,1760,1790,1820,1847] },
    ];

    let kx = 0.5;
    for (const k of kpis) {
      sl.addShape(pres.shapes.RECTANGLE, { x: kx, y: 1.15, w: 4.5, h: 3.8, fill: { color: C.white }, shadow: sh() });
      sl.addShape(pres.shapes.RECTANGLE, { x: kx, y: 1.15, w: 4.5, h: 0.1, fill: { color: k.col } });
      sl.addText(k.val, { x: kx + 0.2, y: 1.45, w: 4.1, h: 1.0, fontSize: 52, bold: true, color: k.col, margin: 0 });
      sl.addText(k.sub, { x: kx + 0.2, y: 2.5, w: 4.1, h: 0.35, fontSize: 12, color: C.textDark, margin: 0 });
      sl.addText(k.trend, { x: kx + 0.2, y: 2.85, w: 4.1, h: 0.3, fontSize: 11, color: C.green, bold: true, margin: 0 });
      sl.addChart(pres.charts.LINE, [{ name: "Tendência", labels: ["J","F","M","A","M","J","J","A","S","O","N","D"], values: k.data }], {
        x: kx + 0.2, y: 3.25, w: 4.1, h: 1.45,
        chartColors: [k.col],
        lineSize: 2,
        lineSmooth: true,
        showValue: false,
        catAxisLabelColor: C.muted,
        valAxisLabelColor: "FFFFFF",
        valGridLine: { style: "none" },
        catGridLine: { style: "none" },
        showLegend: false,
        chartArea: { fill: { color: C.white } },
      });
      kx += 5.0;
    }
  }

  // ─── SLIDE 10 — Ritmo 1T26 ─────────────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("1T26 — Ritmo vs Meta e vs Ano Anterior", { x: 0.5, y: 0.28, w: 9, h: 0.52, fontSize: 20, bold: true, color: C.blue, margin: 0 });
    sl.addText("Faturamento mensal em R$ Milhões", { x: 0.5, y: 0.77, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    sl.addChart([
      {
        type: pres.charts.BAR,
        data: [
          { name: "1T25", labels: ["Janeiro","Fevereiro","Março"], values: [3.4, 3.1, 3.8] },
          { name: "1T26", labels: ["Janeiro","Fevereiro","Março"], values: [3.8, 3.5, 4.1] },
        ],
        options: { barDir: "col", chartColors: ["CBD5E1", C.blue], barGapWidthPct: 30, chartArea: { fill: { color: C.bg } } },
      },
      {
        type: pres.charts.LINE,
        data: [{ name: "Meta 1T26", labels: ["Janeiro","Fevereiro","Março"], values: [3.7, 3.4, 4.0] }],
        options: { chartColors: [C.accent], lineSize: 2, lineDash: "dash" },
      },
    ], {
      x: 0.5, y: 1.1, w: 9, h: 4.1,
      catAxisLabelColor: C.textDark,
      valAxisLabelColor: C.muted,
      valGridLine: { color: "E0E4F0", size: 0.5 },
      catGridLine: { style: "none" },
      showLegend: true,
      legendPos: "t",
      legendFontSize: 10,
      chartArea: { fill: { color: C.bg } },
    });
  }

  // ─── SLIDE 11 — Scorecard ─────────────────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.bg };

    sl.addText("Scorecard — 1º Trimestre 2026", { x: 0.5, y: 0.28, w: 9, h: 0.52, fontSize: 20, bold: true, color: C.blue, margin: 0 });
    sl.addText("5 indicadores · status vs meta", { x: 0.5, y: 0.77, w: 9, h: 0.3, fontSize: 11, color: C.muted, margin: 0 });

    const rows = [
      { metric: "Receita Bruta",  val: "R$ 11,4M",   meta: "R$ 11,1M", pct: "103%", status: "green"  },
      { metric: "Volume (un.)",   val: "580.000",     meta: "576.000",  pct: "101%", status: "green"  },
      { metric: "Market Share",   val: "23,4%",       meta: "23,0%",    pct: "+0,4pp", status: "green"  },
      { metric: "Meta Atingida",  val: "103%",        meta: "100%",     pct: "103%", status: "green"  },
      { metric: "Margem Bruta",   val: "19,1%",       meta: "19,5%",    pct: "-0,4pp", status: "amber"  },
    ];

    const statusColor = { green: C.green, amber: C.amber, red: C.red };
    const statusLabel = { green: "✓ OK", amber: "⚠ Atenção", red: "✕ Risco" };

    // Header
    const hCols = [0.5, 3.2, 5.5, 7.4, 8.7];
    const hW    = [2.5, 2.1, 1.7, 1.1, 1.0];
    const hLabels = ["Indicador", "Realizado", "Meta", "% Ating.", "Status"];
    for (let i = 0; i < hLabels.length; i++) {
      sl.addShape(pres.shapes.RECTANGLE, { x: hCols[i], y: 1.2, w: hW[i], h: 0.38, fill: { color: C.blue } });
      sl.addText(hLabels[i], { x: hCols[i] + 0.08, y: 1.22, w: hW[i] - 0.1, h: 0.34, fontSize: 10, bold: true, color: C.white, margin: 0 });
    }

    let ry = 1.62;
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const bg = i % 2 === 0 ? C.white : "EEF1FB";
      for (let j = 0; j < hCols.length; j++) {
        sl.addShape(pres.shapes.RECTANGLE, { x: hCols[j], y: ry, w: hW[j], h: 0.62, fill: { color: bg } });
      }
      sl.addText(r.metric, { x: hCols[0] + 0.08, y: ry + 0.12, w: hW[0] - 0.1, h: 0.4, fontSize: 11, bold: true, color: C.textDark, margin: 0 });
      sl.addText(r.val,    { x: hCols[1] + 0.08, y: ry + 0.12, w: hW[1] - 0.1, h: 0.4, fontSize: 11, color: C.textDark, margin: 0 });
      sl.addText(r.meta,   { x: hCols[2] + 0.08, y: ry + 0.12, w: hW[2] - 0.1, h: 0.4, fontSize: 11, color: C.muted, margin: 0 });
      sl.addText(r.pct,    { x: hCols[3] + 0.08, y: ry + 0.12, w: hW[3] - 0.1, h: 0.4, fontSize: 11, bold: true, color: statusColor[r.status], margin: 0 });
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: hCols[4] + 0.06, y: ry + 0.1, w: 0.9, h: 0.42, fill: { color: statusColor[r.status] }, rectRadius: 0.08 });
      sl.addText(statusLabel[r.status], { x: hCols[4] + 0.06, y: ry + 0.12, w: 0.9, h: 0.38, fontSize: 9, bold: true, color: C.white, align: "center", margin: 0 });
      ry += 0.66;
    }
  }

  // ─── SLIDE 12 — O que está em jogo em 2026 ───────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.dark };

    sl.addText("O que está em jogo em 2026", { x: 0.5, y: 0.28, w: 9, h: 0.52, fontSize: 22, bold: true, color: C.white, margin: 0 });
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 0.86, w: 1.2, h: 0.06, fill: { color: C.accent } });

    // Oportunidades card
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.1, w: 4.3, h: 4.0, fill: { color: "0A0A30" }, shadow: sh() });
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.1, w: 4.3, h: 0.08, fill: { color: C.green } });
    sl.addText("Oportunidades", { x: 0.65, y: 1.22, w: 4.0, h: 0.4, fontSize: 14, bold: true, color: C.green, margin: 0 });

    const opps = [
      "Lançamento de 3 biosimilares na Imunologia previsto para 2S26",
      "Expansão para CE interior: 12 municípios ainda sem cobertura",
      "Contrato com plano B2B de 4.000 vidas em negociação final",
    ];
    let oy = 1.75;
    for (const o of opps) {
      sl.addShape(pres.shapes.OVAL, { x: 0.65, y: oy + 0.07, w: 0.15, h: 0.15, fill: { color: C.green } });
      sl.addText(o, { x: 0.88, y: oy, w: 3.75, h: 0.7, fontSize: 10, color: "C8D4F5", margin: 0, lineSpacingMultiple: 1.3 });
      oy += 0.85;
    }

    // Riscos card
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.1, w: 4.3, h: 4.0, fill: { color: "0A0A30" }, shadow: sh() });
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.1, w: 4.3, h: 0.08, fill: { color: C.amber } });
    sl.addText("Pontos de Atenção", { x: 5.35, y: 1.22, w: 4.0, h: 0.4, fontSize: 14, bold: true, color: C.amber, margin: 0 });

    const risks = [
      "Reajuste de tabela previsto para 2T26 pode impactar margem em 1-2pp",
      "Renovação do contrato com distribuidor principal vence em agosto",
    ];
    let rry = 1.75;
    for (const r of risks) {
      sl.addShape(pres.shapes.OVAL, { x: 5.35, y: rry + 0.07, w: 0.15, h: 0.15, fill: { color: C.amber } });
      sl.addText(r, { x: 5.58, y: rry, w: 3.75, h: 0.7, fontSize: 10, color: "C8D4F5", margin: 0, lineSpacingMultiple: 1.3 });
      rry += 0.85;
    }
  }

  // ─── SLIDE 13 — Encerramento ──────────────────────────────────────────────
  {
    const sl = pres.addSlide();
    sl.background = { color: C.blue };

    // Big accent shape
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.5, h: 5.625, fill: { color: C.accent } });

    sl.addText("Obrigada.", { x: 0.9, y: 0.7, w: 8.5, h: 1.2, fontSize: 64, bold: true, color: C.white, margin: 0 });

    sl.addText(
      "2025 foi um ano de resultados sólidos e aprendizados importantes.\nEstou pronta para aprofundar qualquer ponto com você.",
      { x: 0.9, y: 2.05, w: 8.0, h: 0.9, fontSize: 16, color: "C8D4FF", margin: 0, lineSpacingMultiple: 1.4 }
    );

    sl.addShape(pres.shapes.LINE, { x: 0.9, y: 3.1, w: 8.0, h: 0, line: { color: "FFFFFF", width: 0.5, transparency: 60 } });

    sl.addText("Ana Carolina Mendes  ·  ana.mendes@pagumenos.com.br  ·  (85) 99999-0000", {
      x: 0.9, y: 3.3, w: 8.0, h: 0.35, fontSize: 11, color: "C8D4FF", margin: 0,
    });

    const icChat = await icon(FaComments, "#FFFFFF", 256);
    sl.addImage({ data: icChat, x: 8.8, y: 3.22, w: 0.4, h: 0.4 });

    sl.addText("Abril 2026", { x: 0.9, y: 5.1, w: 2, h: 0.3, fontSize: 10, color: "8899DD", italic: true, margin: 0 });
  }

  await pres.writeFile({ fileName: "/home/claude/apresentacao_medicamentos.pptx" });
  console.log("✅ Done!");
}

build().catch(console.error);
