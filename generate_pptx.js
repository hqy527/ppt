const pptxgen = require("pptxgenjs");

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "GitHub Copilot";
pptx.company = "Ningbo University";
pptx.title = "逻辑综合流程重绘";

const slide = pptx.addSlide();
const W = 13.333;
const H = 7.5;

// Colors
const COLORS = {
  red: "A80F14",
  titleBlue: "234E8A",
  lightGray: "F7F8FA",
  lineGray: "D1D5DB",
  arrowGray: "CBD5E1",
  cardBorder: "D1D5DB",
  flow: {
    t: "3B82F6",
    opt: "22C55E",
    map: "F59E0B",
    post: "8B5CF6",
    out: "2563EB",
  },
  target: {
    perf: "EF4444",
    power: "3B82F6",
    area: "22C55E",
  },
};

// Top bar
slide.addShape(pptx.ShapeType.rect, {
  x: 0,
  y: 0,
  w: W,
  h: 0.65,
  fill: { color: COLORS.red },
  line: { color: COLORS.red },
});

slide.addShape(pptx.ShapeType.rect, {
  x: 0.4,
  y: 0.12,
  w: 0.4,
  h: 0.4,
  fill: { color: "FFFFFF" },
  line: { color: "FFFFFF" },
});
slide.addText("LOGO", {
  x: 0.4,
  y: 0.12,
  w: 0.4,
  h: 0.4,
  fontFace: "Microsoft YaHei",
  fontSize: 8,
  color: COLORS.red,
  align: "center",
  valign: "mid",
});
slide.addText("宁波大学  NINGBO UNIVERSITY", {
  x: 0.9,
  y: 0.1,
  w: 6,
  h: 0.5,
  fontFace: "Microsoft YaHei",
  fontSize: 16,
  bold: true,
  color: "FFFFFF",
  valign: "mid",
});

// Bottom placeholder line art
slide.addShape(pptx.ShapeType.rect, {
  x: 0,
  y: H - 0.85,
  w: W,
  h: 0.85,
  fill: { color: "FFFFFF" },
  line: { color: "E9DADA" },
});
slide.addText("校园线稿占位", {
  x: 0.2,
  y: H - 0.7,
  w: 3,
  h: 0.4,
  fontFace: "Microsoft YaHei",
  fontSize: 10,
  color: "E9DADA",
});
slide.addText("7", {
  x: W - 0.5,
  y: H - 0.4,
  w: 0.3,
  h: 0.2,
  fontFace: "Microsoft YaHei",
  fontSize: 10,
  color: "B0B0B0",
  align: "right",
});

// Layout
const xL = 0.6;
const wL = 3.1;
const xM = 4.1;
const wM = 5.3;
const xR = 9.7;
const wR = 3.0;

function addCardFrame(x, y, w, h, title) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h,
    fill: { color: "FFFFFF" },
    line: { color: COLORS.cardBorder, width: 1 },
    radius: 0.08,
  });
  slide.addShape(pptx.ShapeType.rect, {
    x,
    y,
    w,
    h: 0.28,
    fill: { color: COLORS.red },
    line: { color: COLORS.red },
  });
  slide.addText(title, {
    x: x + 0.1,
    y: y + 0.03,
    w: w - 0.2,
    h: 0.22,
    fontFace: "Microsoft YaHei",
    fontSize: 12,
    color: "FFFFFF",
    bold: true,
  });
}

// Left cards
const cardH = 1.6;
const cardGap = 0.25;
let y = 1.1;

// Card 1: HDL
addCardFrame(xL, y, wL, cardH, "HDL 输入");
slide.addText(
  "module adder4 (\n  input  [3:0] a,b,\n  output [4:0] y\n);\nassign y = a + b;\nendmodule",
  {
    x: xL + 0.15,
    y: y + 0.38,
    w: wL - 0.3,
    h: 1.1,
    fontFace: "Consolas",
    fontSize: 10,
    color: "333333",
  }
);

// Card 2: AIG
y += cardH + cardGap;
addCardFrame(xL, y, wL, cardH, "AIG 图");
const nodeColor = "4C8BD6";
const nx = xL + 0.4;
const ny = y + 0.55;
const dx = 0.7;
const dy = 0.35;
const nodes = [
  { x: nx + 1.0, y: ny - 0.1 },
  { x: nx + 0.3, y: ny + 0.2 },
  { x: nx + 1.7, y: ny + 0.2 },
  { x: nx, y: ny + 0.55 },
  { x: nx + 1.0, y: ny + 0.55 },
  { x: nx + 2.0, y: ny + 0.55 },
];
for (const n of nodes) {
  slide.addShape(pptx.ShapeType.ellipse, {
    x: n.x,
    y: n.y,
    w: 0.12,
    h: 0.12,
    fill: { color: nodeColor },
    line: { color: nodeColor },
  });
}
const lines = [
  [nodes[0], nodes[1]],
  [nodes[0], nodes[2]],
  [nodes[1], nodes[3]],
  [nodes[1], nodes[4]],
  [nodes[2], nodes[4]],
  [nodes[2], nodes[5]],
];
for (const [a, b] of lines) {
  slide.addShape(pptx.ShapeType.line, {
    x: a.x + 0.06,
    y: a.y + 0.06,
    w: b.x - a.x,
    h: b.y - a.y,
    line: { color: nodeColor, width: 1 },
  });
}
slide.addText("Node=7, Level=3", {
  x: xL + 0.15,
  y: y + 1.22,
  w: wL - 0.3,
  h: 0.2,
  fontFace: "Microsoft YaHei",
  fontSize: 10,
  color: "666666",
  align: "center",
});

// Card 3: Tech Mapping
y += cardH + cardGap;
addCardFrame(xL, y, wL, cardH, "Tech Mapping");
const cellY = y + 0.55;
for (let i = 0; i < 3; i++) {
  slide.addShape(pptx.ShapeType.rect, {
    x: xL + 0.35 + i * 0.9,
    y: cellY,
    w: 0.7,
    h: 0.45,
    fill: { color: "E6F0FF" },
    line: { color: "7AA7E8" },
  });
  slide.addShape(pptx.ShapeType.line, {
    x: xL + 0.35 + i * 0.9 + 0.35,
    y: cellY + 0.45,
    w: 0,
    h: 0.18,
    line: { color: "7AA7E8", width: 1 },
  });
}
slide.addText("Area=5.6 μm², Delay=3.2 ns", {
  x: xL + 0.15,
  y: y + 1.22,
  w: wL - 0.3,
  h: 0.2,
  fontFace: "Microsoft YaHei",
  fontSize: 10,
  color: "666666",
  align: "center",
});

// Middle title
slide.addText("逻辑综合流程", {
  x: xM,
  y: 1.0,
  w: wM,
  h: 0.4,
  fontFace: "Microsoft YaHei",
  fontSize: 24,
  bold: true,
  color: COLORS.titleBlue,
  align: "center",
});

function addFlowBlock(idx, title, desc, color) {
  const blockH = 0.7;
  const gap = 0.2;
  const startY = 1.6;
  const yPos = startY + idx * (blockH + gap);

  slide.addShape(pptx.ShapeType.roundRect, {
    x: xM + 0.1,
    y: yPos,
    w: wM - 0.2,
    h: blockH,
    fill: { color: COLORS.lightGray },
    line: { color: COLORS.lineGray },
    radius: 0.1,
  });

  slide.addShape(pptx.ShapeType.roundRect, {
    x: xM + 0.25,
    y: yPos + 0.12,
    w: 0.45,
    h: 0.45,
    fill: { color },
    line: { color },
    radius: 0.08,
  });
  slide.addText("◆", {
    x: xM + 0.25,
    y: yPos + 0.12,
    w: 0.45,
    h: 0.45,
    fontFace: "Microsoft YaHei",
    fontSize: 18,
    color: "FFFFFF",
    align: "center",
    valign: "mid",
  });

  slide.addText(title, {
    x: xM + 0.85,
    y: yPos + 0.05,
    w: wM - 1.0,
    h: 0.3,
    fontFace: "Microsoft YaHei",
    fontSize: 18,
    bold: true,
    color: color,
  });
  slide.addText(desc, {
    x: xM + 0.85,
    y: yPos + 0.33,
    w: wM - 1.0,
    h: 0.25,
    fontFace: "Microsoft YaHei",
    fontSize: 12,
    color: "555555",
  });

  if (idx < 4) {
    slide.addShape(pptx.ShapeType.downArrow, {
      x: xM + wM / 2 - 0.1,
      y: yPos + blockH + 0.03,
      w: 0.2,
      h: 0.16,
      fill: { color: COLORS.arrowGray },
      line: { color: COLORS.arrowGray },
    });
  }
}

addFlowBlock(0, "翻译", "解析 HDL，生成中间表示", COLORS.flow.t);
addFlowBlock(1, "逻辑优化", "简化逻辑，提高效率", COLORS.flow.opt);
addFlowBlock(2, "工艺映射", "映射到标准单元库", COLORS.flow.map);
addFlowBlock(3, "映射后优化", "优化时序和面积", COLORS.flow.post);
addFlowBlock(4, "输出：优化后的网表", "", COLORS.flow.out);

// Right title
slide.addText("优化目标", {
  x: xR,
  y: 1.0,
  w: wR,
  h: 0.4,
  fontFace: "Microsoft YaHei",
  fontSize: 24,
  bold: true,
  color: COLORS.titleBlue,
  align: "center",
});

// Triangles
const centerX = xR + wR / 2;
const topY = 2.0;
const bottomY = 3.8;
const r = 0.55;

const circles = {
  perf: { x: centerX - r, y: topY, color: COLORS.target.perf, label: "性能", sub: "Performance" },
  power: { x: centerX - 1.3, y: bottomY, color: COLORS.target.power, label: "功耗", sub: "Power" },
  area: { x: centerX + 0.2, y: bottomY, color: COLORS.target.area, label: "面积", sub: "Area" },
};

function addCircle(c) {
  slide.addShape(pptx.ShapeType.ellipse, {
    x: c.x,
    y: c.y,
    w: r * 2,
    h: r * 2,
    fill: { color: "FFFFFF" },
    line: { color: c.color, width: 2 },
  });
  slide.addText(c.label, {
    x: c.x,
    y: c.y + 0.15,
    w: r * 2,
    h: 0.3,
    fontFace: "Microsoft YaHei",
    fontSize: 14,
    color: c.color,
    align: "center",
  });
  slide.addText(c.sub, {
    x: c.x,
    y: c.y + 0.42,
    w: r * 2,
    h: 0.2,
    fontFace: "Microsoft YaHei",
    fontSize: 10,
    color: c.color,
    align: "center",
  });
}

addCircle(circles.perf);
addCircle(circles.power);
addCircle(circles.area);

// connecting lines
slide.addShape(pptx.ShapeType.line, {
  x: centerX,
  y: topY + r * 2,
  w: -0.85,
  h: bottomY - topY - 0.2,
  line: { color: "D1D5DB", width: 2 },
});
slide.addShape(pptx.ShapeType.line, {
  x: centerX,
  y: topY + r * 2,
  w: 0.85,
  h: bottomY - topY - 0.2,
  line: { color: "D1D5DB", width: 2 },
});
slide.addShape(pptx.ShapeType.line, {
  x: centerX - 0.75,
  y: bottomY + r,
  w: 1.5,
  h: 0,
  line: { color: "D1D5DB", width: 2 },
});

slide.addText("相互制约\n协同优化", {
  x: xR + 0.6,
  y: 3.0,
  w: 1.8,
  h: 0.6,
  fontFace: "Microsoft YaHei",
  fontSize: 12,
  color: "666666",
  align: "center",
  valign: "mid",
});

pptx.writeFile({ fileName: "logic_synthesis_redesign.pptx" });
