/**
 * deck-kit.js - pptxgenjs 封装层：在代码层规避会导致文件损坏的 API 用法。
 *
 * 自动处理（对应 office.py guide slides 中的注意事项）：
 *   1. hex 颜色自动移除 `#`，命名色直接抛出带上下文的错误，避免生成损坏文件
 *   2. 8 位 hex 自动拆分为 color 与 opacity（透明度不再编码进色值）
 *   3. 所有 option 对象深拷贝后再交给库，避免跨调用复用时被原地修改
 *   4. slide 构建函数为 async 时立即抛出错误（compile.js 不使用 await）
 *
 * 用法：
 *   const { Deck, palette } = require("./deck-kit.js");
 *   const deck = new Deck({ layout: "LAYOUT_16x9", title: "季度回顾" });
 *   const theme = palette("2B2D42");           // 从品牌色派生五键，也可自造对象
 *   deck.slide(s => {
 *     s.text("标题", { x: .6, y: 1.8, w: 8.8, h: 1.2, fontSize: 44,
 *                      bold: true, color: theme.primary, fontFace: "Microsoft YaHei" });
 *     s.shape("rect", { x: .6, y: 3.9, w: 2.2, h: .08, fill: { color: theme.accent } });
 *   });
 *   deck.save("out.pptx");
 *
 * 库解析顺序：NODE_PATH，其次 <skill>/vendor/node_modules（skill 内置）。
 */
"use strict";
const path = require("path");

class DeckKitError extends Error {
  constructor(msg, ctx) { super(ctx ? `${msg}（${ctx}）` : msg); this.name = "DeckKitError"; }
}

function resolvePptxGen() {
  try { return require("pptxgenjs"); } catch (_) { /* fallthrough */ }
  try {
    return require(path.join(__dirname, "..", "vendor", "node_modules", "pptxgenjs"));
  } catch (_) {
    throw new DeckKitError(
      "pptxgenjs 不可用：内置 vendor 缺失或损坏。请运行 doctor.py 查看 vendor(node) 检查项，"
      + "重新安装本 skill，或在技能目录执行 npm install pptxgenjs");
  }
}

// ---------------------------------------------------------------- 颜色
function _hex6(v) {
  const s = String(v).trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{3}$/.test(s)) {
    return s.split("").map(c => c + c).join("").toUpperCase();
  }
  if (/^[0-9a-fA-F]{6}$/.test(s)) return s.toUpperCase();
  return null;
}

/** 归一化颜色；返回 {color, opacity?}。非法输入抛 DeckKitError。 */
function normalizeColor(v, ctx) {
  if (typeof v !== "string") {
    throw new DeckKitError(`颜色必须是字符串，收到 ${typeof v}`, ctx);
  }
  const s = v.trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{8}$/.test(s)) {          // 8 位 hex 解析为色值与透明度
    return { color: s.slice(0, 6).toUpperCase(),
             opacity: Math.round(parseInt(s.slice(6), 16) / 255 * 100) / 100 };
  }
  const hex = _hex6(s);
  if (!hex) {
    throw new DeckKitError(
      `"${v}" 不是合法 hex 颜色（如 2B2D42 / #2b2d42；命名色请先转 hex）`, ctx);
  }
  return { color: hex };
}

const COLOR_KEYS = new Set(["color", "chartColors", "lineColor", "borderColor",
  "dataLabelColor", "catAxisLabelColor", "valAxisLabelColor",
  "catAxisLineColor", "valAxisLineColor", "shadowColor", "glowColor"]);

function _sanitizeInPlace(obj, ctx) {
  if (Array.isArray(obj)) {
    obj.forEach((item, i) => _sanitizeInPlace(item, `${ctx}[${i}]`));
    return obj;
  }
  if (obj === null || typeof obj !== "object") return obj;
  for (const key of Object.keys(obj)) {
    const val = obj[key];
    const kctx = `${ctx}.${key}`;
    if (COLOR_KEYS.has(key)) {
      if (key === "chartColors" && Array.isArray(val)) {
        obj[key] = val.map(c => normalizeColor(c, kctx).color);
      } else if (typeof val === "string") {
        const nc = normalizeColor(val, kctx);
        obj[key] = nc.color;
        if (nc.opacity !== undefined && obj.opacity === undefined) {
          obj.opacity = nc.opacity;
        }
      } else if (val && typeof val === "object") {
        _sanitizeInPlace(val, kctx);
      }
    } else if ((key === "fill" || key === "line") && typeof val === "string") {
      obj[key] = { color: normalizeColor(val, kctx).color };  // 字符串简写转换为对象
    } else if (val && typeof val === "object") {
      _sanitizeInPlace(val, kctx);
    }
  }
  return obj;
}

function _clone(o) {
  if (o === undefined || o === null) return o;
  try { return structuredClone(o); } catch (_) { return JSON.parse(JSON.stringify(o)); }
}

// ---------------------------------------------------------------- 调色板（生成式）
function _hexToHsl(hex) {
  const n = parseInt(_hex6(hex), 16);
  const r = (n >> 16 & 255) / 255, g = (n >> 8 & 255) / 255, b = (n & 255) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0; const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = ((g - b) / d + (g < b ? 6 : 0));
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h /= 6;
  }
  return { h: h * 360, s, l };
}

function _hslToHex(h, s, l) {
  h = ((h % 360) + 360) % 360 / 360;
  const f = (p, q, t) => {
    if (t < 0) t += 1; if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  let r, g, b;
  if (s === 0) { r = g = b = l; }
  else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    r = f(p, q, h + 1 / 3); g = f(p, q, h); b = f(p, q, h - 1 / 3);
  }
  const to = x => Math.round(Math.min(1, Math.max(0, x)) * 255)
    .toString(16).padStart(2, "0");
  return (to(r) + to(g) + to(b)).toUpperCase();
}

const _clamp01 = x => Math.min(1, Math.max(0, x));

/** 从品牌色派生五键主题（primary/secondary/accent/light/bg），HSL 派生法。 */
function palette(brandHex) {
  const { h, s, l } = _hexToHsl(brandHex);
  return {
    primary: _hslToHex(h, s, _clamp01(l * 0.72)),
    secondary: _hslToHex(h, s * 0.9, _clamp01(l * 0.92)),
    accent: _hslToHex(h + 30, Math.min(1, s * 1.15 + 0.1), Math.max(0.45, 1 - l)),
    light: _hslToHex(h, s * 0.4, Math.min(1, l + (1 - l) * 0.75)),
    bg: _hslToHex(h, s * 0.1, Math.min(1, l + (1 - l) * 0.92)),
  };
}

// ---------------------------------------------------------------- Deck / Slide
// dataLabelPosition 合法值随图表类型变化（OOXML dLblPos 约束）：
// 不合法组合会产出 PowerPoint 提示修复的文件，必须在代码层拦截。
const DATALABEL_POS = {
  area:     ["ctr"],
  bar:      ["ctr", "inBase", "inEnd", "outEnd"],
  bar3d:    ["ctr", "inBase", "inEnd", "outEnd"],
  bubble:   ["ctr", "l", "r", "t", "b"],
  doughnut: ["bestFit", "ctr", "inEnd", "outEnd"],
  line:     ["ctr", "l", "r", "t", "b"],
  pie:      ["bestFit", "ctr", "inEnd", "outEnd"],
  radar:    ["ctr"],
  scatter:  ["ctr", "l", "r", "t", "b"],
};

class Slide {
  constructor(raw, deck) { this.raw = raw; this._deck = deck; }
  text(t, o) { this.raw.addText(t, this._deck._prep(o, "text")); return this; }
  shape(name, o) { this.raw.addShape(name, this._deck._prep(o, "shape")); return this; }
  image(o) { this.raw.addImage(this._deck._prep(o, "image")); return this; }
  table(rows, o) { this.raw.addTable(rows, this._deck._prep(o, "table")); return this; }
  chart(type, data, o) {
    const pos = o && o.dataLabelPosition;
    const allow = DATALABEL_POS[type];
    if (pos && allow && !allow.includes(pos)) {
      throw new DeckKitError(
        `图表 ${type} 不支持 dataLabelPosition "${pos}"`
        + `（合法值：${allow.join(" / ")}），`
        + "不合法组合会生成需要修复的文件");
    }
    this.raw.addChart(type, data, this._deck._prep(o, "chart"));
    return this;
  }
  notes(t) { this.raw.addNotes(t); return this; }
  get rawSlide() { return this.raw; }
}

class Deck {
  /**
   * opts: { layout, author, title, subject, company, theme }
   * theme 缺省时用 palette(brand) 或内置中性商务色。
   */
  constructor(opts = {}) {
    const PptxGen = resolvePptxGen();
    this.pres = new PptxGen();
    if (opts.layout) this.pres.layout = opts.layout;
    if (opts.author) this.pres.author = opts.author;
    if (opts.title) this.pres.title = opts.title;
    if (opts.subject) this.pres.subject = opts.subject;
    if (opts.company) this.pres.company = opts.company;
    if (opts.brand) this._theme = palette(opts.brand);
    else if (opts.theme) this._theme = _sanitizeInPlace(_clone(opts.theme), "theme");
    else this._theme = palette("2B2D42");
  }

  get theme() { return this._theme; }

  _prep(o, ctx) {
    if (o === undefined || o === null) return o;
    return _sanitizeInPlace(_clone(o), ctx || "opts");  // 深拷贝 = 工厂语义
  }

  /** 同步构建一页；async 构建函数立即抛错。 */
  slide(builder) {
    const s = new Slide(this.pres.addSlide(), this);
    const r = builder(s, this);
    if (r && typeof r.then === "function") {
      throw new DeckKitError("slide 构建函数必须为同步函数（不可使用 async/await），"
        + "compile.js 不会 await，异步页面会整页丢失");
    }
    return s;
  }

  async save(file) {
    if (typeof file !== "string" || !file.trim()) {
      throw new DeckKitError("save() 需要输出文件名");
    }
    return this.pres.writeFile({ fileName: file });
  }
}

module.exports = { Deck, Slide, palette, normalizeColor, DeckKitError };
