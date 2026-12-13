// Report deck: white pages, Pretendard, a coloured band, tabbed boxes,
// numbered pills and a dark "Summary" block. Every colour is a theme colour,
// so PowerPoint's Design > Variants > Colors recolours the whole deck.
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./apply-theme");

// Palettes. dk2 is the main colour (bands, headings, numbers, progress) and
// accent1 a shade brighter, used only for the phase in progress; lt2 fills boxes,
// accent2 draws borders, accent6 hairlines. createDeck({ palette }) picks one.
const PALETTES = {
  // Light blue after the reference workflow slide.
  softBlue: { dk2: "4A6BD1", accent1: "6E8AE6", lt2: "EEF2FC", accent2: "AEBDE8", accent6: "E1E7F6" },
  // Greyed blue, calmer than softBlue.
  slate: { dk2: "4F6F96", accent1: "6E8DB3", lt2: "EFF3F7", accent2: "AFC0D3", accent6: "E2E8EF" },
  // Blue-green.
  teal: { dk2: "2F8291", accent1: "4BA0AE", lt2: "EDF5F6", accent2: "A6CBD1", accent6: "DDEBED" },
  // Deep navy. The default.
  navy: { dk2: "012D6A", accent1: "1F4E94", lt2: "EEF2F8", accent2: "8A9BB8", accent6: "D9DEE7" },
  // Academic paper forest green — clean, restrained, pairs well with botanical/green diagrams.
  forest: { dk2: "1B4D3E", accent1: "2D6A4F", lt2: "EFF6F2", accent2: "8FB3A3", accent6: "D7E5DE" },
};

const BASE_COLORS = {
  dk1: "222222", // body text
  lt1: "FFFFFF", // page
  accent3: "6E6E6E", // muted text
  accent4: "262626", // summary block
  accent5: "C0392B", // "high" emphasis
  folHlink: "6E6E6E",
};

function paletteColors(name) {
  const p = PALETTES[name];
  if (!p) throw new Error(`unknown palette "${name}"; one of ${Object.keys(PALETTES).join(", ")}`);
  return Object.assign({}, BASE_COLORS, p, { hlink: p.dk2 });
}

const DEFAULT_THEME = {
  name: "Report",
  headFontFace: "Pretendard",
  bodyFontFace: "Pretendard",
  colors: paletteColors("navy"),
};

const W = 13.333;
const H = 7.5;
const MX = 0.6;
const CW = W - 2 * MX;
const HEAD = "+mj-lt";
const MARKS = ["①", "②", "③", "④", "⑤", "⑥"];

// Who is presenting. `npm run setup` writes presenter.json, which stays out of
// git; a field left empty is simply not shown.
const PRESENTER_FILE = path.join(__dirname, "presenter.json");
const PRESENTER_FIELDS = ["company", "department", "name", "position", "email", "phone"];

function loadPresenter() {
  try {
    return JSON.parse(fs.readFileSync(PRESENTER_FILE, "utf8"));
  } catch (err) {
    if (err.code === "ENOENT") return {};
    throw new Error(`${PRESENTER_FILE}: ${err.message}`);
  }
}

// "회사 · 부서" and "직책 이름" lines, or placeholders where nothing is set.
function presenterLines(p) {
  const join = (...parts) => parts.filter(Boolean).join(" · ");
  return {
    org: join(p.company, p.department) || "회사 · 부서",
    who: [p.position, p.name].filter(Boolean).join(" ") || "직책 이름",
    contact: join(p.email, p.phone),
  };
}

// usePresenterFile: false leaves presenter.json out, for decks that are
// committed (templates/) and so must keep placeholders.
// palette: a PALETTES name; theme.colors still overrides single slots.
function createDeck({ title, header, theme, palette = "navy", presenter, usePresenterFile = true } = {}) {
  const THEME = Object.assign({}, DEFAULT_THEME, { name: `Report ${palette}` }, theme, {
    colors: Object.assign({}, paletteColors(palette), theme && theme.colors),
  });
  const HEX = THEME.colors;
  const runningHeader = header || title || "";
  const who = presenterLines(Object.assign({}, usePresenterFile ? loadPresenter() : {}, presenter));

  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.title = title || "";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;
  const NAVY = C.text2;
  const TINT = C.background2;
  let section = null;
  let slideNo = 0;

  // Plain borderless text page number (no master <#> placeholder box in LibreOffice/PowerPoint).
  function addPageNum(slide) {
    text(slide, "page-num", String(slideNo), {
      x: W - 1.15, y: 6.92, w: 0.55, h: 0.24, fontSize: 10, color: C.accent3, align: "right", valign: "middle",
    });
  }

  // ---------- layouts ----------
  pres.defineSlideMaster({
    title: "COVER",
    background: { color: C.background1 },
    objects: [
      { rect: { x: 0, y: 6.95, w: W, h: 0.55, fill: { color: NAVY }, line: { type: "none" } } },
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.9, y: 0.73, w: 10.5, h: 1.6, fontFace: HEAD, fontSize: 40, lineSpacingMultiple: 1.1, bold: true, color: NAVY, valign: "top", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", align: "left", x: 0.9, y: 2.53, w: 10.5, h: 0.45, fontSize: 15, color: C.text1, valign: "top", margin: 0 }, text: "" } },
    ],
  });

  pres.defineSlideMaster({
    title: "CONTENTS",
    background: { color: C.background1 },
    objects: [
      { rect: { x: 0, y: 0, w: 0.45, h: H, fill: { color: NAVY }, line: { type: "none" } } },
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.9, y: 0.4, w: 5, h: 0.6, fontFace: HEAD, fontSize: 26, bold: true, color: NAVY, valign: "middle", margin: 0 }, text: "" } },
      { text: { text: runningHeader, options: { x: W - 6.6, y: 0.5, w: 6.0, h: 0.4, fontFace: HEAD, fontSize: 11, bold: true, color: NAVY, align: "right", margin: 0 } } },
    ],
  });

  pres.defineSlideMaster({
    title: "DIVIDER",
    background: { color: C.background1 },
    objects: [
      { rect: { x: 0.9, y: 0, w: 2.2, h: H, fill: { color: NAVY }, line: { type: "none" } } },
      { line: { x: 3.1, y: 3.95, w: W - 3.1, h: 0, line: { color: C.accent2, width: 0.75 } } },
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 3.6, y: 3.1, w: 8.5, h: 0.8, fontFace: HEAD, fontSize: 32, bold: true, color: NAVY, valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "num", type: "body", x: 0.9, y: 2.6, w: 2.2, h: 1.5, fontSize: 72, color: C.background1, align: "center", valign: "middle", margin: 0 }, text: "" } },
    ],
  });

  pres.defineSlideMaster({
    title: "CONTENT",
    background: { color: C.background1 },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { text: { text: runningHeader, options: { x: W - 6.6, y: 0.38, w: 6.0, h: 0.35, fontFace: HEAD, fontSize: 11, bold: true, color: NAVY, align: "right", margin: 0 } } },
      { rect: { x: 0, y: 7.28, w: W, h: 0.22, fill: { color: NAVY }, line: { type: "none" } } },
      { placeholder: { options: { name: "title", type: "title", align: "left", x: MX, y: 0.3, w: 8.5, h: 0.55, fontFace: HEAD, fontSize: 24, bold: true, color: C.text1, valign: "middle", margin: 0 }, text: "" } },
    ],
  });

  // Same frame as CONTENT with neither title nor running header: the slide
  // puts its own name where the header goes (the flow chart slide).
  pres.defineSlideMaster({
    title: "FEATURE",
    background: { color: C.background1 },
    objects: [
      { rect: { x: 0, y: 7.28, w: W, h: 0.22, fill: { color: NAVY }, line: { type: "none" } } },
    ],
  });

  pres.defineSlideMaster({
    title: "CLOSING",
    background: { color: NAVY },
    objects: [
      { rect: { x: 0.89, y: 1.6, w: 0.014, h: 1.5, fill: { color: C.background1 }, line: { type: "none" } } },
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 1.2, y: 1.6, w: 9, h: 1.0, fontFace: HEAD, fontSize: 48, bold: true, color: C.background1, valign: "top", margin: 0 }, text: "" } },
    ],
  });

  // ---------- primitives ----------

  // A vertical line from (x, y) down by h. Drawn as a level line turned 90
  // degrees: a zero-width line converts to a slanted "\\" in some tools. A
  // beginArrowType lands at the top, an endArrowType at the bottom.
  function vline(slide, name, x, y, h, line) {
    slide.addShape(pres.shapes.LINE, { objectName: name, x: x - h / 2, y: y + h / 2, w: h, h: 0, rotate: 90, line });
  }
  function text(slide, name, str, opts) {
    slide.addText(str, Object.assign({ objectName: name, isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top" }, opts));
  }

  function bullets(slide, name, items, opts) {
    slide.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1 } })),
      Object.assign({ objectName: name, isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top", paraSpaceAfter: 8 }, opts));
  }

  function startSection(name) {
    section = name;
    pres.addSection({ title: name });
  }

  // ---------- slides ----------
  // Presenter lines come from presenter.json unless given here. The date sits
  // bottom-right, on the same baseline as the name.
  function cover({ title, subtitle, date, org = who.org, name = who.who }) {
    startSection("표지");
    slideNo++;
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: section });
    // A little air between the two title lines.
    s.addText(title, { placeholder: "title", align: "left", lineSpacingMultiple: 1.1 });
    if (subtitle) s.addText(subtitle, { placeholder: "body", align: "left" });
    text(s, "presenter-org", org, { x: 0.9, y: 5.62, w: 8, h: 0.32, fontSize: 13, bold: true, valign: "bottom" });
    text(s, "presenter-name", name, { x: 0.9, y: 5.98, w: 8, h: 0.42, fontSize: 17, bold: true, valign: "bottom" });
    if (date) text(s, "date", date, { x: W - 0.9 - 3, y: 5.98, w: 3, h: 0.42, fontSize: 13, bold: true, align: "right", valign: "bottom" });
    return s;
  }

  // sections: [{ title, items: [] }], up to three columns
  function contents(sections, heading = "목차") {
    startSection(heading);
    slideNo++;
    const s = pres.addSlide({ masterName: "CONTENTS", sectionTitle: section });
    s.addText(heading, { placeholder: "title", align: "left" });
    const colW = 3.5;
    sections.forEach(({ title, items }, i) => {
      const x = 1.6 + i * (colW + 0.35);
      text(s, `toc-${i}-num`, String(i + 1).padStart(2, "0"), { x, y: 2.2, w: 0.9, h: 0.7, fontFace: HEAD, fontSize: 32, color: NAVY });
      vline(s, `toc-${i}-rule`, x + 0.95, 2.25, 2.9, { color: C.accent2, width: 0.75 });
      text(s, `toc-${i}-h`, title, { x: x + 1.15, y: 2.25, w: colW - 1.2, h: 0.45, fontFace: HEAD, fontSize: 18, bold: true, color: NAVY });
      bullets(s, `toc-${i}-list`, items, { x: x + 1.15, y: 2.85, w: colW - 1.2, h: 2.3, color: C.accent3, paraSpaceAfter: 6 });
    });
    return s;
  }

  // Starts a section; content slides after it belong to it.
  function divider(num, title, items = []) {
    startSection(`${num} ${title}`);
    slideNo++;
    const s = pres.addSlide({ masterName: "DIVIDER", sectionTitle: section });
    s.addText(num, { placeholder: "num" });
    s.addText(title, { placeholder: "title", align: "left" });
    if (items.length) bullets(s, "divider-items", items, { x: 3.8, y: 4.2, w: 6, h: 1.4, color: C.accent3, paraSpaceAfter: 4 });
    return s;
  }

  // `section` starts a new section without a divider slide.
  function content(title, { lead, section: name } = {}) {
    if (name) startSection(name);
    else if (!section) startSection("본문");
    slideNo++;
    const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
    s.addText(title, { placeholder: "title", align: "left" });
    if (lead) text(s, "lead", lead, { x: MX, y: 1.0, w: CW, h: 0.7, fontSize: 13.5, lineSpacingMultiple: 1.2 });
    addPageNum(s);
    return s;
  }

  function closing({ title = "감사합니다", subtitle, org = who.org, name = who.who, contact = who.contact } = {}) {
    startSection("마무리");
    slideNo++;
    const s = pres.addSlide({ masterName: "CLOSING", sectionTitle: section });
    s.addText(title, { placeholder: "title", align: "left" });
    if (subtitle) text(s, "close-sub", subtitle, { x: 1.2, y: 2.65, w: 9, h: 0.45, fontSize: 16, color: C.background2 });
    text(s, "close-org", org, { x: 1.2, y: 5.15, w: 8, h: 0.35, fontSize: 13, color: C.background2 });
    text(s, "close-name", name, { x: 1.2, y: 5.55, w: 8, h: 0.45, fontSize: 18, bold: true, color: C.background1 });
    if (contact) text(s, "close-contact", contact, { x: 1.2, y: 6.05, w: 8, h: 0.35, fontSize: 12, color: C.background2 });
    return s;
  }

  // ---------- components (positions in inches on a 13.33 x 7.5 page) ----------

  // "| label" heading inside a content area
  function barLabel(slide, name, label, x, y, w) {
    slide.addShape(pres.shapes.RECTANGLE, { objectName: name + "-bar", x: x - 0.014, y: y + 0.04, w: 0.028, h: 0.26, fill: { color: NAVY }, line: { type: "none" } });
    text(slide, name, label, { x: x + 0.12, y, w: w - 0.12, h: 0.34, fontSize: 15, bold: true, color: NAVY, valign: "middle" });
  }

  // Bordered box with a tab label on its top edge. opts.dark fills it navy.
  function tabBox(slide, name, x, y, w, h, label, opts = {}) {
    const fill = opts.dark ? NAVY : opts.plain ? C.background1 : TINT;
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      objectName: name, x, y, w, h, rectRadius: 0.05,
      fill: { color: fill }, line: { color: opts.dark ? NAVY : C.accent2, width: 0.75 },
    });
    if (label) {
      const lw = Math.max(1.3, label.length * 0.17 + 0.5);
      slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        objectName: name + "-tab", x: x + 0.2, y: y - 0.2, w: lw, h: 0.4, rectRadius: 0.04,
        fill: { color: C.background1 }, line: { color: NAVY, width: 0.75 },
      });
      text(slide, name + "-tabtext", label, { x: x + 0.2, y: y - 0.2, w: lw, h: 0.4, fontSize: 13, bold: true, color: NAVY, align: "center", valign: "middle" });
    }
  }

  // Big number in a tabbed box.
  function stat(slide, name, x, y, w, label, value, sub) {
    tabBox(slide, name, x, y, w, 1.6, label);
    text(slide, name + "-num", value, { x: x + 0.25, y: y + 0.2, w: w - 0.5, h: 0.8, fontFace: HEAD, fontSize: 36, bold: true, color: NAVY, align: "center", valign: "middle" });
    if (sub) text(slide, name + "-sub", sub, { x: x + 0.25, y: y + 1.03, w: w - 0.5, h: 0.4, fontSize: 12, color: C.accent3, align: "center" });
  }

  // Navy numbered circle on a pale pill; tag is a muted suffix.
  function pill(slide, name, n, x, y, w, str, tag) {
    const d = 0.56;
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: name + "-pill", x: x + d / 2, y: y + 0.05, w: w - d / 2, h: d - 0.1, rectRadius: 0.23, fill: { color: TINT }, line: { type: "none" } });
    slide.addShape(pres.shapes.OVAL, { objectName: name + "-num", x, y, w: d, h: d, fill: { color: NAVY }, line: { type: "none" } });
    text(slide, name + "-numtext", String(n).padStart(2, "0"), { x, y, w: d, h: d, fontFace: HEAD, fontSize: 16, color: C.background1, align: "center", valign: "middle" });
    const runs = [{ text: str, options: { fontSize: 14, color: C.text1 } }];
    if (tag) runs.push({ text: "   " + tag, options: { fontSize: 12, color: C.accent3 } });
    text(slide, name + "-text", runs, { x: x + d + 0.2, y, w: w - d - 0.35, h: d, valign: "middle" });
  }

  // Dark label block beside a light box; more than one item gets ①②③.
  function summary(slide, name, x, y, w, h, label, items) {
    const lw = 1.5;
    slide.addShape(pres.shapes.RECTANGLE, { objectName: name + "-label", x, y, w: lw, h, fill: { color: C.accent4 }, line: { type: "none" } });
    text(slide, name + "-labeltext", label, { x, y, w: lw, h, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" });
    slide.addShape(pres.shapes.RECTANGLE, { objectName: name + "-box", x: x + lw, y, w: w - lw, h, fill: { color: "F4F4F4" }, line: { color: C.accent4, width: 0.75 } });
    slide.addText(items.map((t, i) => ({ text: items.length > 1 ? `${MARKS[i]}  ${t}` : t, options: { breakLine: i < items.length - 1 } })), {
      objectName: name + "-items", isTextBox: true, x: x + lw + 0.3, y, w: w - lw - 0.5, h, fontSize: 14, color: C.text1, valign: "middle", paraSpaceAfter: 4, margin: 0,
    });
  }

  // "Figure 1. ..." / "Table 1. ..." -- small and light, under the thing.
  function caption(slide, name, str, x, y, w) {
    text(slide, name, str, { x, y, w, h: 0.28, fontSize: 10, color: C.accent3 });
  }

  function downArrow(slide, name, cx, y) {
    slide.addShape(pres.shapes.DOWN_ARROW, { objectName: name, x: cx - 0.45, y, w: 0.9, h: 0.38, fill: { color: "C9CED6" }, line: { type: "none" } });
  }

  function rightArrow(slide, name, cx, cy) {
    slide.addShape(pres.shapes.RIGHT_ARROW, { objectName: name, x: cx - 0.35, y: cy - 0.28, w: 0.7, h: 0.55, fill: { color: "C9CED6" }, line: { type: "none" } });
  }

  // Type sizes for a row of n phases: smaller as the columns narrow.
  function phaseSizes(n) {
    if (n <= 4) return { label: 11, title: 14, desc: 11 };
    if (n <= 6) return { label: 11, title: 13, desc: 10.5 };
    return { label: 10, title: 12, desc: 10 };
  }

  // Rough rendered width in inches: Hangul and other wide glyphs are about one
  // em, Latin about half. Good enough to decide whether a title needs two lines.
  function textWidth(str, pt) {
    let em = 0;
    for (const ch of str) em += ch.charCodeAt(0) > 0x2e80 ? 1 : ch === " " ? 0.3 : 0.56;
    return (em * pt) / 72;
  }

  // Horizontal phase timeline: "Phase n" label, a dot with a soft halo on one
  // line, the phase title and a short description, all centred per column.
  // phases: [{ label, title, desc }]; `current` (1-based) is the phase
  // in progress -- drawn a shade brighter, later phases grey, and the line in the
  // main colour up to it. Up to 8 phases; type shrinks past 4, a long title takes
  // two lines, and every description starts at the same height.
  function phaseFlow(slide, name, phases, { current = 1, x = MX, y = 2.87, w = CW } = {}) {
    const n = phases.length;
    if (n > 8) throw new Error(`phaseFlow: ${n} phases is too many for one row (8 at most); split them over two slides`);
    const colW = w / n;
    const size = phaseSizes(n);
    const cx = (i) => x + colW * (i + 0.5);
    const lineY = y + 0.62;
    const state = (i) => (i + 1 < current ? "done" : i + 1 === current ? "current" : "planned");

    const titleW = colW - 0.2;
    const titleLines = phases.some((p) => textWidth(p.title, size.title) > titleW - 0.05) ? 2 : 1;
    const titleH = (titleLines * size.title * 1.25) / 72 + 0.06;
    const titleY = lineY + 0.4;
    const descY = titleY + titleH + 0.14;

    slide.addShape(pres.shapes.LINE, { objectName: name + "-line", x: cx(0), y: lineY, w: cx(n - 1) - cx(0), h: 0, line: { color: C.accent2, width: 1.5 } });
    if (current > 1) {
      const end = cx(Math.min(current, n) - 1);
      slide.addShape(pres.shapes.LINE, { objectName: name + "-progress", x: cx(0), y: lineY, w: end - cx(0), h: 0, line: { color: NAVY, width: 2 } });
    }

    const circle = (id, c, d, fill) => slide.addShape(pres.shapes.OVAL, {
      objectName: id, x: c - d / 2, y: lineY - d / 2, w: d, h: d, fill, line: { type: "none" },
    });

    phases.forEach((p, i) => {
      const c = cx(i);
      const st = state(i);
      const id = `${name}-${i}`;
      const planned = st === "planned";
      const label = p.label || `Phase ${i + 1}`;

      text(slide, id + "-label", label, { x: c - colW / 2, y, w: colW, h: 0.32, fontSize: size.label, bold: true, color: planned ? C.accent3 : C.text1, align: "center", valign: "middle" });

      // Same circles for every phase; the one in progress is a shade brighter.
      const ink = st === "current" ? C.accent1 : NAVY;
      circle(id + "-halo", c, 0.34, planned ? { color: C.accent6 } : { color: ink, transparency: 60 });
      circle(id + "-dot", c, 0.22, { color: planned ? C.accent2 : ink });

      text(slide, id + "-title", p.title, { x: c - titleW / 2, y: titleY, w: titleW, h: titleH, fontSize: size.title, bold: true, color: planned ? C.accent3 : C.text1, align: "center", valign: "top" });
      if (p.desc) {
        text(slide, id + "-desc", p.desc, { x: c - colW / 2 + 0.12, y: descY, w: colW - 0.24, h: 6.6 - descY, fontSize: size.desc, color: C.accent3, align: "center", lineSpacingMultiple: 1.3 });
      }
    });
  }

  // ---------- phases: one overview slide, then detail slides per phase ----------
  let plan = null;
  let figure = 0;

  // The flow chart slide: `title` top-right where the running header goes
  // (placed exactly like it), the phase timeline centred below. Remembers the
  // phases for phaseDetail unless `remember: false` -- e.g. a translated copy
  // that the detail slides should not take their titles from.
  function phaseOverview(title, phases, { current = 1, remember = true } = {}) {
    if (remember || !plan) plan = { phases, current };
    startSection(title);
    slideNo++;
    const s = pres.addSlide({ masterName: "FEATURE", sectionTitle: section });
    text(s, "header", title, { x: W - 6.6, y: 0.38, w: 6.0, h: 0.35, fontFace: HEAD, fontSize: 11, bold: true, color: NAVY, align: "right", valign: "middle" });
    phaseFlow(s, "phases", phases, { current });
    addPageNum(s);
    return s;
  }

  // Width and height in pixels of a PNG, JPEG, or GIF (EXIF rotation is ignored).
  function imageSize(file) {
    const b = fs.readFileSync(file);
    if (b.readUInt32BE(0) === 0x89504e47) return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
    if (b.slice(0, 4).toString("ascii") === "GIF8") return { w: b.readUInt16LE(6), h: b.readUInt16LE(8) };
    if (b[0] === 0xff && b[1] === 0xd8) {
      for (let i = 2; i + 9 < b.length && b[i] === 0xff; i += 2 + b.readUInt16BE(i + 2)) {
        const m = b[i + 1];
        if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { w: b.readUInt16BE(i + 7), h: b.readUInt16BE(i + 5) };
      }
    }
    throw new Error(`${file}: only PNG, JPEG and GIF are supported`);
  }

  // A photo fitted inside the box, centred across and top-aligned (no frame:
  // what the photo does not fill stays page white), or a crossed placeholder
  // box when there is no path yet. A caption becomes "Figure n. caption" below the box.
  function photo(slide, name, x, y, w, h, { path: file, caption: cap } = {}) {
    // The caption sits right under the picture itself, not the box around it.
    let capX = x;
    let capY = y + h + 0.08;
    let capW = w;
    if (file) {
      const { w: pw, h: ph } = imageSize(file);
      const scale = Math.min(w / pw, h / ph);
      const iw = pw * scale;
      const ih = ph * scale;
      // Centred across, top-aligned: the picture starts level with the text
      // beside it, and any spare height ends up below it.
      slide.addImage({ objectName: name, path: file, x: x + (w - iw) / 2, y, w: iw, h: ih });
      capX = x + (w - iw) / 2;
      capY = y + ih + 0.08;
      capW = Math.max(iw, Math.min(w, 3));
    } else {
      slide.addShape(pres.shapes.RECTANGLE, { objectName: name + "-frame", x, y, w, h, fill: { color: "F4F5F7" }, line: { color: C.accent6, width: 1 } });
      slide.addShape(pres.shapes.LINE, { objectName: name + "-x1", x, y, w, h, line: { color: C.accent6, width: 1 } });
      slide.addShape(pres.shapes.LINE, { objectName: name + "-x2", x, y, w, h, flipV: true, line: { color: C.accent6, width: 1 } });
      text(slide, name + "-hint", "사진", { x: x + w / 2 - 0.6, y: y + h / 2 - 0.2, w: 1.2, h: 0.4, fontSize: 13, color: C.accent3, align: "center", valign: "middle", fill: { color: "F4F5F7" } });
    }
    if (cap) caption(slide, name + "-caption", `Figure ${++figure}. ${cap}`, capX, capY, capW);
  }

  // A slim arrow between pictures that read as steps, centred on (cx, cy):
  // one hairline with an open head. Drawn as a plain line -- no flips, which
  // some editors ignore.
  function flowArrow(slide, name, cx, cy, len = 0.36) {
    slide.addShape(pres.shapes.LINE, {
      objectName: name, x: cx - len / 2, y: cy, w: len, h: 0,
      line: { color: NAVY, width: 1.5, endArrowType: "arrow" },
    });
  }

  // One slide about phase `n` (1-based): a lead, then photos and labelled
  // bullet groups -- one or two photos on the left with the groups beside them,
  // or three photos in a row with the groups side by side underneath. Call it again for a second
  // slide on the same phase, with a `title` to tell them apart.
  //   photos:   [{ path, caption }]  -- one or two; a missing path draws a placeholder
  //   sections: [{ title, items: [] }]
  //   flow:     true puts a ">" between three photos, read as steps
  //   photos: [] leaves the left area (MX, 2.0, 7.1 x 4.2) empty for the
  //   caller -- e.g. a calendar.
  //   textOnly: true -- no photos at all; the groups sit side by side across
  //   the full width.
  function phaseDetail(n, { title, lead, photos = [{}], sections = [], flow = false, textOnly = false } = {}) {
    if (!plan) throw new Error("phaseDetail needs phaseOverview first");
    const p = plan.phases[n - 1];
    const name = `Phase ${n} ${p.title}`;
    if (section !== name) startSection(name);
    const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
    s.addText(title || p.title, { placeholder: "title", align: "left" });
    if (lead) text(s, "lead", lead, { x: MX, y: 1.0, w: CW, h: 0.55, fontSize: 13.5 });

    const size = 13;
    const listHeight = (items, w) => {
      const lines = items.reduce((k, item) => k + Math.max(1, Math.ceil(textWidth(item, size) / (w - 0.45))), 0);
      return (lines * size * 1.25 + items.length * 4) / 72 + 0.1;
    };
    const group = (sec, i, x, y, w) => {
      const h = listHeight(sec.items, w);
      barLabel(s, `sec-${i}`, sec.title, x, y, w);
      bullets(s, `sec-${i}-list`, sec.items, { x: x + 0.12, y: y + 0.45, w: w - 0.12, h, fontSize: size, paraSpaceAfter: 4 });
      return 0.45 + h;
    };
    const gap = 0.25;

    if (textOnly) {
      const colW = (CW - 0.5 * (sections.length - 1)) / Math.max(1, sections.length);
      sections.forEach((sec, i) => group(sec, i, MX + i * (colW + 0.5), 2.0, colW));
      return s;
    }

    // Three photos: a row across the full width, the groups side by side below.
    // With `flow`, wider gaps hold a ">" between them, level with the pictures.
    // Without sections the row is a little narrower and sits in the middle of
    // the page, photos only.
    if (photos.length >= 3) {
      const shown = photos.slice(0, 3);
      const alone = sections.length === 0;
      const rowGap = flow ? 0.6 : gap;
      const rowW = alone ? CW - 0.8 : CW;
      const each = (rowW - rowGap * 2) / 3;
      const first = shown[0].path && imageSize(shown[0].path);
      const boxH = first ? (each * first.h) / first.w : 2.9;
      const x0 = MX + (CW - rowW) / 2;
      const top = alone ? 1.6 + (6.75 - 1.6 - boxH - 0.35) / 2 : 1.7;
      shown.forEach((ph, i) => photo(s, `photo-${i}`, x0 + i * (each + rowGap), top, each, boxH, ph));
      if (flow) {
        for (let i = 0; i < 2; i++) {
          const gx = x0 + (i + 1) * each + i * rowGap;
          flowArrow(s, `flow-${i}`, gx + rowGap / 2, top + boxH / 2);
        }
      }
      const colW = (CW - 0.5 * (sections.length - 1)) / Math.max(1, sections.length);
      sections.forEach((sec, i) => group(sec, i, MX + i * (colW + 0.5), 5.0, colW));
      return s;
    }

    // One or two photos on the left, groups stacked on the right -- each as
    // tall as its (wrapped) items, so a second group (e.g. the same items in
    // English) sits right under the first.
    const top = 2.0;
    const picW = 7.1;
    const picH = 4.2;
    if (photos.length) {
      const each = (picW - gap * (photos.length - 1)) / photos.length;
      photos.forEach((ph, i) => photo(s, `photo-${i}`, MX + i * (each + gap), top, each, picH, ph));
    }

    const rx = MX + picW + 0.45;
    const rw = W - MX - rx;
    let y = top;
    sections.forEach((sec, i) => { y += group(sec, i, rx, y, rw) + 0.35; });
    return s;
  }

  // A month on a white outlined card (no shadow), weeks starting on Sunday: a big month name,
  // weekday initials, centred day numbers with no grid (the tail of the
  // previous month in light grey). `marks` lay a soft rounded bar under a run
  // of days inside one week, colour those dates and write a note under them:
  //   [{ from: 19, to: 23, label: "카메라 · 그리퍼 입고 예정" }]
  // Marks use the emphasis colour (accent5).
  function calendar(slide, name, year, month, x, y, w, h, { marks = [] } = {}) {
    const days = new Date(year, month, 0).getDate();
    const prevDays = new Date(year, month - 1, 0).getDate();
    const lead0 = new Date(year, month - 1, 1).getDay();
    const rows = Math.ceil((lead0 + days) / 7);
    const pad = 0.3;
    const headH = 0.7;
    const dowH = 0.34;
    const gx = x + pad;
    const gw = w - pad * 2;
    const cellW = gw / 7;
    const gridY = y + pad * 0.6 + headH + dowH;
    const cellH = (y + h - pad * 0.6 - gridY) / rows;
    const marked = (d) => marks.find((m) => d >= m.from && d <= m.to);
    const at = (k) => ({ cx: gx + (k % 7) * cellW, cy: gridY + Math.floor(k / 7) * cellH, col: k % 7 });

    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      objectName: name + "-card", x, y, w, h, rectRadius: 0.12,
      fill: { color: C.background1 }, line: { color: C.accent6, width: 0.75 },
    });
    text(slide, name + "-month", [
      { text: `${month}월`, options: { fontSize: 24, bold: true, color: NAVY } },
      { text: `   ${year}`, options: { fontSize: 13, color: C.accent3 } },
    ], { x: gx, y: y + pad * 0.6, w: gw, h: headH, valign: "middle" });

    ["일", "월", "화", "수", "목", "금", "토"].forEach((dn, i) => {
      text(slide, `${name}-dow-${i}`, dn, { x: gx + i * cellW, y: gridY - dowH, w: cellW, h: dowH, fontSize: 10.5, bold: true, color: i === 0 ? C.accent5 : C.accent3, align: "center", valign: "middle" });
    });

    const numH = 0.3;
    const barDrop = 0.05; // the bar sits a little below the numbers, like a highlighter
    marks.forEach((m, i) => {
      const a = at(lead0 + m.from - 1);
      const b = at(lead0 + m.to - 1);
      const bx = a.cx + 0.06;
      const bw = b.cx + cellW - a.cx - 0.12;
      slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        objectName: `${name}-mark-${i}`, x: bx, y: a.cy + 0.05 + barDrop, w: bw, h: numH, rectRadius: numH / 2,
        fill: { color: C.accent5, transparency: 85 }, line: { type: "none" },
      });
      if (m.label) {
        text(slide, `${name}-mark-${i}-label`, m.label, { x: bx, y: a.cy + 0.05 + numH + barDrop, w: bw, h: cellH - numH - 0.04 - barDrop, fontSize: 10.5, bold: true, color: C.accent5, align: "center", valign: "top" });
      }
    });

    for (let k = 0; k < rows * 7; k++) {
      const d = k - lead0 + 1;
      if (d > days) break;
      const { cx, cy, col } = at(k);
      const inMonth = d >= 1;
      const mk = inMonth && marked(d);
      text(slide, `${name}-d${k}`, String(inMonth ? d : prevDays + d), {
        x: cx, y: cy + 0.05, w: cellW, h: numH, fontSize: 12, bold: Boolean(mk), align: "center", valign: "middle",
        color: !inMonth ? C.accent6 : mk ? C.accent5 : col === 0 ? C.accent5 : C.text1,
      });
    }
  }

  // A box with its text inside the same shape, centred both ways. Safer than a
  // text box laid over a shape: editors that add their own line spacing push
  // an overlaid text box down and out of the shape, but always centre text
  // that belongs to the shape.
  function labelBox(slide, name, str, x, y, w, h, { shape = "roundRect", fill = C.background1, line = { color: NAVY, width: 0.75 }, radius = 0.05, ...textOpts } = {}) {
    const kind = shape === "rect" ? pres.shapes.RECTANGLE : shape === "ellipse" ? pres.shapes.OVAL : pres.shapes.ROUNDED_RECTANGLE;
    slide.addText(str, Object.assign({
      objectName: name, shape: kind, x, y, w, h, rectRadius: shape === "roundRect" ? radius : undefined,
      fill: fill ? { color: fill } : { type: "none" }, line: line || { type: "none" },
      // pptxgenjs reads a margin array as [left, right, bottom, top] (points).
      // 8 pt at the bottom lifts the text: editors that set Korean with a
      // taller line than PowerPoint otherwise show it low in the box.
      margin: [0, 0, 8, 0], fontSize: 12, color: C.text1, align: "center", valign: "middle",
    }, textOpts));
  }

  // An embedded video. `cover` is a PNG shown before it plays (the tool stores
  // the poster as PNG, so it must be one); a caption sits under it.
  function video(slide, name, file, x, y, w, h, { cover, caption: cap } = {}) {
    const poster = cover ? "data:image/png;base64," + fs.readFileSync(cover).toString("base64") : undefined;
    slide.addMedia({ objectName: name, type: "video", path: file, x, y, w, h, cover: poster });
    if (cap) caption(slide, name + "-caption", cap, x, y + h + 0.08, w);
  }

  // A UML sequence diagram, one or more panels side by side inside a light
  // "loop" frame (loopLabel null drops the frame). Each panel:
  //   { title, lanes: ["로봇", ...], events: [[from, to, label, kind]], while: { rows: [a, b], label } }
  // kind "act" is a lifeline's own action (an outlined box on it), "call" a
  // solid navy arrow, "reply" a dashed grey one; from/to index the panel's
  // lanes. Panels get width in proportion to their lanes, and a slim arrow
  // joins one panel to the next. Leftward arrows put the head at the line's
  // start (no flips) and lifelines are rotated level lines (no zero widths),
  // so the diagram survives editors that mishandle either.
  function sequenceDiagram(slide, name, panels, { loopLabel = "loop", top = 1.6, bottom = 6.8 } = {}) {
    if (loopLabel) {
      slide.addShape(pres.shapes.RECTANGLE, { objectName: name + "-loop", x: MX, y: top, w: CW, h: bottom - top, fill: { type: "none" }, line: { color: C.accent6, width: 1 } });
      labelBox(slide, name + "-loop-tab", loopLabel, MX, top, Math.max(0.7, loopLabel.length * 0.09 + 0.3), 0.26, { shape: "rect", fill: C.background1, line: { color: C.accent2, width: 0.75 }, fontSize: 10, bold: true, color: NAVY });
    }
    const titleY = top + 0.36;
    const headY = top + 0.76;
    const headH = 0.32;
    const rowsTop = headY + headH + 0.18;
    const rowsBottom = bottom - 0.18;
    const gapX = 0.45;
    const inner = CW - 0.5 - gapX * (panels.length - 1);
    const weight = panels.map((p) => p.lanes.length + 1);
    const total = weight.reduce((a, b) => a + b, 0);
    let px = MX + 0.25;

    panels.forEach((panel, pi) => {
      const key = `${name}-${pi}`;
      const pw = (inner * weight[pi]) / total;
      const n = panel.lanes.length;
      const laneX = panel.lanes.map((_, i) => (n === 1 ? px + pw / 2 : px + 1.1 + (i * (pw - 2.2)) / (n - 1)));
      if (panel.title) text(slide, `${key}-title`, panel.title, { x: px, y: titleY, w: pw, h: 0.3, fontSize: 13, bold: true, color: NAVY, valign: "middle" });
      panel.lanes.forEach((lane, i) => {
        labelBox(slide, `${key}-lane-${i}`, lane, laneX[i] - 0.8, headY, 1.6, headH, { fill: NAVY, line: null, radius: 0.16, fontSize: 11, bold: true, color: C.background1 });
        vline(slide, `${key}-life-${i}`, laneX[i], headY + headH, rowsBottom - headY - headH, { color: C.accent2, width: 0.75, dashType: "dash" });
      });

      const wr = panel.while && panel.while.rows;
      const pad = wr ? 0.34 : 0;
      const rowH = (rowsBottom - rowsTop - 2 * pad) / panel.events.length;
      const rowY = (i) => rowsTop + i * rowH + rowH / 2 + (wr && i >= wr[0] ? pad : 0) + (wr && i > wr[1] ? pad : 0);

      if (wr) {
        const lastLane = Math.max(...panel.events.slice(wr[0], wr[1] + 1).flatMap(([f, t]) => [f, t]));
        const wx = px + 0.05;
        const wy = rowY(wr[0]) - rowH / 2 - pad + 0.02;
        const ww = laneX[lastLane] + 1.05 - wx;
        const wh = rowY(wr[1]) + rowH / 2 + 0.04 - wy;
        const label = panel.while.label || "while";
        slide.addShape(pres.shapes.RECTANGLE, { objectName: `${key}-while`, x: wx, y: wy, w: ww, h: wh, fill: { type: "none" }, line: { color: C.accent2, width: 0.75, dashType: "dash" } });
        labelBox(slide, `${key}-while-tab`, label, wx, wy, Math.max(0.9, label.length * 0.075 + 0.3), 0.27, { shape: "rect", fill: C.background1, line: { color: C.accent2, width: 0.75 }, fontSize: 9, bold: true, color: NAVY, margin: [0, 0, 9, 0] });
      }

      panel.events.forEach(([from, to, label, kind], i) => {
        const y = rowY(i);
        if (kind === "act") {
          const w = 2.05;
          labelBox(slide, `${key}-ev-${i}`, label, laneX[from] - w / 2, y - 0.16, w, 0.32, { fill: C.background1, line: { color: C.accent2, width: 0.75 }, radius: 0.07, fontSize: 10.5 });
          return;
        }
        const left = Math.min(laneX[from], laneX[to]);
        const w = Math.abs(laneX[to] - laneX[from]);
        const reply = kind === "reply";
        const head = laneX[to] > laneX[from] ? { endArrowType: "triangle" } : { beginArrowType: "triangle" };
        const look = reply ? { color: C.accent3, width: 1, dashType: "dash" } : { color: NAVY, width: 1.25 };
        slide.addShape(pres.shapes.LINE, { objectName: `${key}-ev-${i}`, x: left, y: y + 0.08, w, h: 0, line: Object.assign(look, head) });
        // over more than one lane the label keeps to the last stretch, clear of the lifelines it crosses
        const far = Math.max(from, to);
        const span = Math.abs(to - from) > 1 ? { x: laneX[far - 1], w: laneX[far] - laneX[far - 1] } : { x: left, w };
        text(slide, `${key}-ev-${i}-text`, label, { x: span.x - 0.3, y: y - 0.17, w: span.w + 0.6, h: 0.22, fontSize: 10.5, color: reply ? C.accent3 : C.text1, align: "center", valign: "bottom" });
      });

      if (pi < panels.length - 1) flowArrow(slide, `${key}-next`, px + pw + gapX / 2, (rowsTop + rowsBottom) / 2, 0.3);
      px += pw + gapX;
    });
  }

  // A system figure: labelled panels, boxes with a title and a small note, and
  // right-angled arrows with circled step numbers. Every position is in inches
  // from (x, y), so the caller lays it out.
  //   style:  "board" (the usual one) -- a draw.io board on white: square
  //           panels with a bold black title at the top left, white boxes with
  //           thin dark lines, thin dark arrows. "dark" (or dark: true) is the
  //           same board on a near-black canvas with a faint grid; "paper" (the
  //           default, kept for older decks) uses the deck's theme colours and
  //           rounded boxes. canvas: true/false forces the canvas on or off.
  //   groups: [{ id, label, x, y, w, h, tone, accent, icon, corner, note }]
  //           tone "tint" (pale fill), "plain" (white), "sub" (a nested panel:
  //           thinner grey line, smaller title), "dashed" (a boundary), "grey".
  //           accent: a hex colour for the border, the title and a pale fill of
  //           it. size: the title's point size. icon: PNG path(s) drawn before the title; corner: PNG path(s)
  //           in the top right corner; note: small grey text right of the title
  //           row. A missing image file is skipped.
  //   nodes:  [{ id, title, sub, x, y, w, h, strong, accent, dashed, icon }]
  //           strong: navy border; accent: a hex border with a pale fill;
  //           icon: a PNG on the left of the box. Also { items: [...] } -- a
  //           titled list box (title strip, items under it) -- and
  //           { shape: "cylinder" } for storage.
  //   edges:  [{ from, to, label, step, dashed, both, color, below, fromSide, toSide, fromAt, toAt, mid, via, at, pos }]
  //           from / to name a node or a group id (an arrow that stops on a
  //           panel border). sides are "left" "right" "top" "bottom" (picked
  //           from the layout when left out); `mid` moves the bend of a
  //           three-part route; `via` lists the corners [[x, y], ...] itself;
  //           `at` picks the segment that carries the label (default the
  //           longest), `pos` how far along it the label sits (0 to 1, default
  //           0.5) and `below` puts it under the line.
  //   legend: true (or { solid, dashed, step, x, y }) draws a one-line key
  //           under the figure, or at (x, y) when given.
  // Lines are drawn level and as rotated level lines (no zero widths, no
  // flips), each segment its own shape, so editors keep them where they are.
  function archDiagram(slide, name, { x: ox = MX, y: oy = 2.0, groups = [], nodes = [], edges = [], legend = false, style, dark = false, canvas } = {}) {
    const look = style || (dark ? "dark" : "paper");
    dark = look === "dark";
    const board = look !== "paper";
    const box = {};
    const P = (px, py) => ({ x: ox + px, y: oy + py });
    const K = dark
      ? { ink: "F2F2F2", muted: "A6A6A6", node: "141414", nodeLine: { color: "E6E6E6", width: 0.75 }, strongLine: { color: "FFFFFF", width: 1.5 },
          group: { tint: "1A1A1A", plain: "121212", grey: "1E1E1E", dashed: "121212", sub: "161616" }, groupLine: { color: "D0D0D0", width: 1 }, subLine: { color: "8C8C8C", width: 0.75 }, dashLine: { color: "D0D0D0", width: 1, dashType: "dash" },
          title: "FFFFFF", edge: "E6E6E6", edgeDash: "9A9A9A", badge: "FFFFFF", badgeInk: "111111", strip: "222222", base: "141414" }
      : board
      ? { ink: "1A1A1A", muted: "6B7280", node: "FFFFFF", nodeLine: { color: "6B7280", width: 0.5 }, strongLine: { color: NAVY, width: 1 },
          group: { tint: "F6F7F9", plain: "FFFFFF", grey: "EFF1F4", dashed: "FFFFFF", sub: "FFFFFF" }, groupLine: { color: "B4BAC4", width: 0.75 }, subLine: { color: "C9CED6", width: 0.75 }, dashLine: { color: "9AA1AB", width: 0.75, dashType: "dash" },
          title: "111111", edge: "333333", edgeDash: "8A8A8A", badge: NAVY, badgeInk: C.background1, strip: "F1F2F4", base: "FFFFFF" }
      : { ink: C.text1, muted: C.accent3, node: C.background1, nodeLine: { color: C.accent2, width: 0.75 }, strongLine: { color: NAVY, width: 1.25 },
          group: { tint: TINT, plain: C.background1, grey: "F4F5F7", dashed: C.background1, sub: C.background1 }, groupLine: { color: C.accent2, width: 0.75 }, subLine: { color: C.accent2, width: 0.75 }, dashLine: { color: NAVY, width: 1, dashType: "dash" },
          title: NAVY, edge: NAVY, edgeDash: C.accent3, badge: NAVY, badgeInk: C.background1, strip: TINT, base: "FFFFFF" };
    // a pale wash of an accent colour over the board's own background
    const wash = (hex, amount = 0.08) => [0, 2, 4].map((i) => {
      const a = parseInt(hex.slice(i, i + 2), 16), b = parseInt(K.base.slice(i, i + 2), 16);
      return Math.round(b + (a - b) * amount).toString(16).padStart(2, "0");
    }).join("").toUpperCase();
    // PNG marks (logos): drawn `h` high at their own proportions; a file that is not there is left out
    const icons = (key, files, x, y, h, fromRight = false) => {
      let used = 0;
      [].concat(files || []).forEach((file, i) => {
        if (!fs.existsSync(file)) return;
        const { w: pw, h: ph } = imageSize(file);
        const iw = (h * pw) / ph;
        slide.addImage({ objectName: `${key}-${i}`, path: file, x: fromRight ? x - used - iw : x + used, y, w: iw, h });
        used += iw + 0.07;
      });
      return used;
    };

    if (canvas ?? dark) {
      const xs = [...groups, ...nodes].flatMap((b) => [b.x, b.x + b.w]);
      const ys = [...groups, ...nodes].flatMap((b) => [b.y, b.y + b.h]);
      const pad = 0.2;
      const cx = ox + Math.min(...xs) - pad, cy = oy + Math.min(...ys) - pad;
      const cw = Math.max(...xs) - Math.min(...xs) + 2 * pad, ch = Math.max(...ys) - Math.min(...ys) + 2 * pad + (legend ? 0.36 : 0);
      slide.addShape(pres.shapes.RECTANGLE, { objectName: `${name}-canvas`, x: cx, y: cy, w: cw, h: ch, fill: { color: dark ? "161616" : "FAFBFC" }, line: { type: "none" } });
      const step = 0.25;
      for (let gx = step, k = 1; gx < cw - 0.01; gx += step, k++) vline(slide, `${name}-grid-v${k}`, cx + gx, cy, ch, { color: dark ? (k % 4 ? "222222" : "2C2C2C") : "EEF0F3", width: 0.5 });
      for (let gy = step, k = 1; gy < ch - 0.01; gy += step, k++) slide.addShape(pres.shapes.LINE, { objectName: `${name}-grid-h${k}`, x: cx, y: cy + gy, w: cw, h: 0, line: { color: dark ? (k % 4 ? "222222" : "2C2C2C") : "EEF0F3", width: 0.5 } });
    }

    groups.forEach((g, i) => {
      const tone = g.tone || "tint";
      const sub = tone === "sub";
      const key = `${name}-group-${i}`;
      const gx = ox + g.x, gy = oy + g.y;
      let line = tone === "dashed" ? K.dashLine : sub ? K.subLine : K.groupLine;
      let fill = K.group[tone] || K.group.plain;
      if (g.accent) { line = Object.assign({}, line, { color: g.accent, width: board ? 0.75 : 1.25 }); fill = wash(g.accent, dark ? 0.16 : 0.07); }
      slide.addShape(board ? pres.shapes.RECTANGLE : pres.shapes.ROUNDED_RECTANGLE, { objectName: key, x: gx, y: gy, w: g.w, h: g.h, rectRadius: board ? undefined : 0.06, fill: { color: fill }, line });
      if (g.id) box[g.id] = { x: gx, y: gy, w: g.w, h: g.h };
      const size = g.size || (board ? (sub ? 10.5 : 12) : 10.5);
      const small = size < 12;
      const th = 0.26;
      const ty = gy + (small ? 0.05 : 0.08);
      const ih = small ? 0.2 : 0.24;
      const left = icons(`${key}-icon`, g.icon, gx + 0.12, ty + (th - ih) / 2, ih);
      const right = icons(`${key}-corner`, g.corner, gx + g.w - 0.12, ty + (th - ih) / 2, ih, true);
      if (g.label) text(slide, `${key}-label`, g.label, { x: gx + 0.12 + left, y: ty, w: g.w - 0.24 - left - right, h: th, fontSize: size, bold: true, color: g.accent || K.title, valign: "middle", align: g.center ? "center" : "left" });
      if (g.note) {
        const nw = textWidth(g.note, 8.5) + 0.1;
        text(slide, `${key}-note`, g.note, { x: gx + g.w - 0.12 - right - nw, y: ty, w: nw, h: th, fontSize: 8.5, color: K.muted, valign: "middle", align: "right" });
      }
    });

    nodes.forEach((n) => { box[n.id] = { x: ox + n.x, y: oy + n.y, w: n.w, h: n.h }; });

    const anchor = (b, side, at = 0.5) =>
      side === "left" ? { x: b.x, y: b.y + b.h * at } : side === "right" ? { x: b.x + b.w, y: b.y + b.h * at }
        : side === "top" ? { x: b.x + b.w * at, y: b.y } : { x: b.x + b.w * at, y: b.y + b.h };
    const level = (side) => side === "left" || side === "right";

    function route(e) {
      const a = box[e.from], b = box[e.to];
      if (!a || !b) throw new Error(`archDiagram: no node "${!a ? e.from : e.to}"`);
      let fs = e.fromSide, ts = e.toSide;
      if (!fs || !ts) {
        if (b.x >= a.x + a.w) { fs = fs || "right"; ts = ts || "left"; }
        else if (a.x >= b.x + b.w) { fs = fs || "left"; ts = ts || "right"; }
        else if (b.y >= a.y + a.h) { fs = fs || "bottom"; ts = ts || "top"; }
        else { fs = fs || "top"; ts = ts || "bottom"; }
      }
      let p0 = anchor(a, fs, e.fromAt), p1 = anchor(b, ts, e.toAt);
      if (e.via) return [p0, ...e.via.map(([vx, vy]) => P(vx, vy)), p1];
      // facing level sides that overlap vertically: one straight line at the shared height
      if (level(fs) && level(ts) && e.fromAt === undefined && e.toAt === undefined) {
        const top = Math.max(a.y, b.y), bottom = Math.min(a.y + a.h, b.y + b.h);
        if (bottom - top > 0.1) { const yy = (top + bottom) / 2; p0 = { x: p0.x, y: yy }; p1 = { x: p1.x, y: yy }; }
      }
      if (Math.abs(p0.y - p1.y) < 0.01 || Math.abs(p0.x - p1.x) < 0.01) return [p0, p1];
      if (level(fs) && level(ts)) { const mx = e.mid !== undefined ? ox + e.mid : (p0.x + p1.x) / 2; return [p0, { x: mx, y: p0.y }, { x: mx, y: p1.y }, p1]; }
      if (!level(fs) && !level(ts)) { const my = e.mid !== undefined ? oy + e.mid : (p0.y + p1.y) / 2; return [p0, { x: p0.x, y: my }, { x: p1.x, y: my }, p1]; }
      return level(fs) ? [p0, { x: p1.x, y: p0.y }, p1] : [p0, { x: p0.x, y: p1.y }, p1];
    }

    function segment(key, a, b, look, headStart, headEnd) {
      const l = Object.assign({}, look);
      if (Math.abs(a.y - b.y) < 0.01) {
        const forward = b.x > a.x;
        if (headEnd) l[forward ? "endArrowType" : "beginArrowType"] = "triangle";
        if (headStart) l[forward ? "beginArrowType" : "endArrowType"] = "triangle";
        slide.addShape(pres.shapes.LINE, { objectName: key, x: Math.min(a.x, b.x), y: a.y, w: Math.abs(b.x - a.x), h: 0, line: l });
      } else {
        const down = b.y > a.y;
        if (headEnd) l[down ? "endArrowType" : "beginArrowType"] = "triangle";
        if (headStart) l[down ? "beginArrowType" : "endArrowType"] = "triangle";
        vline(slide, key, a.x, Math.min(a.y, b.y), Math.abs(b.y - a.y), l);
      }
    }

    const marks = [];
    edges.forEach((e, i) => {
      const key = `${name}-edge-${i}`;
      const pts = route(e);
      const look = e.dashed ? { color: e.color || K.edgeDash, width: 1, dashType: "dash" } : { color: e.color || K.edge, width: 1 };
      for (let k = 0; k < pts.length - 1; k++) segment(`${key}-${k}`, pts[k], pts[k + 1], look, e.both && k === 0, k === pts.length - 2);
      if (!e.label && !e.step) return;
      let si = e.at;
      if (si === undefined) {
        let best = -1;
        for (let k = 0; k < pts.length - 1; k++) {
          const len = Math.abs(pts[k + 1].x - pts[k].x) + Math.abs(pts[k + 1].y - pts[k].y);
          if (len > best) { best = len; si = k; }
        }
      }
      marks.push({ key, e, a: pts[si], b: pts[si + 1] });
    });

    nodes.forEach((n) => {
      const b = box[n.id];
      let line = n.strong ? K.strongLine : K.nodeLine;
      let fill = K.node;
      if (n.accent) { line = { color: n.accent, width: board ? 0.75 : 1.25 }; fill = wash(n.accent, dark ? 0.16 : 0.07); }
      if (n.dashed) line = Object.assign({}, line, { color: n.accent || K.edgeDash, dashType: "dash" });
      const key = `${name}-node-${n.id}`;
      if (n.items) {
        // a titled list box: the title in a strip on top, the items under it
        const hh = 0.28;
        slide.addShape(pres.shapes.RECTANGLE, { objectName: key, x: b.x, y: b.y, w: b.w, h: b.h, fill: { color: fill }, line });
        slide.addShape(pres.shapes.RECTANGLE, { objectName: `${key}-strip`, x: b.x, y: b.y, w: b.w, h: hh, fill: { color: n.accent ? wash(n.accent, dark ? 0.3 : 0.16) : K.strip }, line });
        const iw = icons(`${key}-icon`, n.icon, b.x + 0.08, b.y + 0.05, hh - 0.1);
        text(slide, `${key}-title`, n.title, { x: b.x + iw, y: b.y, w: b.w - 2 * iw, h: hh, fontSize: n.size || 10.5, bold: true, color: K.ink, align: "center", valign: "middle" });
        slide.addText(n.items.map((t, i) => ({ text: t, options: { breakLine: i < n.items.length - 1 } })), {
          objectName: `${key}-items`, isTextBox: true, x: b.x + 0.05, y: b.y + hh + 0.05, w: b.w - 0.1, h: b.h - hh - 0.1, margin: 0,
          fontSize: n.itemSize || (dark ? 9.5 : 9), bold: dark, color: dark ? K.ink : "3A3F47", align: n.align || "center", valign: "middle", lineSpacingMultiple: dark ? 1.05 : 1.22,
        });
        return;
      }
      const runs = [{ text: n.title, options: { bold: true, fontSize: n.size || (board ? 10.5 : 11), color: K.ink, breakLine: !!n.sub } }];
      if (n.sub) runs.push({ text: n.sub, options: { fontSize: n.subSize || (board ? 8.5 : 9), color: K.muted } });
      if (n.shape === "cylinder") {
        // storage: a drum, its text in the body below the lid
        slide.addShape(pres.shapes.CAN, { objectName: key, x: b.x, y: b.y, w: b.w, h: b.h, fill: { color: fill }, line, adjustPoint: 0.18 });
        text(slide, `${key}-text`, runs, { x: b.x, y: b.y + b.h * 0.3, w: b.w, h: b.h * 0.62, align: "center", valign: "middle", lineSpacingMultiple: 0.95 });
        return;
      }
      // the mark sits on the left and the text is centred in what is left of the box
      const ih = Math.min(0.26, b.h - 0.2);
      const pad = n.icon ? 0.1 : 0;
      labelBox(slide, key, "", b.x, b.y, b.w, b.h, { shape: board ? "rect" : "roundRect", fill, line, radius: 0.08 });
      const iw = icons(`${key}-icon`, n.icon, b.x + pad, b.y + (b.h - ih) / 2, ih);
      const tx = b.x + (iw ? pad + iw - 0.03 : 0.04);
      text(slide, `${key}-text`, runs, { x: tx, y: b.y, w: b.x + b.w - 0.04 - tx, h: b.h - 0.02, align: "center", valign: "middle", lineSpacingMultiple: 0.95 });
    });

    // step badges and labels last, so nothing covers them
    const d = 0.2;
    marks.forEach(({ key, e, a, b }) => {
      const label = e.label || "";
      const lw = label ? textWidth(label, 8.5) + 0.1 : 0;
      const bw = e.step ? d + 0.05 : 0;
      const f = e.pos === undefined ? 0.5 : e.pos;
      const look = { fontSize: board ? 8.5 : 9, bold: dark, color: e.color || (e.dashed ? K.muted : K.ink), valign: "middle" };
      if (Math.abs(a.y - b.y) < 0.01) {
        const cx = a.x + (b.x - a.x) * f;
        let left = cx - (bw + lw) / 2;
        const top = e.below ? a.y + 0.04 : a.y - d - 0.04;
        // a panel's side running through the label: move the label to the wider clear side of it
        const lo = Math.min(a.x, b.x) + 0.04, hi = Math.max(a.x, b.x) - 0.04, span = bw + lw;
        groups.forEach((g) => {
          const gy0 = oy + g.y, gy1 = gy0 + g.h;
          if (top + d < gy0 || top > gy1) return;
          [ox + g.x, ox + g.x + g.w].forEach((bx) => {
            if (bx <= left - 0.04 || bx >= left + span + 0.04) return;
            const after = hi - (bx + 0.07), before = (bx - 0.07) - lo;
            if (after >= span && (after >= before || before < span)) left = bx + 0.07 + Math.max(0, (Math.min(after, span + 0.6) - span) / 2);
            else if (before >= span) left = bx - 0.07 - span - Math.max(0, (Math.min(before, span + 0.6) - span) / 2);
          });
        });
        if (e.step) badge(`${key}-step`, e.step, left, top);
        if (label) text(slide, `${key}-label`, label, Object.assign({ x: left + bw, y: top, w: lw, h: d }, look));
      } else {
        const cy = a.y + (b.y - a.y) * f;
        const left = e.below ? a.x - 0.09 - bw - lw : a.x + 0.09;
        if (e.step) badge(`${key}-step`, e.step, left, cy - d / 2);
        if (label) text(slide, `${key}-label`, label, Object.assign({ x: left + bw, y: cy - d / 2, w: lw, h: d }, look));
      }
    });
    function badge(key, n, bx, by) {
      // a plain circle and the number in its own box with an exact line height: every editor
      // then centres the digit the same way (text inside the shape drifts between editors)
      slide.addShape(pres.shapes.OVAL, { objectName: key, x: bx, y: by, w: d, h: d, fill: { color: K.badge }, line: { type: "none" } });
      text(slide, `${key}-n`, String(n), { x: bx - 0.05, y: by, w: d + 0.1, h: d, fontSize: String(n).length > 1 ? 7.5 : 8.5, bold: true, color: K.badgeInk, align: "center", valign: "middle", lineSpacing: 9, wrap: false });
    }

    if (legend) {
      const key = Object.assign({ solid: "명령 · 데이터", dashed: "보조 경로", step: "진행 순서" }, legend === true ? {} : legend);
      const bottom = Math.max(...groups.map((g) => oy + g.y + g.h), ...nodes.map((n) => oy + n.y + n.h));
      const ly = key.y !== undefined ? oy + key.y : bottom + 0.12;
      let lx = key.x !== undefined ? ox + key.x : ox;
      const entry = (id, str, draw) => {
        const w = textWidth(str, 9) + 0.12;
        draw();
        text(slide, `${name}-key-${id}-text`, str, { x: lx + 0.48, y: ly, w, h: 0.24, fontSize: 9, color: K.muted, valign: "middle" });
        lx += 0.48 + w + 0.25;
      };
      if (key.solid) entry("solid", key.solid, () => slide.addShape(pres.shapes.LINE, { objectName: `${name}-key-solid`, x: lx, y: ly + 0.12, w: 0.4, h: 0, line: { color: K.edge, width: 1, endArrowType: "triangle" } }));
      if (key.dashed) entry("dash", key.dashed, () => slide.addShape(pres.shapes.LINE, { objectName: `${name}-key-dash`, x: lx, y: ly + 0.12, w: 0.4, h: 0, line: { color: K.edgeDash, width: 1, dashType: "dash", endArrowType: "triangle" } }));
      if (key.step) entry("step", key.step, () => badge(`${name}-key-step`, 1, lx + 0.2, ly + 0.02));
    }
  }

  // Progress by feature rather than by week: one row per feature, a bar that
  // points right across the stages it has passed, a dashed bar on to the
  // stage it heads for next, and the goal they all run into on the right.
  //   stages: ["설계", "구현", "연동", "검증"]
  //   groups: [{ label, items: [{ title, sub, done, next, tag }] }]
  //           done -- stages finished (may be fractional, 0 for none);
  //           next -- stage count the dashed bar reaches; tag -- short text
  //           after the bar (a date, "진행 예정")
  //   goal:   { title, sub } -- the box on the right
  // Bars are arrow-ended rectangles (homePlate) so the eye runs to the goal.
  function roadmap(slide, name, { x = MX, y = 1.75, w = CW, stages, groups, goal, rowH = 0.46, legend = { done: "완료", next: "다음 단계" } } = {}) {
    const groupW = 1.35;
    const labelW = 2.75;
    const goalW = goal ? 1.55 : 0;
    const gap = 0.25;
    const tx = x + groupW + labelW + 0.15;
    const tw = w - groupW - labelW - 0.15 - (goal ? goalW + gap : 0);
    const sw = tw / stages.length;
    const headH = 0.4;
    const rowsTop = y + headH;
    const count = groups.reduce((n, g) => n + g.items.length, 0);
    const bottom = rowsTop + count * rowH;
    const barH = 0.24;

    // stage headings and the columns behind the bars
    stages.forEach((st, i) => {
      if (i % 2 === 1) slide.addShape(pres.shapes.RECTANGLE, { objectName: `${name}-col-${i}`, x: tx + i * sw, y: rowsTop, w: sw, h: bottom - rowsTop, fill: { color: "F6F7F9" }, line: { type: "none" } });
      text(slide, `${name}-stage-${i}`, st, { x: tx + i * sw, y, w: sw, h: headH - 0.06, fontSize: 11, bold: true, color: NAVY, align: "center", valign: "middle" });
    });
    slide.addShape(pres.shapes.LINE, { objectName: `${name}-head-line`, x, y: rowsTop, w: tx + tw - x, h: 0, line: { color: NAVY, width: 1.25 } });

    let row = 0;
    groups.forEach((g, gi) => {
      const gy = rowsTop + row * rowH;
      const gh = g.items.length * rowH;
      labelBox(slide, `${name}-group-${gi}`, g.label, x, gy + 0.05, groupW - 0.15, gh - 0.1, { fill: TINT, line: null, radius: 0.06, fontSize: 12, bold: true, color: NAVY });
      g.items.forEach((it, ii) => {
        const ry = rowsTop + row * rowH;
        const key = `${name}-${gi}-${ii}`;
        const runs = [{ text: it.title, options: { bold: true, fontSize: 11.5, color: C.text1, breakLine: !!it.sub } }];
        if (it.sub) runs.push({ text: it.sub, options: { fontSize: 9, color: C.accent3 } });
        text(slide, `${key}-label`, runs, { x: x + groupW, y: ry, w: labelW, h: rowH, valign: "middle", lineSpacingMultiple: 0.95 });
        const cy = ry + rowH / 2;
        const doneW = Math.max(0, it.done || 0) * sw;
        const nextW = Math.max(0, (it.next || 0) - (it.done || 0)) * sw;
        if (doneW > 0) slide.addShape("homePlate", { objectName: `${key}-done`, x: tx + 0.04, y: cy - barH / 2, w: doneW - 0.08, h: barH, fill: { color: NAVY }, line: { type: "none" } });
        if (nextW > 0) slide.addShape("homePlate", { objectName: `${key}-next`, x: tx + doneW + (doneW > 0 ? 0.02 : 0.04), y: cy - barH / 2, w: nextW - 0.06, h: barH, fill: { color: TINT }, line: { color: C.accent1, width: 1, dashType: "dash" } });
        if (it.tag) {
          // a date of finished work sits inside the solid bar; anything else follows the bars
          const tw9 = textWidth(it.tag, 9) + 0.2;
          if (doneW >= tw9 + 0.45 && !it.tagAfter) {
            text(slide, `${key}-tag`, it.tag, { x: tx + doneW - tw9 - 0.3, y: cy - 0.12, w: tw9, h: 0.24, fontSize: 9, bold: true, color: C.background1, align: "right", valign: "middle" });
          } else {
            text(slide, `${key}-tag`, it.tag, { x: tx + doneW + nextW + 0.08, y: cy - 0.12, w: tw9, h: 0.24, fontSize: 9, color: C.accent3, valign: "middle" });
          }
        }
        row++;
        if (row < count) slide.addShape(pres.shapes.LINE, { objectName: `${key}-rule`, x: x + groupW, y: ry + rowH, w: tx + tw - x - groupW, h: 0, line: { color: C.accent6, width: 0.5 } });
      });
      if (gi < groups.length - 1) slide.addShape(pres.shapes.LINE, { objectName: `${name}-group-${gi}-rule`, x, y: gy + gh, w: tx + tw - x, h: 0, line: { color: C.accent2, width: 0.75 } });
    });
    slide.addShape(pres.shapes.LINE, { objectName: `${name}-foot-line`, x, y: bottom, w: tx + tw - x, h: 0, line: { color: C.accent2, width: 0.75 } });

    if (goal) {
      const gx = tx + tw + gap;
      const runs = [{ text: goal.title, options: { bold: true, fontSize: 14, color: C.background1, breakLine: !!goal.sub } }];
      if (goal.sub) runs.push({ text: goal.sub, options: { fontSize: 10.5, color: C.background2 } });
      labelBox(slide, `${name}-goal`, runs, gx, rowsTop, goalW, bottom - rowsTop, { fill: NAVY, line: null, radius: 0.08, lineSpacingMultiple: 1.1 });
      text(slide, `${name}-goal-head`, "목표", { x: gx, y, w: goalW, h: headH - 0.06, fontSize: 11, bold: true, color: NAVY, align: "center", valign: "middle" });
    }

    if (legend) {
      const ly = bottom + 0.14;
      let lx = tx + tw - 2.6;
      slide.addShape("homePlate", { objectName: `${name}-key-done`, x: lx, y: ly + 0.04, w: 0.45, h: 0.18, fill: { color: NAVY }, line: { type: "none" } });
      text(slide, `${name}-key-done-text`, legend.done, { x: lx + 0.55, y: ly, w: 0.7, h: 0.26, fontSize: 10, color: C.accent3, valign: "middle" });
      lx += 1.3;
      slide.addShape("homePlate", { objectName: `${name}-key-next`, x: lx, y: ly + 0.04, w: 0.45, h: 0.18, fill: { color: TINT }, line: { color: C.accent1, width: 1, dashType: "dash" } });
      text(slide, `${name}-key-next-text`, legend.next, { x: lx + 0.55, y: ly, w: 0.8, h: 0.26, fontSize: 10, color: C.accent3, valign: "middle" });
    }
    return bottom;
  }

  // A day-by-day schedule: one row per task on a date axis, weekends shaded,
  // a thin line per day, the Monday of each week dated underneath and the week
  // names on top. A row carries what was done and what is planned, both on the
  // row's middle line at the same height, so done work runs on into the plan.
  //   start, end: "YYYY-MM-DD" (inclusive)
  //   perWeek: n -- instead of days, n equal cells per week and no weekends;
  //           start/end are not needed and a range is [[week, cell], [week, cell]]
  //           (both from 1), e.g. [[1, 3], [2, 4]]
  //   weeks:  [{ from: "YYYY-MM-DD", label: "12월 1주차" }] -- names over the axis
  //   groups: [{ label, items: [{ title, done: [from, to], plan: [from, to] }] }]
  //   holidays: ["YYYY-MM-DD"]; marker: { date, label } -- a dashed line (e.g. the
  //           report day) with its label just above the week names
  //   legend: { done, plan } texts, or [[label, "done" | "plan"], ...] to set the
  //           order; false for none. legendAt "bottom" (centred) or "top" (right,
  //           over the week names). colors: { done, plan } to swap the bar colours
  function gantt(slide, name, { x = MX, y = 1.75, w = CW, start, end, weeks = [], groups, holidays = [], marker, rowH = 0.4, legend = { done: "실적", plan: "계획" }, legendAt = "bottom", colors = {}, perWeek } = {}) {
    const DONE = colors.done || NAVY;
    const PLAN = colors.plan || C.accent2;
    const DAY = 86400000;
    const t = (s) => Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10));
    const t0 = perWeek ? 0 : t(start);
    const days = perWeek ? weeks.length * perWeek : Math.round((t(end) - t0) / DAY) + 1;
    const groupW = 1.15;
    const labelW = 2.45;
    const tx = x + groupW + labelW;
    const tw = w - groupW - labelW;
    const dw = tw / days;
    // a position is a date, or with perWeek a [week, cell] pair (both from 1)
    const cellOf = (v) => (perWeek ? (v[0] - 1) * perWeek + (v[1] - 1) : (t(v) - t0) / DAY);
    const dx = (v) => tx + cellOf(v) * dw;
    const weekH = 0.32;
    const rowsTop = y + weekH;
    const count = groups.reduce((n, g) => n + g.items.length, 0);
    const bottom = rowsTop + count * rowH;
    const off = new Set(holidays);
    const HOLIDAY = "FBE5E2";

    // perWeek: equal cells, a firmer line between weeks, the week's first date underneath
    if (perWeek) {
      for (let i = 1; i < days; i++) {
        const edge = i % perWeek === 0;
        vline(slide, `${name}-cell-${i}`, tx + i * dw, rowsTop, bottom - rowsTop, { color: edge ? C.accent2 : "E9EBEF", width: edge ? 0.75 : 0.5 });
      }
      weeks.forEach((wk, i) => {
        if (!wk.from) return;
        const day = new Date(t(wk.from));
        const label = `${day.getUTCMonth() + 1}/${day.getUTCDate()}(월)`;
        text(slide, `${name}-date-${i}`, label, { x: tx + i * perWeek * dw - 0.5, y: bottom + 0.06, w: 1.0, h: 0.24, fontSize: 9, color: C.accent3, align: "center", valign: "middle" });
      });
    }

    // columns: weekends grey, holidays pale red, a hairline per day
    for (let i = 0; i < (perWeek ? 0 : days); i++) {
      const day = new Date(t0 + i * DAY);
      const iso = day.toISOString().slice(0, 10);
      const wd = day.getUTCDay();
      const cx = tx + i * dw;
      if (off.has(iso) || wd === 0 || wd === 6) {
        slide.addShape(pres.shapes.RECTANGLE, { objectName: `${name}-off-${i}`, x: cx, y: rowsTop, w: dw, h: bottom - rowsTop, fill: { color: off.has(iso) ? HOLIDAY : "F1F2F5" }, line: { type: "none" } });
      }
      if (i > 0) vline(slide, `${name}-day-${i}`, cx, rowsTop, bottom - rowsTop, { color: wd === 1 ? C.accent2 : "E9EBEF", width: wd === 1 ? 0.75 : 0.5 });
      if (wd === 1) {
        const label = `${day.getUTCMonth() + 1}/${day.getUTCDate()}(월)`;
        text(slide, `${name}-date-${i}`, label, { x: cx - 0.5, y: bottom + 0.06, w: 1.0, h: 0.24, fontSize: 9, color: C.accent3, align: "center", valign: "middle" });
      }
      if (off.has(iso)) text(slide, `${name}-holiday-${i}`, "휴일", { x: cx - 0.2, y: rowsTop + 0.04, w: dw + 0.4, h: 0.2, fontSize: 8, bold: true, color: C.accent5, align: "center", valign: "middle" });
    }

    // week names over the axis
    weeks.forEach((wk, i) => {
      const a = perWeek ? tx + i * perWeek * dw : dx(wk.from);
      const b = i < weeks.length - 1 ? (perWeek ? tx + (i + 1) * perWeek * dw : dx(weeks[i + 1].from)) : tx + tw;
      slide.addShape(pres.shapes.RECTANGLE, { objectName: `${name}-week-${i}`, x: a + 0.02, y, w: b - a - 0.04, h: weekH - 0.06, fill: { color: i % 2 ? TINT : C.accent6 }, line: { type: "none" } });
      text(slide, `${name}-week-${i}-text`, wk.label, { x: a + 0.02, y: y + (weekH - 0.06) / 2 - 0.11, w: b - a - 0.04, h: 0.22, fontSize: 10, bold: true, color: NAVY, align: "center", valign: "middle", wrap: false });
    });
    slide.addShape(pres.shapes.LINE, { objectName: `${name}-head-line`, x, y: rowsTop, w, h: 0, line: { color: NAVY, width: 1.25 } });

    const span = (r) => { const a = dx(r[0]); return { x: a, w: dx(r[1]) + dw - a }; };
    let row = 0;
    groups.forEach((g, gi) => {
      const gy = rowsTop + row * rowH;
      const gh = g.items.length * rowH;
      labelBox(slide, `${name}-group-${gi}`, g.label, x, gy + 0.05, groupW - 0.12, gh - 0.1, { fill: TINT, line: null, radius: 0.06, fontSize: 11.5, bold: true, color: NAVY });
      g.items.forEach((it, ii) => {
        const ry = rowsTop + row * rowH;
        const key = `${name}-${gi}-${ii}`;
        // a one-line box on the row's middle: editors that set Hangul with a taller
        // line than PowerPoint then still keep the label level with its bars
        text(slide, `${key}-label`, it.title, { x: x + groupW, y: ry + rowH / 2 - 0.13, w: labelW - 0.1, h: 0.26, fontSize: 11, color: C.text1, valign: "middle", fit: "none", wrap: false });
        // one bar height and one line for every row: what was done runs straight on into what is planned
        const bh = rowH * 0.42;
        const by = ry + rowH / 2 - bh / 2;
        if (it.done) { const s = span(it.done); slide.addShape(pres.shapes.RECTANGLE, { objectName: `${key}-done`, x: s.x, y: by, w: s.w, h: bh, fill: { color: DONE }, line: { type: "none" } }); }
        if (it.plan) { const s = span(it.plan); slide.addShape(pres.shapes.RECTANGLE, { objectName: `${key}-plan`, x: s.x, y: by, w: s.w, h: bh, fill: { color: PLAN }, line: { type: "none" } }); }
        row++;
        if (row < count) slide.addShape(pres.shapes.LINE, { objectName: `${key}-rule`, x: x + groupW, y: ry + rowH, w: w - groupW, h: 0, line: { color: "E9EBEF", width: 0.5 } });
      });
      if (gi < groups.length - 1) slide.addShape(pres.shapes.LINE, { objectName: `${name}-group-${gi}-rule`, x, y: gy + gh, w, h: 0, line: { color: C.accent2, width: 0.75 } });
    });
    slide.addShape(pres.shapes.LINE, { objectName: `${name}-foot-line`, x, y: bottom, w, h: 0, line: { color: C.accent2, width: 0.75 } });

    if (marker) {
      const mx = dx(marker.date);
      vline(slide, `${name}-marker`, mx, y - 0.06, bottom - y + 0.06, { color: C.accent5, width: 1.25, dashType: "dash" });
      if (marker.label) labelBox(slide, `${name}-marker-label`, marker.label, mx - 0.55, y - 0.28, 1.1, 0.22, { fill: C.accent5, line: null, radius: 0.1, fontSize: 8.5, bold: true, color: C.background1, margin: [0, 0, 2, 0] });
    }

    if (legend) {
      // { done, plan } in that order, or [[label, "done" | "plan"], ...] in any order
      const pairs = Array.isArray(legend) ? legend : [[legend.done, "done"], [legend.plan, "plan"]];
      const keys = pairs.map(([label, kind]) => [label, kind === "done" ? DONE : PLAN]);
      if (holidays.length) keys.push(["휴일", HOLIDAY]);
      const kw = 1.05;
      let lx = legendAt === "top" ? x + w - keys.length * kw : x + w / 2 - (keys.length * kw) / 2;
      const ly = legendAt === "top" ? y - 0.32 : bottom + 0.38;
      keys.forEach(([label, color], i) => {
        slide.addShape(pres.shapes.RECTANGLE, { objectName: `${name}-key-${i}`, x: lx, y: ly + 0.07, w: 0.28, h: 0.12, fill: { color }, line: { type: "none" } });
        text(slide, `${name}-key-${i}-text`, label, { x: lx + 0.36, y: ly, w: kw - 0.4, h: 0.26, fontSize: 9.5, color: C.accent3, valign: "middle" });
        lx += kw;
      });
    }
    return bottom;
  }

  // Big numbers in pale tiles, side by side (or stacked with column: true).
  //   tiles: [{ label, value, unit, badge }] -- badge is a short mark (e.g. "x")
  //   in a navy circle before the label. Every piece is its own one-line
  //   shape: a line break inside one shape is dropped by some editors, which
  //   then print the label and the number over each other.
  function valueTiles(slide, name, tiles, x, y, w, { h = 1.4, gap = 0.3, column = false } = {}) {
    const tw = column ? w : (w - gap * (tiles.length - 1)) / tiles.length;
    tiles.forEach((tile, i) => {
      const tx = column ? x : x + i * (tw + gap);
      const ty = column ? y + i * (h + gap) : y;
      slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: `${name}-${i}`, x: tx, y: ty, w: tw, h, rectRadius: 0.1, fill: { color: TINT }, line: { type: "none" } });
      let lx = tx + 0.3;
      if (tile.badge) {
        labelBox(slide, `${name}-${i}-badge`, tile.badge, tx + 0.28, ty + 0.24, 0.38, 0.38, { shape: "ellipse", fill: NAVY, line: null, fontSize: 14, bold: true, color: C.background1, margin: [0, 0, 2, 0] });
        lx = tx + 0.78;
      }
      text(slide, `${name}-${i}-label`, tile.label, { x: lx, y: ty + 0.24, w: tx + tw - 0.25 - lx, h: 0.38, fontSize: 12, color: C.accent3, valign: "middle" });
      text(slide, `${name}-${i}-value`, [
        { text: String(tile.value), options: { fontSize: 34, bold: true, color: NAVY } },
        { text: tile.unit || "", options: { fontSize: 16, bold: true, color: NAVY } },
      ], { x: tx + 0.28, y: ty + h - 0.72, w: tw - 0.56, h: 0.62, valign: "bottom" });
    });
  }

  // A plain black last slide, for ending without a "thank you" page.
  function ending() {
    startSection("마무리");
    pres.addSlide({ sectionTitle: section }).background = { color: "000000" };
  }

  // Clustered column chart; series: [{ name, labels, values }].
  function barChart(slide, name, series, x, y, w, h, extra) {
    slide.addChart(pres.charts.BAR, series, Object.assign({
      objectName: name, x, y, w, h,
      barDir: "col", barGrouping: "clustered",
      chartColors: [HEX.accent2, HEX.dk2],
      showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt",
      catAxisLabelColor: HEX.accent3, valAxisLabelColor: HEX.accent3, catAxisLabelFontSize: 12, valAxisLabelFontSize: 11,
      catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
      valGridLine: { color: HEX.accent6, size: 0.5 }, catGridLine: { style: "none" },
      showLegend: series.length > 1, legendPos: "t", legendFontSize: 12, legendFontFace: "+mn-lt", legendColor: HEX.dk1,
    }, extra));
  }

  // Navy-ruled table: a navy rule on top, a pale header row shorter than the
  // body rows, thin rules between rows. A cell is a string or { text, options };
  // `high(text)` / `strong(text)` colour one. `align` gives each column's
  // alignment (header and body alike); by default the first column is centred.
  function table(slide, name, header, rows, x, y, w, colW, { rowH = 0.5, headH = 0.4, fontSize = 13, align } = {}) {
    const hair = { type: "solid", pt: 0.75, color: HEX.accent6 };
    const none = { type: "none" };
    const colAlign = (j) => (align ? align[j] : j === 0 ? "center" : "left");
    const head = header.map((h, j) => ({
      text: h,
      options: { bold: true, color: HEX.dk2, fill: { color: HEX.lt2 }, align: colAlign(j), border: [{ type: "solid", pt: 1.5, color: HEX.dk2 }, none, hair, none] },
    }));
    const body = rows.map((r) => r.map((c, j) => {
      const cell = typeof c === "string" ? { text: c, options: {} } : { text: c.text, options: Object.assign({}, c.options) };
      cell.options = Object.assign({ align: colAlign(j), border: [none, none, hair, none] }, cell.options);
      return cell;
    }));
    slide.addTable([head].concat(body), {
      objectName: name, x, y, w, colW, fontSize, color: HEX.dk1, valign: "middle", margin: [4, 8, 4, 8],
      rowH: [headH].concat(rows.map(() => rowH)),
    });
  }

  // Academic paper booktabs-style table: thick top/bottom rules, crisp midrule under
  // header, optional highlighted row(s) for "Ours" / adopted method, optional group rules.
  function paperTable(slide, name, header, rows, x, y, w, colW, {
    rowH = 0.44, headH = 0.40, fontSize = 11.5, align, highlightRows = [], groupAfter = [],
  } = {}) {
    const topRule = { type: "solid", pt: 1.5, color: HEX.dk2 };
    const midRule = { type: "solid", pt: 0.9, color: HEX.dk2 };
    const groupRule = { type: "solid", pt: 0.75, color: HEX.accent2 };
    const hair = { type: "solid", pt: 0.5, color: HEX.accent6 };
    const none = { type: "none" };
    const hiSet = new Set(Array.isArray(highlightRows) ? highlightRows : [highlightRows]);
    const grpSet = new Set(Array.isArray(groupAfter) ? groupAfter : [groupAfter]);
    const colAlign = (j) => (align ? align[j] : j === 0 ? "left" : "right");
    const head = header.map((h, j) => ({
      text: h,
      options: {
        bold: true, color: HEX.dk2, fill: { color: "FFFFFF" }, align: colAlign(j),
        border: [topRule, none, midRule, none],
      },
    }));
    const body = rows.map((r, ri) => {
      const isLast = ri === rows.length - 1;
      const isHi = hiSet.has(ri);
      const bot = isLast ? topRule : grpSet.has(ri) ? groupRule : hair;
      return r.map((c, j) => {
        const cell = typeof c === "string" ? { text: c, options: {} } : { text: c.text, options: Object.assign({}, c.options) };
        const baseOpts = { align: colAlign(j), border: [none, none, bot, none] };
        if (isHi) baseOpts.fill = { color: HEX.lt2 };
        cell.options = Object.assign(baseOpts, cell.options);
        return cell;
      });
    });
    slide.addTable([head].concat(body), {
      objectName: name, x, y, w, colW, fontSize, color: HEX.dk1, valign: "middle", margin: [4, 7, 4, 7],
      rowH: [headH].concat(rows.map(() => rowH)),
    });
  }

  // Academic paper takeaway callout: thin left accent bar + pale tint fill (no heavy black block).
  function callout(slide, name, x, y, w, h, title, items, { fontSize = 11.5 } = {}) {
    slide.addShape(pres.shapes.RECTANGLE, {
      objectName: `${name}-bg`, x, y, w, h, fill: { color: TINT }, line: { color: C.accent6, width: 0.75 },
    });
    slide.addShape(pres.shapes.RECTANGLE, {
      objectName: `${name}-bar`, x, y, w: 0.07, h, fill: { color: NAVY }, line: { type: "none" },
    });
    const list = Array.isArray(items) ? items : [items];
    text(slide, `${name}-title`, title, {
      x: x + 0.22, y: y + 0.10, w: w - 0.34, h: 0.28, fontSize: fontSize + 0.5, bold: true, color: NAVY, valign: "middle",
    });
    const bodyText = list.length === 1 ? list[0] : list.map((it) => `•  ${it}`).join("\n");
    text(slide, `${name}-body`, bodyText, {
      x: x + 0.22, y: y + 0.38, w: w - 0.34, h: h - 0.44, fontSize, color: C.text1, valign: "top", lineSpacingMultiple: 1.25,
    });
  }

  const high = (t) => ({ text: t, options: { bold: true, color: HEX.accent5 } });
  const strong = (t) => ({ text: t, options: { bold: true, color: HEX.dk2 } });

  async function save(fileName) {
    await pres.writeFile({ fileName });
    await applyTheme(fileName, THEME);
    return fileName;
  }

  return {
    pres, C, W, H, MX, CW,
    cover, contents, divider, content, closing, ending, phaseOverview, phaseDetail,
    text, bullets, vline, barLabel, tabBox, stat, pill, summary, callout, caption, downArrow, rightArrow, phaseFlow, photo, video, flowArrow, labelBox, calendar, sequenceDiagram, archDiagram, roadmap, gantt, valueTiles, barChart, table, paperTable, high, strong,
    save,
  };
}

module.exports = { createDeck, DEFAULT_THEME, PALETTES, PRESENTER_FIELDS, PRESENTER_FILE };
