/**
 * ============================================================
 *  PPT TEMPLATE — Closed for Modification
 *  Caller hanya perlu memanggil fungsi-fungsi di bawah ini.
 *  Design, layout, warna, font — semuanya sudah diurus di sini.
 * ============================================================
 *
 *  CARA PAKAI (lihat bagian "EXAMPLE USAGE" di bawah):
 *
 *  import { createDeck, addCoverSlide, addSectionDivider,
 *           addBulletSlide, addTwoColumnSlide, addQuoteSlide,
 *           addStatSlide, addTimelineSlide, addCodeSlide,
 *           addTableSlide, addImageSlide, addImageTextSlide,
 *           addChartBarSlide, addChartLineSlide, addChartPieSlide,
 *           addComparisonSlide, addTeamSlide, addStepsSlide,
 *           addIconGridSlide, addClosingSlide,
 *           saveDeck } from './ppt-template.js';
 *
 *  const deck = createDeck({ title: "Judul Presentasi", author: "Nama" });
 *  addCoverSlide(deck, { title: "...", subtitle: "...", date: "..." });
 *  // ... tambahkan slide lain ...
 *  await saveDeck(deck, "nama-file.pptx");
 */

import PptxGenJS from "pptxgenjs";

// ============================================================
//  DESIGN SYSTEM (private — jangan diubah dari luar)
// ============================================================
const DS = {
  // Palette: Midnight Executive — bisa diganti di createDeck()
  color: {
    primary:    "1E2761",   // Navy deep — background gelap, accent kuat
    secondary:  "3B5BDB",   // Biru medium — elemen interaktif
    accent:     "00C2A8",   // Teal — callout, highlight
    light:      "EEF2FF",   // Biru sangat muda — background card
    white:      "FFFFFF",
    dark:       "0F172A",
    text:       "1E293B",   // Body text
    muted:      "64748B",   // Caption, subtitle
    border:     "CBD5E1",
    codeBlock:  "0D1117",   // GitHub dark
    codeFg:     "79C0FF",   // Code foreground
    success:    "22C55E",
    warning:    "F59E0B",
    danger:     "EF4444",
  },
  font: {
    heading: "Trebuchet MS",
    body:    "Calibri",
    mono:    "Courier New",
  },
  size: {
    // inches — slide 16x9: 10" × 5.625"
    slideW: 10,
    slideH: 5.625,
    marginX: 0.45,
    marginY: 0.45,
  },
};

// ============================================================
//  INTERNAL HELPERS (private)
// ============================================================

/** Hitung font size berdasar panjang teks */
function _fs(text = "", base = 18) {
  const l = String(text).length;
  if (l > 400) return 11;
  if (l > 250) return 13;
  if (l > 150) return 15;
  if (l > 80)  return 16;
  return base;
}

/** Shadow standar untuk card */
const _shadow = () => ({ type: "outer", color: "000000", blur: 8, offset: 2, angle: 135, opacity: 0.10 });

/** Accent sidebar kiri sebuah card */
function _cardAccent(slide, x, y, h, color) {
  slide.addShape("rect", {
    x, y, w: 0.055, h,
    fill: { color: color || DS.color.accent },
    line: { type: "none" },
  });
}

/** Background footer tipis */
function _footer(slide, label = "") {
  // garis bawah tipis
  slide.addShape("rect", {
    x: 0, y: 5.45, w: 10, h: 0.175,
    fill: { color: DS.color.primary },
    line: { type: "none" },
  });
  if (label) {
    slide.addText(label, {
      x: 0.45, y: 5.45, w: 9.1, h: 0.175,
      fontSize: 9, color: "AABFFF",
      fontFace: DS.font.body, valign: "middle",
    });
  }
}

/** Header strip di atas slide */
function _header(slide, tag = "") {
  slide.addShape("rect", {
    x: 0, y: 0, w: 10, h: 0.38,
    fill: { color: DS.color.primary },
    line: { type: "none" },
  });
  if (tag) {
    slide.addText(tag.toUpperCase(), {
      x: 0.45, y: 0, w: 9, h: 0.38,
      fontSize: 9, color: "AABFFF", bold: true,
      fontFace: DS.font.body, valign: "middle",
      charSpacing: 2,
    });
  }
}

/** Title teks di bawah header */
function _slideTitle(slide, title, opts = {}) {
  slide.addText(title, {
    x: opts.x ?? 0.45,
    y: opts.y ?? 0.5,
    w: opts.w ?? 9.1,
    h: opts.h ?? 0.7,
    fontSize: opts.fontSize ?? _fs(title, 28),
    bold: true,
    color: opts.color ?? DS.color.primary,
    fontFace: DS.font.heading,
    valign: "middle",
    margin: 0,
  });
}

/** Chip / badge kecil berwarna */
function _badge(slide, label, x, y, color) {
  const bg = color || DS.color.secondary;
  slide.addShape("roundRect", {
    x, y, w: 1.4, h: 0.28,
    fill: { color: bg },
    line: { type: "none" },
    rectRadius: 0.06,
  });
  slide.addText(label, {
    x, y, w: 1.4, h: 0.28,
    fontSize: 9, color: DS.color.white, bold: true,
    fontFace: DS.font.body, align: "center", valign: "middle",
  });
}

/** Menggambar blok card dengan shadow */
function _card(slide, x, y, w, h, fillColor) {
  slide.addShape("rect", {
    x, y, w, h,
    fill: { color: fillColor || DS.color.white },
    line: { color: DS.color.border, width: 0.5 },
    shadow: _shadow(),
  });
}

/** Nomor besar dengan label kecil di bawah (untuk stat) */
function _bigNumber(slide, value, label, x, y, color) {
  slide.addText(String(value), {
    x, y, w: 2, h: 1,
    fontSize: 54, bold: true,
    color: color || DS.color.secondary,
    fontFace: DS.font.heading,
    align: "center", valign: "bottom",
  });
  slide.addText(label, {
    x, y: y + 1, w: 2, h: 0.45,
    fontSize: 12, color: DS.color.muted,
    fontFace: DS.font.body, align: "center", valign: "top",
  });
}

// ============================================================
//  PUBLIC API
// ============================================================

/**
 * createDeck({ title, author, theme? })
 * theme saat ini: 'midnight' (default) | 'forest' | 'coral'
 */
export function createDeck({ title = "Presentation", author = "", theme = "midnight" } = {}) {
  // Override palette sesuai tema
  const themes = {
    forest: { primary: "2C5F2D", secondary: "56A259", accent: "A8D5BA", light: "F0F7F1" },
    coral:  { primary: "2F3C7E", secondary: "F96167", accent: "F9E795", light: "FFF8F8" },
    midnight: {},  // default DS.color
  };
  if (themes[theme]) Object.assign(DS.color, themes[theme]);

  const pptx = new PptxGenJS();
  pptx.layout  = "LAYOUT_16x9";
  pptx.author  = author;
  pptx.title   = title;
  pptx.subject = title;
  pptx.theme   = { headFontFace: DS.font.heading, bodyFontFace: DS.font.body };
  return pptx;
}

// ------------------------------------------------------------
//  1. COVER SLIDE
// ------------------------------------------------------------
/**
 * addCoverSlide(deck, { title, subtitle, date?, presenter?, logoPath? })
 *
 * Layout: background gelap penuh, judul besar di tengah,
 * garis aksen, subtitle & info tambahan.
 */
export function addCoverSlide(deck, { title, subtitle = "", date = "", presenter = "", logoPath = null } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.primary };

  // Accent rectangle kiri
  slide.addShape("rect", {
    x: 0, y: 0, w: 0.25, h: 5.625,
    fill: { color: DS.color.accent }, line: { type: "none" },
  });

  // Dekorasi sudut kanan bawah
  slide.addShape("rect", {
    x: 7.5, y: 4.2, w: 2.5, h: 1.425,
    fill: { color: DS.color.secondary }, line: { type: "none" }, transparency: 60,
  });

  // Title
  slide.addText(title, {
    x: 0.6, y: 1.5, w: 8.5, h: 1.6,
    fontSize: _fs(title, 44), bold: true, color: DS.color.white,
    fontFace: DS.font.heading, valign: "middle",
  });

  // Accent line
  slide.addShape("rect", {
    x: 0.6, y: 3.25, w: 2.5, h: 0.06,
    fill: { color: DS.color.accent }, line: { type: "none" },
  });

  // Subtitle
  if (subtitle) {
    slide.addText(subtitle, {
      x: 0.6, y: 3.4, w: 8.5, h: 0.65,
      fontSize: _fs(subtitle, 18), color: "CADCFC",
      fontFace: DS.font.body,
    });
  }

  // Meta baris bawah
  const metaParts = [presenter, date].filter(Boolean).join("   •   ");
  if (metaParts) {
    slide.addText(metaParts, {
      x: 0.6, y: 5.1, w: 8, h: 0.35,
      fontSize: 11, color: "7EAAFF",
      fontFace: DS.font.body,
    });
  }

  // Logo (opsional)
  if (logoPath) {
    slide.addImage({ path: logoPath, x: 8.5, y: 0.3, w: 1.2, h: 1.2 });
  }
}

// ------------------------------------------------------------
//  2. SECTION DIVIDER
// ------------------------------------------------------------
/**
 * addSectionDivider(deck, { number, title, description? })
 *
 * Layout: nomor besar aksen kiri, judul dan deskripsi kanan.
 */
export function addSectionDivider(deck, { number = "", title, description = "" } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.light };

  // Blok kiri berwarna
  slide.addShape("rect", {
    x: 0, y: 0, w: 3.5, h: 5.625,
    fill: { color: DS.color.primary }, line: { type: "none" },
  });

  // Nomor
  if (number !== "") {
    slide.addText(String(number), {
      x: 0, y: 0.8, w: 3.5, h: 2.5,
      fontSize: 110, bold: true, color: DS.color.secondary,
      fontFace: DS.font.heading, align: "center",
      transparency: 30,
    });
  }

  // Teks kanan
  slide.addText("SECTION", {
    x: 4, y: 1.6, w: 5.6, h: 0.4,
    fontSize: 10, color: DS.color.muted, bold: true,
    fontFace: DS.font.body, charSpacing: 3,
  });

  slide.addText(title, {
    x: 4, y: 2.05, w: 5.6, h: 1.5,
    fontSize: _fs(title, 34), bold: true,
    color: DS.color.primary, fontFace: DS.font.heading,
  });

  if (description) {
    slide.addText(description, {
      x: 4, y: 3.65, w: 5.6, h: 1.2,
      fontSize: _fs(description, 14), color: DS.color.muted,
      fontFace: DS.font.body,
    });
  }
}

// ------------------------------------------------------------
//  3. BULLET SLIDE (agenda / poin-poin)
// ------------------------------------------------------------
/**
 * addBulletSlide(deck, { title, tag?, bullets: string[] })
 *
 * bullets bisa berupa plain string atau { text, subText? }
 */
export function addBulletSlide(deck, { title, tag = "", bullets = [] } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Key Points");
  _footer(slide);
  _slideTitle(slide, title);

  // Hitung tinggi tersedia
  const totalH = 4.4;
  const perItem = Math.min(totalH / Math.max(bullets.length, 1), 0.95);

  bullets.forEach((b, i) => {
    const txt  = typeof b === "string" ? b : b.text;
    const sub  = typeof b === "object" && b.subText ? b.subText : null;
    const yPos = 1.35 + i * perItem;

    // Nomor bulat
    slide.addShape("oval", {
      x: 0.45, y: yPos + 0.04, w: 0.32, h: 0.32,
      fill: { color: DS.color.secondary }, line: { type: "none" },
    });
    slide.addText(String(i + 1), {
      x: 0.45, y: yPos + 0.04, w: 0.32, h: 0.32,
      fontSize: 9, bold: true, color: DS.color.white,
      fontFace: DS.font.body, align: "center", valign: "middle",
    });

    // Teks
    slide.addText(txt, {
      x: 0.9, y: yPos, w: 8.6, h: sub ? 0.32 : perItem - 0.08,
      fontSize: _fs(txt, 15), color: DS.color.text,
      fontFace: DS.font.body, bold: !sub, valign: "middle",
    });

    if (sub) {
      slide.addText(sub, {
        x: 0.9, y: yPos + 0.32, w: 8.6, h: 0.32,
        fontSize: 11, color: DS.color.muted,
        fontFace: DS.font.body,
      });
    }
  });
}

// ------------------------------------------------------------
//  4. TWO COLUMN SLIDE
// ------------------------------------------------------------
/**
 * addTwoColumnSlide(deck, {
 *   title, tag?,
 *   left:  { heading?, body, color? },
 *   right: { heading?, body, color? }
 * })
 * body bisa string atau string[]
 */
export function addTwoColumnSlide(deck, { title, tag = "", left = {}, right = {} } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag);
  _footer(slide);
  _slideTitle(slide, title);

  const cols = [
    { cfg: left,  x: 0.45 },
    { cfg: right, x: 5.3  },
  ];

  cols.forEach(({ cfg, x }) => {
    const cardColor = cfg.color || DS.color.light;
    _card(slide, x, 1.35, 4.5, 3.85, cardColor);
    _cardAccent(slide, x, 1.35, 3.85, DS.color.secondary);

    if (cfg.heading) {
      slide.addText(cfg.heading, {
        x: x + 0.2, y: 1.4, w: 4.2, h: 0.42,
        fontSize: 15, bold: true, color: DS.color.primary,
        fontFace: DS.font.heading,
      });
    }

    const bodyArr = Array.isArray(cfg.body) ? cfg.body : [cfg.body];
    const yBody = cfg.heading ? 1.88 : 1.55;

    slide.addText(
      bodyArr.map((line, idx) => ({
        text: String(line ?? ""),
        options: {
          bullet: bodyArr.length > 1,
          breakLine: idx < bodyArr.length - 1,
          paraSpaceAfter: 4,
        },
      })),
      {
        x: x + 0.2, y: yBody, w: 4.2, h: 3.1,
        fontSize: _fs(bodyArr.join(" "), 14), color: DS.color.text,
        fontFace: DS.font.body,
      }
    );
  });
}

// ------------------------------------------------------------
//  5. QUOTE / HIGHLIGHT SLIDE
// ------------------------------------------------------------
/**
 * addQuoteSlide(deck, { quote, author?, role?, accent? })
 * accent: warna custom tanda kutip (hex)
 */
export function addQuoteSlide(deck, { quote, author = "", role = "", accent } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.primary };

  const accentColor = accent || DS.color.accent;

  // Tanda kutip besar
  slide.addText("\u201C", {
    x: 0.4, y: 0.2, w: 1.5, h: 1.5,
    fontSize: 120, color: accentColor,
    fontFace: DS.font.heading, transparency: 20,
  });

  slide.addText(quote, {
    x: 1.0, y: 1.0, w: 8.0, h: 3.0,
    fontSize: _fs(quote, 24), italic: true,
    color: DS.color.white, fontFace: DS.font.body,
    align: "center", valign: "middle",
    lineSpacingMultiple: 1.3,
  });

  // Garis + atribusi
  if (author) {
    slide.addShape("rect", {
      x: 3.5, y: 4.25, w: 3, h: 0.05,
      fill: { color: accentColor }, line: { type: "none" },
    });
    slide.addText(author, {
      x: 1, y: 4.35, w: 8, h: 0.35,
      fontSize: 14, bold: true, color: accentColor,
      fontFace: DS.font.heading, align: "center",
    });
    if (role) {
      slide.addText(role, {
        x: 1, y: 4.72, w: 8, h: 0.3,
        fontSize: 11, color: "7EAAFF",
        fontFace: DS.font.body, align: "center",
      });
    }
  }
}

// ------------------------------------------------------------
//  6. STATISTIK / BIG NUMBERS SLIDE
// ------------------------------------------------------------
/**
 * addStatSlide(deck, {
 *   title, tag?,
 *   stats: [{ value, label, unit?, color? }, ...]   // max 4
 * })
 */
export function addStatSlide(deck, { title, tag = "", stats = [] } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Key Statistics");
  _footer(slide);
  _slideTitle(slide, title);

  const count  = Math.min(stats.length, 4);
  const cardW  = (9.1) / count - 0.15;
  const startX = 0.45;

  stats.slice(0, 4).forEach((s, i) => {
    const x = startX + i * (cardW + 0.15);
    _card(slide, x, 1.4, cardW, 3.7, DS.color.light);
    _cardAccent(slide, x, 1.4, 3.7, s.color || DS.color.secondary);

    // Value — ukuran font menyesuaikan jumlah card & panjang teks
    const valueText = `${s.value}${s.unit || ""}`;
    const baseFontStat = count >= 4 ? 30 : count === 3 ? 40 : 50;
    slide.addText(valueText, {
      x: x + 0.1, y: 1.7, w: cardW - 0.15, h: 1.5,
      fontSize: _fs(valueText, baseFontStat), bold: true,
      color: s.color || DS.color.secondary,
      fontFace: DS.font.heading, align: "center",
      autoFit: true,
    });

    // Label
    slide.addText(s.label, {
      x: x + 0.1, y: 3.25, w: cardW - 0.15, h: 1.2,
      fontSize: _fs(s.label, 14), color: DS.color.muted,
      fontFace: DS.font.body, align: "center",
      lineSpacingMultiple: 1.2,
    });
  });
}

// ------------------------------------------------------------
//  7. TIMELINE SLIDE
// ------------------------------------------------------------
/**
 * addTimelineSlide(deck, {
 *   title, tag?,
 *   events: [{ year, label, description? }, ...]  // max 5
 * })
 */
export function addTimelineSlide(deck, { title, tag = "", events = [] } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Timeline");
  _footer(slide);
  _slideTitle(slide, title);

  const count = Math.min(events.length, 5);
  const lineY = 3.2;
  const startX = 0.7;
  const endX   = 9.3;
  const step   = (endX - startX) / Math.max(count - 1, 1);

  // Garis horizontal
  slide.addShape("rect", {
    x: startX, y: lineY - 0.015, w: endX - startX, h: 0.03,
    fill: { color: DS.color.border }, line: { type: "none" },
  });

  events.slice(0, 5).forEach((ev, i) => {
    const cx = startX + i * step;
    const isEven = i % 2 === 0;
    const dotColor = i === 0 ? DS.color.accent : DS.color.secondary;

    // Titik
    slide.addShape("oval", {
      x: cx - 0.18, y: lineY - 0.18, w: 0.36, h: 0.36,
      fill: { color: dotColor }, line: { color: DS.color.white, width: 2 },
      shadow: _shadow(),
    });

    // Connector ke atas/bawah
    const connH = 0.5;
    slide.addShape("rect", {
      x: cx - 0.012, y: isEven ? lineY - connH - 0.18 : lineY + 0.18,
      w: 0.024, h: connH,
      fill: { color: DS.color.border }, line: { type: "none" },
    });

    const textY = isEven ? lineY - connH - 1.2 : lineY + connH + 0.18;

    // Tahun
    slide.addText(String(ev.year), {
      x: cx - 0.85, y: textY, w: 1.7, h: 0.38,
      fontSize: 14, bold: true, color: dotColor,
      fontFace: DS.font.heading, align: "center",
    });

    // Label
    slide.addText(ev.label, {
      x: cx - 0.85, y: textY + 0.36, w: 1.7, h: 0.45,
      fontSize: _fs(ev.label, 12), bold: true, color: DS.color.text,
      fontFace: DS.font.body, align: "center",
    });

    // Deskripsi
    if (ev.description) {
      slide.addText(ev.description, {
        x: cx - 0.85, y: textY + 0.8, w: 1.7, h: 0.7,
        fontSize: 10, color: DS.color.muted,
        fontFace: DS.font.body, align: "center",
      });
    }
  });
}

// ------------------------------------------------------------
//  8. CODE SLIDE
// ------------------------------------------------------------
/**
 * addCodeSlide(deck, {
 *   title,
 *   language,       // "JavaScript", "Python", "SQL", dsb.
 *   code,           // string kode
 *   description?,   // teks penjelasan di samping / bawah
 *   layout?         // "full" | "split" (default: "split" jika ada description)
 * })
 */
export function addCodeSlide(deck, { title, language = "", code = "", description = "", layout } = {}) {
  const mode = layout || (description ? "split" : "full");
  const slide = deck.addSlide();
  slide.background = { color: DS.color.dark };

  // Header gelap
  slide.addShape("rect", {
    x: 0, y: 0, w: 10, h: 0.38,
    fill: { color: "0D1117" }, line: { type: "none" },
  });
  slide.addText(`CODE  •  ${language.toUpperCase()}`, {
    x: 0.45, y: 0, w: 9, h: 0.38,
    fontSize: 9, color: "58A6FF", bold: true,
    fontFace: DS.font.body, valign: "middle", charSpacing: 2,
  });

  _slideTitle(slide, title, { y: 0.48, color: "CADCFC" });

  // Badge bahasa
  if (language) {
    _badge(slide, language, 8.1, 0.52, DS.color.secondary);
  }

  const codeX = 0.45;
  const codeY = 1.3;
  const codeW = mode === "split" ? 5.8 : 9.1;
  const codeH = 4.0;

  // Code background
  slide.addShape("rect", {
    x: codeX, y: codeY, w: codeW, h: codeH,
    fill: { color: DS.color.codeBlock },
    line: { color: "30363D", width: 0.75 },
    shadow: _shadow(),
  });

  // Traffic-light dots (macOS style)
  ["FF5F57", "FEBC2E", "28C840"].forEach((c, i) => {
    slide.addShape("oval", {
      x: codeX + 0.15 + i * 0.28, y: codeY + 0.12,
      w: 0.18, h: 0.18,
      fill: { color: c }, line: { type: "none" },
    });
  });

  slide.addText(code, {
    x: codeX + 0.12, y: codeY + 0.45, w: codeW - 0.24, h: codeH - 0.6,
    fontSize: 11.5, color: DS.color.codeFg,
    fontFace: DS.font.mono, valign: "top",
    lineSpacingMultiple: 1.4,
  });

  // Deskripsi di kanan (split layout)
  if (mode === "split" && description) {
    const descX = codeX + codeW + 0.25;
    const descW = 9.1 - codeW - 0.25;
    _card(slide, descX, codeY, descW, codeH, "1A2744");
    slide.addText("Penjelasan", {
      x: descX + 0.15, y: codeY + 0.15, w: descW - 0.3, h: 0.38,
      fontSize: 12, bold: true, color: DS.color.accent,
      fontFace: DS.font.heading,
    });
    slide.addText(description, {
      x: descX + 0.15, y: codeY + 0.6, w: descW - 0.3, h: codeH - 0.75,
      fontSize: _fs(description, 13), color: "CADCFC",
      fontFace: DS.font.body, lineSpacingMultiple: 1.4,
    });
  }
}

// ------------------------------------------------------------
//  9. TABLE SLIDE
// ------------------------------------------------------------
/**
 * addTableSlide(deck, {
 *   title, tag?,
 *   headers: string[],
 *   rows: string[][],
 *   colWidths?: number[]   // inches, panjang harus sama dengan headers
 * })
 */
export function addTableSlide(deck, { title, tag = "", headers = [], rows = [], colWidths } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Data");
  _footer(slide);
  _slideTitle(slide, title);

  const totalW = 9.1;
  const colW   = colWidths || headers.map(() => totalW / headers.length);

  const headerRow = headers.map((h) => ({
    text: h,
    options: {
      fill: { color: DS.color.primary },
      color: DS.color.white,
      bold: true,
      align: "center",
      fontSize: 13,
      fontFace: DS.font.heading,
    },
  }));

  const tableRows = [headerRow, ...rows.map((row, ri) =>
    row.map((cell) => ({
      text: String(cell ?? ""),
      options: {
        fill: { color: ri % 2 === 0 ? DS.color.white : DS.color.light },
        color: DS.color.text,
        fontSize: 12,
        fontFace: DS.font.body,
        align: "center",
      },
    }))
  )];

  slide.addTable(tableRows, {
    x: 0.45, y: 1.35, w: totalW,
    colW,
    border: { pt: 0.5, color: DS.color.border },
  });
}

// ------------------------------------------------------------
//  10. IMAGE FULL SLIDE
// ------------------------------------------------------------
/**
 * addImageSlide(deck, {
 *   title?, caption?,
 *   imagePath,         // path lokal atau URL
 *   layout?            // "fill" | "center" (default: "center")
 * })
 */
export function addImageSlide(deck, { title = "", caption = "", imagePath, layout = "center" } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.dark };

  if (layout === "fill") {
    slide.background = { path: imagePath };
    if (title) {
      // Overlay gelap di bawah
      slide.addShape("rect", {
        x: 0, y: 4.3, w: 10, h: 1.325,
        fill: { color: "000000" }, line: { type: "none" }, transparency: 35,
      });
      slide.addText(title, {
        x: 0.5, y: 4.4, w: 9, h: 0.7,
        fontSize: _fs(title, 24), bold: true, color: DS.color.white,
        fontFace: DS.font.heading,
      });
    }
  } else {
    _header(slide, "Image");
    _footer(slide);
    if (title) _slideTitle(slide, title, { color: "CADCFC" });

    const imgY = title ? 1.3 : 0.5;
    const imgH = caption ? 3.5 : 4.2;

    slide.addImage({
      path: imagePath,
      x: 0.45, y: imgY, w: 9.1, h: imgH,
      sizing: { type: "contain", w: 9.1, h: imgH },
    });

    if (caption) {
      slide.addText(caption, {
        x: 0.45, y: imgY + imgH + 0.1, w: 9.1, h: 0.45,
        fontSize: 12, color: DS.color.muted,
        fontFace: DS.font.body, align: "center", italic: true,
      });
    }
  }
}

// ------------------------------------------------------------
//  11. IMAGE + TEXT SLIDE (split)
// ------------------------------------------------------------
/**
 * addImageTextSlide(deck, {
 *   title, tag?,
 *   imagePath,
 *   imagePosition?   // "left" | "right" (default: "right")
 *   body,            // string atau string[]
 *   caption?
 * })
 */
export function addImageTextSlide(deck, { title, tag = "", imagePath, imagePosition = "right", body = "", caption = "" } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag);
  _footer(slide);
  _slideTitle(slide, title);

  const imgX = imagePosition === "left" ? 0.45 : 5.3;
  const txtX = imagePosition === "left" ? 5.3  : 0.45;

  slide.addImage({
    path: imagePath,
    x: imgX, y: 1.35, w: 4.4, h: 3.85,
    sizing: { type: "cover", w: 4.4, h: 3.85 },
  });

  const bodyArr = Array.isArray(body) ? body : [body];
  slide.addText(
    bodyArr.map((line, idx) => ({
      text: String(line),
      options: {
        bullet: bodyArr.length > 1,
        breakLine: idx < bodyArr.length - 1,
        paraSpaceAfter: 5,
      },
    })),
    {
      x: txtX, y: 1.45, w: 4.4, h: caption ? 3.3 : 3.85,
      fontSize: _fs(bodyArr.join(" "), 14), color: DS.color.text,
      fontFace: DS.font.body, lineSpacingMultiple: 1.35,
    }
  );

  if (caption) {
    slide.addText(caption, {
      x: imgX, y: 5.25, w: 4.4, h: 0.3,
      fontSize: 9.5, color: DS.color.muted, italic: true,
      fontFace: DS.font.body, align: "center",
    });
  }
}

// ------------------------------------------------------------
//  12. BAR / COLUMN CHART SLIDE
// ------------------------------------------------------------
/**
 * addChartBarSlide(deck, {
 *   title, tag?,
 *   labels: string[],        // kategori x-axis
 *   series: [{ name, values: number[], color? }, ...]
 *   direction?               // "col" | "bar" (default: "col")
 *   showValues?              // tampilkan label nilai (default: true)
 * })
 */
export function addChartBarSlide(deck, { title, tag = "", labels = [], series = [], direction = "col", showValues = true } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Chart");
  _footer(slide);
  _slideTitle(slide, title);

  const chartData = series.map((s) => ({
    name: s.name,
    labels,
    values: s.values,
  }));

  const colors = series.map((s, i) => s.color || [
    DS.color.secondary, DS.color.accent, DS.color.primary, "F59E0B", "EF4444",
  ][i % 5]);

  slide.addChart(
    direction === "col" ? "bar" : "bar",
    chartData,
    {
      x: 0.45, y: 1.35, w: 9.1, h: 3.9,
      barDir: direction,
      chartColors: colors,
      chartArea: { fill: { color: DS.color.white }, roundedCorners: false },
      plotArea: { fill: { color: DS.color.white } },
      catAxisLabelColor: DS.color.muted,
      valAxisLabelColor: DS.color.muted,
      valGridLine: { color: DS.color.border, size: 0.5 },
      catGridLine: { style: "none" },
      showValue: showValues,
      dataLabelColor: DS.color.text,
      dataLabelFontSize: 10,
      showLegend: series.length > 1,
      legendPos: "b",
      legendFontSize: 11,
    }
  );
}

// ------------------------------------------------------------
//  13. LINE CHART SLIDE
// ------------------------------------------------------------
/**
 * addChartLineSlide(deck, {
 *   title, tag?,
 *   labels: string[],
 *   series: [{ name, values: number[], color? }, ...]
 *   smooth?   // default: true
 * })
 */
export function addChartLineSlide(deck, { title, tag = "", labels = [], series = [], smooth = true } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Trend");
  _footer(slide);
  _slideTitle(slide, title);

  const chartData = series.map((s) => ({ name: s.name, labels, values: s.values }));
  const colors    = series.map((s, i) => s.color || [DS.color.secondary, DS.color.accent, "EF4444", "F59E0B"][i % 4]);

  slide.addChart("line", chartData, {
    x: 0.45, y: 1.35, w: 9.1, h: 3.9,
    chartColors: colors,
    lineSize: 3,
    lineSmooth: smooth,
    chartArea: { fill: { color: DS.color.white } },
    catAxisLabelColor: DS.color.muted,
    valAxisLabelColor: DS.color.muted,
    valGridLine: { color: DS.color.border, size: 0.5 },
    catGridLine: { style: "none" },
    showLegend: series.length > 1,
    legendPos: "b",
    legendFontSize: 11,
  });
}

// ------------------------------------------------------------
//  14. PIE / DONUT CHART SLIDE
// ------------------------------------------------------------
/**
 * addChartPieSlide(deck, {
 *   title, tag?,
 *   labels: string[],
 *   values: number[],
 *   type?   // "pie" | "doughnut" (default: "pie")
 *   colors?: string[]
 * })
 */
export function addChartPieSlide(deck, { title, tag = "", labels = [], values = [], type = "pie", colors } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Distribution");
  _footer(slide);
  _slideTitle(slide, title);

  const defaultColors = [DS.color.secondary, DS.color.accent, DS.color.primary, "F59E0B", "EF4444", "8B5CF6"];

  slide.addChart(type === "doughnut" ? "doughnut" : "pie", [{
    name: title, labels, values,
  }], {
    x: 1, y: 1.3, w: 8, h: 4.0,
    chartColors: colors || defaultColors,
    showPercent: true,
    showLegend: true,
    legendPos: "r",
    legendFontSize: 12,
    dataLabelColor: DS.color.white,
    dataLabelFontSize: 11,
    chartArea: { fill: { color: DS.color.white } },
  });
}

// ------------------------------------------------------------
//  15. COMPARISON SLIDE (Before / After, Pro / Con, A vs B)
// ------------------------------------------------------------
/**
 * addComparisonSlide(deck, {
 *   title, tag?,
 *   leftLabel?,   // default: "A"
 *   rightLabel?,  // default: "B"
 *   leftItems: string[],
 *   rightItems:  string[],
 *   leftColor?,  rightColor?
 * })
 */
export function addComparisonSlide(deck, {
  title, tag = "",
  leftLabel = "A", rightLabel = "B",
  leftItems = [], rightItems = [],
  leftColor, rightColor,
} = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Comparison");
  _footer(slide);
  _slideTitle(slide, title);

  const lc = leftColor  || DS.color.secondary;
  const rc = rightColor || DS.color.accent;

  // Label header
  [{ label: leftLabel, x: 0.45, color: lc }, { label: rightLabel, x: 5.3, color: rc }].forEach(({ label, x, color }) => {
    slide.addShape("rect", {
      x, y: 1.35, w: 4.4, h: 0.5,
      fill: { color }, line: { type: "none" },
    });
    slide.addText(label, {
      x, y: 1.35, w: 4.4, h: 0.5,
      fontSize: 16, bold: true, color: DS.color.white,
      fontFace: DS.font.heading, align: "center", valign: "middle",
    });
  });

  // Card items
  [{ items: leftItems, x: 0.45, color: lc }, { items: rightItems, x: 5.3, color: rc }].forEach(({ items, x, color }) => {
    _card(slide, x, 1.85, 4.4, 3.35, DS.color.white);

    items.slice(0, 7).forEach((item, i) => {
      const y = 1.95 + i * 0.46;

      slide.addShape("oval", {
        x: x + 0.12, y: y + 0.06, w: 0.26, h: 0.26,
        fill: { color }, line: { type: "none" },
      });
      slide.addText("✓", {
        x: x + 0.12, y: y + 0.06, w: 0.26, h: 0.26,
        fontSize: 10, color: DS.color.white,
        fontFace: DS.font.body, align: "center", valign: "middle",
      });
      slide.addText(item, {
        x: x + 0.46, y, w: 3.8, h: 0.42,
        fontSize: _fs(item, 13), color: DS.color.text,
        fontFace: DS.font.body, valign: "middle",
      });
    });
  });

  // VS badge
  slide.addShape("oval", {
    x: 4.63, y: 2.9, w: 0.74, h: 0.74,
    fill: { color: DS.color.primary }, line: { color: DS.color.white, width: 2 },
    shadow: _shadow(),
  });
  slide.addText("VS", {
    x: 4.63, y: 2.9, w: 0.74, h: 0.74,
    fontSize: 12, bold: true, color: DS.color.white,
    fontFace: DS.font.heading, align: "center", valign: "middle",
  });
}

// ------------------------------------------------------------
//  16. TEAM SLIDE (profil anggota tim)
// ------------------------------------------------------------
/**
 * addTeamSlide(deck, {
 *   title, tag?,
 *   members: [{ name, role, bio?, photoPath? }, ...]   // max 4
 * })
 */
export function addTeamSlide(deck, { title, tag = "", members = [] } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Team");
  _footer(slide);
  _slideTitle(slide, title);

  const count  = Math.min(members.length, 4);
  const cardW  = 9.1 / count - 0.15;
  const startX = 0.45;

  members.slice(0, 4).forEach((m, i) => {
    const x = startX + i * (cardW + 0.15);
    _card(slide, x, 1.4, cardW, 3.7, DS.color.white);

    // Avatar / foto
    if (m.photoPath) {
      slide.addImage({
        path: m.photoPath,
        x: x + cardW / 2 - 0.55, y: 1.55, w: 1.1, h: 1.1,
        rounding: true,
      });
    } else {
      // Avatar placeholder
      slide.addShape("oval", {
        x: x + cardW / 2 - 0.55, y: 1.55, w: 1.1, h: 1.1,
        fill: { color: DS.color.secondary }, line: { type: "none" },
      });
      slide.addText(m.name.charAt(0).toUpperCase(), {
        x: x + cardW / 2 - 0.55, y: 1.55, w: 1.1, h: 1.1,
        fontSize: 32, bold: true, color: DS.color.white,
        fontFace: DS.font.heading, align: "center", valign: "middle",
      });
    }

    slide.addText(m.name, {
      x: x + 0.1, y: 2.8, w: cardW - 0.2, h: 0.42,
      fontSize: _fs(m.name, 14), bold: true, color: DS.color.primary,
      fontFace: DS.font.heading, align: "center",
    });
    slide.addText(m.role, {
      x: x + 0.1, y: 3.2, w: cardW - 0.2, h: 0.35,
      fontSize: 11, color: DS.color.secondary,
      fontFace: DS.font.body, align: "center", italic: true,
    });
    if (m.bio) {
      slide.addText(m.bio, {
        x: x + 0.1, y: 3.6, w: cardW - 0.2, h: 1.35,
        fontSize: _fs(m.bio, 10.5), color: DS.color.muted,
        fontFace: DS.font.body, align: "center",
        lineSpacingMultiple: 1.25,
      });
    }
  });
}

// ------------------------------------------------------------
//  17. STEPS / PROSES SLIDE
// ------------------------------------------------------------
/**
 * addStepsSlide(deck, {
 *   title, tag?,
 *   steps: [{ title, description? }, ...]   // max 5
 *   direction?   // "horizontal" | "vertical" (default: "horizontal")
 * })
 */
export function addStepsSlide(deck, { title, tag = "", steps = [], direction = "horizontal" } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Process");
  _footer(slide);
  _slideTitle(slide, title);

  const count = Math.min(steps.length, 5);

  if (direction === "horizontal") {
    const cardW   = 9.1 / count - 0.12;
    const startX  = 0.45;
    const stepColors = [DS.color.secondary, DS.color.accent, DS.color.primary, "F59E0B", "8B5CF6"];

    steps.slice(0, 5).forEach((s, i) => {
      const x = startX + i * (cardW + 0.12);
      const c = stepColors[i % stepColors.length];

      _card(slide, x, 1.4, cardW, 3.75, DS.color.light);

      // Nomor
      slide.addShape("oval", {
        x: x + cardW / 2 - 0.38, y: 1.55, w: 0.76, h: 0.76,
        fill: { color: c }, line: { type: "none" },
        shadow: _shadow(),
      });
      slide.addText(String(i + 1), {
        x: x + cardW / 2 - 0.38, y: 1.55, w: 0.76, h: 0.76,
        fontSize: 22, bold: true, color: DS.color.white,
        fontFace: DS.font.heading, align: "center", valign: "middle",
      });

      // Panah ke kanan (kecuali item terakhir)
      if (i < count - 1) {
        slide.addText("›", {
          x: x + cardW + 0.0, y: 2.65, w: 0.12, h: 0.4,
          fontSize: 20, color: DS.color.border, bold: true,
          fontFace: DS.font.heading, align: "center",
        });
      }

      slide.addText(s.title, {
        x: x + 0.1, y: 2.45, w: cardW - 0.2, h: 0.55,
        fontSize: _fs(s.title, 13), bold: true, color: DS.color.primary,
        fontFace: DS.font.heading, align: "center",
      });

      if (s.description) {
        slide.addText(s.description, {
          x: x + 0.1, y: 3.05, w: cardW - 0.2, h: 1.9,
          fontSize: _fs(s.description, 11), color: DS.color.muted,
          fontFace: DS.font.body, align: "center",
          lineSpacingMultiple: 1.3,
        });
      }
    });
  } else {
    // Vertical
    const stepH  = 3.9 / count - 0.08;
    const startY = 1.4;
    const stepColors = [DS.color.secondary, DS.color.accent, DS.color.primary, "F59E0B", "8B5CF6"];

    steps.slice(0, 5).forEach((s, i) => {
      const y = startY + i * (stepH + 0.08);
      const c = stepColors[i % stepColors.length];

      _card(slide, 0.45, y, 9.1, stepH, DS.color.white);

      // Nomor
      slide.addShape("oval", {
        x: 0.6, y: y + stepH / 2 - 0.28, w: 0.56, h: 0.56,
        fill: { color: c }, line: { type: "none" },
      });
      slide.addText(String(i + 1), {
        x: 0.6, y: y + stepH / 2 - 0.28, w: 0.56, h: 0.56,
        fontSize: 16, bold: true, color: DS.color.white,
        fontFace: DS.font.heading, align: "center", valign: "middle",
      });

      slide.addText(s.title, {
        x: 1.35, y: y + 0.1, w: 3.5, h: 0.4,
        fontSize: _fs(s.title, 14), bold: true, color: DS.color.primary,
        fontFace: DS.font.heading,
      });

      if (s.description) {
        slide.addText(s.description, {
          x: 1.35, y: y + 0.45, w: 7.85, h: stepH - 0.55,
          fontSize: _fs(s.description, 12), color: DS.color.muted,
          fontFace: DS.font.body, lineSpacingMultiple: 1.25,
        });
      }
    });
  }
}

// ------------------------------------------------------------
//  18. ICON GRID SLIDE (fitur / keunggulan)
// ------------------------------------------------------------
/**
 * addIconGridSlide(deck, {
 *   title, tag?,
 *   items: [{ icon, title, description? }, ...]   // max 6
 *   columns?  // 2 | 3 (default: 3)
 * })
 * icon: emoji atau simbol teks pendek
 */
export function addIconGridSlide(deck, { title, tag = "", items = [], columns = 3 } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag || "Features");
  _footer(slide);
  _slideTitle(slide, title);

  const cols    = Math.min(columns, 3);
  const count   = Math.min(items.length, 6);
  const rows    = Math.ceil(count / cols);
  const cardW   = 9.1 / cols - 0.12;
  const cardH   = 3.75 / rows - 0.1;
  const startX  = 0.45;
  const startY  = 1.38;
  const iconColors = [DS.color.secondary, DS.color.accent, DS.color.primary, "F59E0B", "EF4444", "8B5CF6"];

  items.slice(0, 6).forEach((item, i) => {
    const col = i % cols;
    const row = Math.floor(i / cols);
    const x   = startX + col * (cardW + 0.12);
    const y   = startY + row * (cardH + 0.1);
    const c   = iconColors[i % iconColors.length];

    _card(slide, x, y, cardW, cardH, DS.color.white);

    // Icon circle
    slide.addShape("oval", {
      x: x + 0.15, y: y + cardH / 2 - 0.32, w: 0.64, h: 0.64,
      fill: { color: c }, line: { type: "none" },
    });
    slide.addText(item.icon || "★", {
      x: x + 0.15, y: y + cardH / 2 - 0.32, w: 0.64, h: 0.64,
      fontSize: 20, color: DS.color.white,
      fontFace: DS.font.body, align: "center", valign: "middle",
    });

    slide.addText(item.title, {
      x: x + 0.9, y: y + 0.12, w: cardW - 1.05, h: 0.42,
      fontSize: _fs(item.title, 13), bold: true, color: DS.color.primary,
      fontFace: DS.font.heading,
    });

    if (item.description) {
      slide.addText(item.description, {
        x: x + 0.9, y: y + 0.52, w: cardW - 1.05, h: cardH - 0.65,
        fontSize: _fs(item.description, 11.5), color: DS.color.muted,
        fontFace: DS.font.body, lineSpacingMultiple: 1.25,
      });
    }
  });
}

// ------------------------------------------------------------
//  19. AGENDA / TABLE OF CONTENTS SLIDE
// ------------------------------------------------------------
/**
 * addAgendaSlide(deck, {
 *   title?,
 *   sections: [{ number?, title, duration? }, ...]
 * })
 */
export function addAgendaSlide(deck, { title = "Agenda", sections = [] } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, "Agenda");
  _footer(slide);
  _slideTitle(slide, title);

  const count  = Math.min(sections.length, 7);
  const itemH  = 3.75 / count;

  sections.slice(0, 7).forEach((s, i) => {
    const y = 1.42 + i * itemH;
    const isEven = i % 2 === 0;

    // Zebra stripe
    if (isEven) {
      slide.addShape("rect", {
        x: 0.45, y, w: 9.1, h: itemH - 0.05,
        fill: { color: DS.color.light }, line: { type: "none" },
      });
    }

    // Nomor
    const numText = s.number ?? String(i + 1).padStart(2, "0");
    slide.addText(numText, {
      x: 0.55, y, w: 0.65, h: itemH - 0.05,
      fontSize: 16, bold: true, color: DS.color.secondary,
      fontFace: DS.font.heading, valign: "middle",
    });

    // Separator
    slide.addShape("rect", {
      x: 1.2, y: y + itemH * 0.2, w: 0.04, h: itemH * 0.6,
      fill: { color: DS.color.border }, line: { type: "none" },
    });

    slide.addText(s.title, {
      x: 1.35, y, w: 7, h: itemH - 0.05,
      fontSize: _fs(s.title, 15), color: DS.color.text,
      fontFace: DS.font.body, valign: "middle",
    });

    if (s.duration) {
      slide.addText(s.duration, {
        x: 8.35, y, w: 1.2, h: itemH - 0.05,
        fontSize: 11, color: DS.color.muted, italic: true,
        fontFace: DS.font.body, valign: "middle", align: "right",
      });
    }
  });
}

// ------------------------------------------------------------
//  20. PARAGRAPH / BODY TEXT SLIDE (teks panjang)
// ------------------------------------------------------------
/**
 * addParagraphSlide(deck, {
 *   title, tag?,
 *   paragraphs: string | string[],
 *   pullQuote?    // kutipan highlight di samping
 * })
 */
export function addParagraphSlide(deck, { title, tag = "", paragraphs = "", pullQuote = "" } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag);
  _footer(slide);
  _slideTitle(slide, title);

  const hasPull = !!pullQuote;
  const bodyW   = hasPull ? 6.0 : 9.1;

  const paraArr = Array.isArray(paragraphs) ? paragraphs : [paragraphs];
  const fullText = paraArr.join("\n\n");

  slide.addText(fullText, {
    x: 0.45, y: 1.35, w: bodyW, h: 3.9,
    fontSize: _fs(fullText, 14), color: DS.color.text,
    fontFace: DS.font.body, lineSpacingMultiple: 1.5, valign: "top",
  });

  if (hasPull) {
    // Pull quote card
    _card(slide, 6.65, 1.35, 2.9, 3.9, DS.color.light);
    _cardAccent(slide, 6.65, 1.35, 3.9, DS.color.accent);
    slide.addText("\u201C", {
      x: 6.75, y: 1.4, w: 0.5, h: 0.6,
      fontSize: 40, color: DS.color.accent,
      fontFace: DS.font.heading,
    });
    slide.addText(pullQuote, {
      x: 6.8, y: 1.95, w: 2.6, h: 2.7,
      fontSize: _fs(pullQuote, 14), italic: true,
      color: DS.color.primary, fontFace: DS.font.body,
      lineSpacingMultiple: 1.4,
    });
  }
}

// ------------------------------------------------------------
//  21. CLOSING / THANK YOU SLIDE
// ------------------------------------------------------------
/**
 * addClosingSlide(deck, {
 *   title?,          // default: "Thank You"
 *   message?,
 *   contactItems?,   // [{ icon, text }, ...]
 *   ctaLabel?,       // tombol CTA
 *   ctaUrl?
 * })
 */
export function addClosingSlide(deck, {
  title = "Thank You",
  message = "",
  contactItems = [],
  ctaLabel = "",
  ctaUrl = "",
} = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.primary };

  // Background ornamen
  slide.addShape("oval", {
    x: 7.5, y: -1, w: 4.5, h: 4.5,
    fill: { color: DS.color.secondary }, line: { type: "none" }, transparency: 75,
  });
  slide.addShape("oval", {
    x: -1.5, y: 3.5, w: 4, h: 4,
    fill: { color: DS.color.accent }, line: { type: "none" }, transparency: 80,
  });

  slide.addText(title, {
    x: 0.5, y: 0.9, w: 9, h: 1.5,
    fontSize: _fs(title, 52), bold: true, color: DS.color.white,
    fontFace: DS.font.heading, align: "center",
  });

  if (message) {
    slide.addText(message, {
      x: 1, y: 2.5, w: 8, h: 0.8,
      fontSize: _fs(message, 17), color: "CADCFC",
      fontFace: DS.font.body, align: "center",
    });
  }

  // Contact items
  if (contactItems.length > 0) {
    const startX = (10 - contactItems.length * 2.8) / 2;
    contactItems.forEach((c, i) => {
      const x = startX + i * 2.8;
      slide.addText(`${c.icon}  ${c.text}`, {
        x, y: 3.6, w: 2.6, h: 0.45,
        fontSize: 12, color: "7EAAFF",
        fontFace: DS.font.body, align: "center",
      });
    });
  }

  // CTA
  if (ctaLabel) {
    slide.addShape("rect", {
      x: 3.5, y: 4.5, w: 3, h: 0.55,
      fill: { color: DS.color.accent }, line: { type: "none" },
      shadow: _shadow(),
    });
    slide.addText(ctaLabel, {
      x: 3.5, y: 4.5, w: 3, h: 0.55,
      fontSize: 14, bold: true, color: DS.color.dark,
      fontFace: DS.font.heading, align: "center", valign: "middle",
      hyperlink: ctaUrl ? { url: ctaUrl } : undefined,
    });
  }
}

// ------------------------------------------------------------
//  22. CONTENT + SIDEBAR SLIDE
// ------------------------------------------------------------
/**
 * addSidebarSlide(deck, {
 *   title, tag?,
 *   body: string | string[],
 *   sidebarTitle?,
 *   sidebarItems: string[],   // daftar singkat di sidebar
 *   sidebarColor?
 * })
 */
export function addSidebarSlide(deck, { title, tag = "", body = "", sidebarTitle = "", sidebarItems = [], sidebarColor } = {}) {
  const slide = deck.addSlide();
  slide.background = { color: DS.color.white };
  _header(slide, tag);
  _footer(slide);
  _slideTitle(slide, title);

  // Sidebar kanan
  const sideX = 7.3;
  slide.addShape("rect", {
    x: sideX, y: 0.38, w: 2.7, h: 5.07,
    fill: { color: sidebarColor || DS.color.primary }, line: { type: "none" },
  });

  if (sidebarTitle) {
    slide.addText(sidebarTitle, {
      x: sideX + 0.15, y: 0.55, w: 2.4, h: 0.42,
      fontSize: 12, bold: true, color: DS.color.accent,
      fontFace: DS.font.heading,
    });
  }

  sidebarItems.slice(0, 8).forEach((item, i) => {
    slide.addText(`• ${item}`, {
      x: sideX + 0.15, y: 1.05 + i * 0.52, w: 2.4, h: 0.48,
      fontSize: 11, color: "CADCFC",
      fontFace: DS.font.body, valign: "middle",
    });
  });

  // Body
  const bodyArr = Array.isArray(body) ? body : [body];
  slide.addText(
    bodyArr.map((line, idx) => ({
      text: String(line),
      options: {
        bullet: bodyArr.length > 1,
        breakLine: idx < bodyArr.length - 1,
        paraSpaceAfter: 5,
      },
    })),
    {
      x: 0.45, y: 1.35, w: 6.65, h: 3.85,
      fontSize: _fs(bodyArr.join(" "), 14), color: DS.color.text,
      fontFace: DS.font.body, lineSpacingMultiple: 1.45,
    }
  );
}

// ------------------------------------------------------------
//  SAVE
// ------------------------------------------------------------
/**
 * saveDeck(deck, fileName)
 * Simpan file .pptx
 */
export async function saveDeck(deck, fileName = "presentation.pptx") {
  await deck.writeFile({ fileName });
  console.log(`✅  Saved: ${fileName}`);
}

// ============================================================
//  EXAMPLE USAGE
//  (Uncomment & jalankan dengan: node --experimental-vm-modules ppt-template.js)
//  atau buat file baru dan import dari sini
// ============================================================

/*

import {
  createDeck, saveDeck,
  addCoverSlide, addSectionDivider, addAgendaSlide,
  addBulletSlide, addTwoColumnSlide, addParagraphSlide,
  addQuoteSlide, addStatSlide, addTimelineSlide,
  addCodeSlide, addTableSlide,
  addImageSlide, addImageTextSlide,
  addChartBarSlide, addChartLineSlide, addChartPieSlide,
  addComparisonSlide, addTeamSlide, addStepsSlide,
  addIconGridSlide, addSidebarSlide, addClosingSlide,
} from './ppt-template.js';

const deck = createDeck({ title: "Product Launch 2025", author: "Tim Produk", theme: "midnight" });

addCoverSlide(deck, {
  title: "Peluncuran Produk 2025",
  subtitle: "Strategi & Roadmap Tahunan",
  date: "Januari 2025",
  presenter: "Tim Produk",
});

addAgendaSlide(deck, {
  title: "Agenda Hari Ini",
  sections: [
    { title: "Overview Perusahaan",       duration: "10 menit" },
    { title: "Analisis Pasar",            duration: "15 menit" },
    { title: "Roadmap Produk",            duration: "20 menit" },
    { title: "Demo & Live Preview",       duration: "15 menit" },
    { title: "Q&A",                       duration: "10 menit" },
  ],
});

addSectionDivider(deck, { number: "01", title: "Overview", description: "Gambaran umum perusahaan dan pencapaian." });

addStatSlide(deck, {
  title: "Pencapaian 2024",
  stats: [
    { value: "2.4M",   label: "Pengguna Aktif",  color: "3B5BDB" },
    { value: "98%",    label: "Uptime SLA",       color: "00C2A8" },
    { value: "4.8★",   label: "Rating App Store", color: "F59E0B" },
    { value: "+127%",  label: "Revenue YoY",      color: "22C55E" },
  ],
});

addBulletSlide(deck, {
  title: "Fitur Unggulan",
  tag: "Product",
  bullets: [
    { text: "Real-time Collaboration",    subText: "Edit bersama dengan latensi < 50ms" },
    { text: "AI-Powered Suggestions",     subText: "Model terlatih dengan 10M+ dataset" },
    { text: "Enterprise Security",        subText: "SOC2 Type II certified, E2E encryption" },
    { text: "Seamless Integrations",      subText: "200+ koneksi ke tools populer" },
  ],
});

addTimelineSlide(deck, {
  title: "Roadmap 2025",
  events: [
    { year: "Q1", label: "Beta Launch",    description: "Rilis ke 1.000 early adopters" },
    { year: "Q2", label: "GA Release",     description: "Publik & App Store" },
    { year: "Q3", label: "AI Features",    description: "Modul AI generatif" },
    { year: "Q4", label: "Enterprise",     description: "Tier korporat & SSO" },
  ],
});

addChartBarSlide(deck, {
  title: "Revenue per Kuartal",
  labels: ["Q1", "Q2", "Q3", "Q4"],
  series: [
    { name: "2023", values: [120, 145, 160, 190] },
    { name: "2024", values: [200, 240, 280, 320] },
  ],
});

addCodeSlide(deck, {
  title: "Integrasi API — Contoh Cepat",
  language: "JavaScript",
  code: `const client = new ProductSDK({ apiKey: process.env.API_KEY });

const result = await client.analyze({
  text: "Halo dunia!",
  options: { language: "id", sentiment: true },
});

console.log(result.sentiment); // { score: 0.92, label: "positive" }`,
  description: "Integrasi hanya butuh 3 baris kode. SDK tersedia untuk JS, Python, Go, dan Ruby.",
});

addClosingSlide(deck, {
  title: "Terima Kasih!",
  message: "Pertanyaan? Kami siap membantu.",
  contactItems: [
    { icon: "✉", text: "hello@product.id" },
    { icon: "🌐", text: "product.id" },
  ],
  ctaLabel: "Coba Gratis 30 Hari",
  ctaUrl: "https://product.id/trial",
});

await saveDeck(deck, "product-launch-2025.pptx");

*/
