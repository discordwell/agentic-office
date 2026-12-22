// Generated decks for the deck folder's tests (the generator's matrix, no case's file), with a fault planted where a
// test needs a file that holds one before any save.
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  relationshipsPartOf,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import {
  findDeck,
  generateDeck,
  writePptx,
  type GPiece,
  type GRun,
} from "@agentic-office/bench/generator/pptx";

/** A deck of the generator's matrix by its id, as bytes. */
export function generatedDeck(id: string): Uint8Array {
  const spec = findDeck(id)?.spec;
  if (spec === undefined) throw new Error(`${id} is not in the generator's matrix`);
  return generateDeck(spec).pptx;
}

const placeholder = (
  name: string,
  type: "title" | "dt" | "ftr" | "sldNum",
  idx: number,
  run: GRun,
): GPiece => ({ kind: "shape", name, ph: { type, idx }, body: { paras: [{ runs: [run] }] } });

/**
 * One slide whose date, footer and slide-number placeholders state no look but the date's own 10 pt, on the
 * generator's master that writes its footers as PowerPoint does (12 pt; the date left, the footer centred, the number
 * right; the face from the theme's minor font, Calibri), with no slide-number field in the layout's placeholder.
 */
export const footerDeck = (): Uint8Array =>
  writePptx({
    title: "Footers",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "22304A",
        lt2: "E7E6E6",
        accent1: "1F4E79",
        accent2: "C55A11",
        accent3: "70AD47",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "A5A5A5",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Cambria",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title and Content",
        pieces: [
          placeholder("Title 1", "title", 0, { text: "Findings" }),
          placeholder("Date Placeholder 3", "dt", 10, { text: "December 2026", size: 10 }),
          placeholder("Footer Placeholder 4", "ftr", 11, { text: "Confidential draft" }),
          placeholder("Slide Number Placeholder 5", "sldNum", 12, { text: "1", field: "slidenum" }),
        ],
      },
    ],
    charts: [],
    media: [],
    footerStyles: true,
  });

/** XML parts of the deck, chosen from the deck's model, each rewritten by `edit`; every one must change. */
export function partsRewritten(
  bytes: Uint8Array,
  partsOf: (deck: DeckModel) => readonly PartName[],
  edit: (xml: string, part: PartName) => string,
): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(`the deck does not open: ${opened.refusal.reason}`);
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error(`the deck does not read: ${deck.refusal.reason}`);
  const parts = partsOf(deck.model);
  if (parts.length === 0) throw new Error("the deck has no such part");
  const texts = parts.map((part) => {
    const read = partXml(opened.doc, part);
    if (read === undefined || !read.ok) throw new Error(`${part} is not an XML part`);
    const text = edit(read.xml.text, part);
    if (text === read.xml.text) throw new Error(`${part} was left as it was`);
    return { part, text };
  });
  const r = replaceParts(opened.doc, texts);
  if (!r.ok) throw new Error(`the parts were not replaced: ${r.refusal.reason}`);
  return savePackage(r.doc);
}

/** The deck with no table style, as many programs write one, whose first table then brings its own. */
export function withoutTableStyles(bytes: Uint8Array): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  const part = "/ppt/tableStyles.xml" as PartName;
  if (!opened.ok || partXml(opened.doc, part) === undefined) return bytes;
  return partsRewritten(bytes, () => [part], (xml) => xml.replace(/<a:tblStyle [\s\S]*<\/a:tblStyle>/u, ""));
}

/** One XML part of the deck rewritten by `edit`, the part chosen from the deck's model. */
const rewritten = (
  bytes: Uint8Array,
  partOf: (deck: DeckModel) => PartName | undefined,
  edit: (xml: string) => string,
): Uint8Array =>
  partsRewritten(
    bytes,
    (d) => {
      const part = partOf(d);
      return part === undefined ? [] : [part];
    },
    edit,
  );

/**
 * The deck with its first notes slide's relationship back to its slide taken out, so the slide points at its notes
 * and the notes do not point back: a file some exporters write.
 */
export const notesBackLinkCut = (bytes: Uint8Array): Uint8Array =>
  rewritten(
    bytes,
    (d) => {
      const notes = d.slides.find((s) => s.notes !== null)?.notes?.part;
      return notes === undefined ? undefined : relationshipsPartOf(notes);
    },
    (xml) => xml.replace(/<Relationship [^>]*relationships\/slide"[^>]*\/>/u, ""),
  );

const SHOW =
  '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';

/** The deck's first chart with a data label of its own words on its first series' point `point` (from 1). */
export const chartLabelOn = (bytes: Uint8Array, point: number, words: string): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.kept.find((k) => k.kind === "chart")?.part,
    (xml) =>
      xml.replace(
        '<c:invertIfNegative val="0"/>',
        `<c:invertIfNegative val="0"/><c:dLbls><c:dLbl><c:idx val="${point - 1}"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${words}</a:t></a:r></a:p></c:rich></c:tx>${SHOW}</c:dLbl>${SHOW.replace('<c:showVal val="1"/>', '<c:showVal val="0"/>')}</c:dLbls>`,
      ),
  );

/** Slide n with every run of its first text body (its title, in the generator's decks) in `lang`. */
export const langOn = (bytes: Uint8Array, n: number, lang: string): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) => {
      const from = xml.indexOf("<p:txBody>");
      const to = xml.indexOf("</p:txBody>", from);
      const body = xml
        .slice(from, to)
        .replace(
          /<a:rPr\b([^>]*?)\s*(\/?)>/gu,
          (_, attrs: string, close: string) =>
            `<a:rPr${attrs.replace(/\slang="[^"]*"/u, "")} lang="${lang}"${close}>`,
        );
      return `${xml.slice(0, from)}${body}${xml.slice(to)}`;
    },
  );

/** Slide n's first table with its first body row's first cell holding its paragraph twice: "Words ¶ Words". */
export const cellParasOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) => {
      const row = xml.indexOf("<a:tr", xml.indexOf("<a:tr") + 1);
      const from = xml.indexOf("<a:p>", row);
      const to = xml.indexOf("</a:p>", from) + "</a:p>".length;
      const para = xml.slice(from, to);
      return `${xml.slice(0, to)}${para}${xml.slice(to)}`;
    },
  );

const EMU = 914_400;
const emu = (inches: number): number => Math.round(inches * EMU);
const rect = (id: number, x: number, words: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Step ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${6 * EMU}"/><a:ext cx="${1.5 * EMU}" cy="${0.5 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${words}</a:t></a:r></a:p></p:txBody></p:sp>`;

const rule = (id: number, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Rule ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${4 * EMU}"/><a:ext cx="${emu(0.01)}" cy="${2 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="999999"/></a:solidFill></p:spPr></p:sp>`;

/** Slide n with a group of three thin rules with no text, x 1.00, 3.25 and 5.50 in, 0.01 × 2.00 in, at y 4.00 in. */
export const ruleRowOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="910" name="Rules"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${EMU}" y="${4 * EMU}"/><a:ext cx="${emu(4.51)}" cy="${2 * EMU}"/><a:chOff x="${EMU}" y="${4 * EMU}"/><a:chExt cx="${emu(4.51)}" cy="${2 * EMU}"/></a:xfrm></p:grpSpPr>${rule(911, 1)}${rule(912, 3.25)}${rule(913, 5.5)}</p:grpSp></p:spTree>`,
      ),
  );

/**
 * Slide n with a group of three boxes "One", "Two" and "Three", 1.50 × 0.50 in at x 1.00, 3.25 and 5.50 in and y 6.00
 * in, and a mark of another size inside their span: 0.30 × 0.20 in at x 4.00 y 6.60 in.
 */
export const markedRowOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="920" name="Marked row"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${EMU}" y="${6 * EMU}"/><a:ext cx="${6 * EMU}" cy="${emu(0.8)}"/><a:chOff x="${EMU}" y="${6 * EMU}"/><a:chExt cx="${6 * EMU}" cy="${emu(0.8)}"/></a:xfrm></p:grpSpPr>${rect(921, 1, "One")}${rect(922, 3.25, "Two")}${rect(923, 5.5, "Three")}<p:sp><p:nvSpPr><p:cNvPr id="924" name="Mark"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${4 * EMU}" y="${emu(6.6)}"/><a:ext cx="${emu(0.3)}" cy="${emu(0.2)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="999999"/></a:solidFill></p:spPr></p:sp></p:grpSp></p:spTree>`,
      ),
  );

/**
 * Slide n with a text box whose run is set in Cambria, 0.37 pt tighter, in a body whose autofit takes 20% off its line
 * spacing: x 1.00 y 6.00 w 4.00 h 0.60 in, "Set in another face".
 */
export const runLookOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="930" name="Face"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${6 * EMU}"/><a:ext cx="${4 * EMU}" cy="${emu(0.6)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr><a:normAutofit fontScale="85000" lnSpcReduction="20000"/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800" spc="-37"><a:latin typeface="Cambria"/></a:rPr><a:t>Set in another face</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>`,
      ),
  );

/**
 * Slide n with a text box 0.05 in from the left edge, its default inset 0.10 in, holding "Hanging bullet" after a
 * bullet: by default the bullet hangs 0.25 in left of its words (marL 0.25, indent -0.25 in).
 */
export const hangingBulletOn = (
  bytes: Uint8Array,
  n: number,
  o: { readonly marL: number; readonly indent: number } = { marL: 0.25, indent: -0.25 },
): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="940" name="Hanging"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(0.05)}" y="${3 * EMU}"/><a:ext cx="${4 * EMU}" cy="${EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr marL="${emu(o.marL)}" indent="${emu(o.indent)}"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-US" sz="1800"/><a:t>Hanging bullet</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>`,
      ),
  );

/** Slide n's first table with no header row marked. */
export const unmarkedTableOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) => xml.replace(/(<a:tblPr\b[^>]*?) firstRow="1"/u, "$1"),
  );

/**
 * Slide n's first table with no header row marked and no table style, so marking its header changes nothing drawn:
 * the generator's style sets a header row bold, which the engine's check of a write's effect refuses as unasked.
 */
export const plainTableOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml
        .replace(/(<a:tblPr\b[^>]*?) firstRow="1"/u, "$1")
        .replace(/<a:tableStyleId>[^<]*<\/a:tableStyleId>/u, ""),
  );

/** Slide n's first table in a frame 1.00 in taller than it was. */
export const tallTableOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        /(<p:graphicFrame>[\s\S]*?<a:ext cx="\d+" cy=")(\d+)(")/u,
        (_, a: string, cy: string, b: string) => `${a}${Number(cy) + EMU}${b}`,
      ),
  );

/** The deck's first master drawing a filled band 0.90 in high across the slide from y 6.60 in, behind every slide. */
export const masterBandOn = (bytes: Uint8Array): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.masters[0]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="990" name="Band"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="${emu(6.6)}"/><a:ext cx="${emu(13.33)}" cy="${emu(0.9)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></p:spPr></p:sp></p:spTree>`,
      ),
  );

/**
 * The deck's first master drawing the deck's first image, 2.00 × 1.00 in at x 11.00 y 0.20 in, behind every slide; the
 * master's relationships name the image as rIdLogo.
 */
export const masterPictureOn = (bytes: Uint8Array): Uint8Array =>
  rewritten(
    rewritten(
      bytes,
      (d) => {
        const m = d.masters[0];
        return m === undefined ? undefined : relationshipsPartOf(m.part);
      },
      (xml) =>
        xml.replace(
          "</Relationships>",
          '<Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>',
        ),
    ),
    (d) => d.masters[0]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:pic><p:nvPicPr><p:cNvPr id="991" name="Logo"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${emu(11)}" y="${emu(0.2)}"/><a:ext cx="${2 * EMU}" cy="${EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree>`,
      ),
  );

/**
 * Slide n with a group of three boxes of one size at equal steps along one line, holding "One", "Two" and "Three": x
 * `x0`, x0 + 2.25 and x0 + 4.50 in, 1.50 × 0.50 in each, at y 6.00 in, so the row spans x0 to x0 + 6.00 in.
 */
export const rowGroupOn = (bytes: Uint8Array, n: number, x0 = 1): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="900" name="Row"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${emu(x0)}" y="${6 * EMU}"/><a:ext cx="${6 * EMU}" cy="${0.5 * EMU}"/><a:chOff x="${emu(x0)}" y="${6 * EMU}"/><a:chExt cx="${6 * EMU}" cy="${0.5 * EMU}"/></a:xfrm></p:grpSpPr>${rect(901, x0, "One")}${rect(902, x0 + 2.25, "Two")}${rect(903, x0 + 4.5, "Three")}</p:grpSp></p:spTree>`,
      ),
  );

/** Slide n's first shape with an alt-text title (p:cNvPr title) of `title`. */
export const altTitleOn = (bytes: Uint8Array, n: number, title: string): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(/(<p:sp>\s*<p:nvSpPr>\s*<p:cNvPr\b[^>]*?)(\s*\/?>)/u, `$1 title="${title}"$2`),
  );

/** Slide n's first run of text set bold on the run itself. */
export const boldRunOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        /<a:r>\s*<a:rPr\b([^>]*?)(\/?)>/u,
        (_, attrs: string, close: string) =>
          `<a:r><a:rPr${attrs.replace(/\sb="[^"]*"/u, "")} b="1"${close}>`,
      ),
  );

/**
 * Slide n's first table with its first row's first cell merged across two columns, its second row's first cell
 * filled white at half its lightness (lumMod 50%, drawn 808080) and its second cell filled bg1 at half its lightness.
 */
export const cellLooksOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) => {
      const fill = (color: string): string =>
        `<a:tcPr><a:solidFill>${color}</a:solidFill></a:tcPr>`;
      const [first = "", second = "", ...rest] = xml.split("</a:tr>");
      return [
        first.replace("<a:tc>", '<a:tc gridSpan="2">').replace("<a:tc>", '<a:tc hMerge="1">'),
        second
          .replace("<a:tcPr/>", fill('<a:srgbClr val="FFFFFF"><a:lumMod val="50000"/></a:srgbClr>'))
          .replace(
            "<a:tcPr/>",
            fill('<a:schemeClr val="bg1"><a:lumMod val="50000"/></a:schemeClr>'),
          ),
        ...rest,
      ].join("</a:tr>");
    },
  );

/**
 * Slide n with a shape holding 18 pt words set in `face`, x 1.00 y `y` w 1.60 h 0.70 in with the default insets: unless
 * given, "Line breaks here" in two lines ("Line breaks" and "here" in Liberation Sans's widths) from y + 0.05 to
 * y + 0.65 in. `prst` its preset shape, a text box unless given; `italic` sets the words in italic.
 */
export const faceBoxOn = (
  bytes: Uint8Array,
  n: number,
  o: {
    readonly id: number;
    readonly face: string;
    readonly y: number;
    readonly prst?: string;
    readonly words?: string;
    readonly italic?: boolean;
  },
): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="${o.id}" name="Face ${o.id}"/><p:cNvSpPr${o.prst === undefined ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${emu(o.y)}"/><a:ext cx="${emu(1.6)}" cy="${emu(0.7)}"/></a:xfrm><a:prstGeom prst="${o.prst ?? "rect"}"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"${o.italic === true ? ' i="1"' : ""}><a:latin typeface="${o.face}"/></a:rPr><a:t>${o.words ?? "Line breaks here"}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>`,
      ),
  );

/** Slide n with a bar of its own colour, 2E8B57, and no words: x 0.50 y 7.00 in, 12.33 × 0.20 in. */
export const barOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="960" name="Bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(0.5)}" y="${7 * EMU}"/><a:ext cx="${emu(12.33)}" cy="${emu(0.2)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E8B57"/></a:solidFill></p:spPr></p:sp></p:spTree>`,
      ),
  );

/** Slide n with a rectangle that draws nothing: no fill, no outline and no text, at x 1 y 1 in, 2.00 × 1.00 in. */
export const blankShapeOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:sp><p:nvSpPr><p:cNvPr id="950" name="Blank"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${EMU}"/><a:ext cx="${2 * EMU}" cy="${EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr></p:sp></p:spTree>`,
      ),
  );

/** A card with no fill and a figure over a label, its outline in its own a:ln or, as PowerPoint writes it, p:style's. */
const outlinedCard = (id: number, x: number, own: boolean): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Card ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(2.9)}"/><a:ext cx="${emu(2.8)}" cy="${emu(1.4)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:noFill/>${own ? '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>' : ""}</p:spPr>${own ? "" : '<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'}<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2800" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr><a:t>71%</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US" sz="1400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr><a:t>Volunteers who return</a:t></a:r></a:p></p:txBody></p:sp>`;

/**
 * Slide n with a group "Cards" of four cards drawn by their outline alone, no fill: 2.80 × 1.40 in at x 0.60, 3.70,
 * 6.80 and 9.90 in, y 2.90 in, so the group's box ends 4.30 in down. `own`: each outline in its own a:ln, else in
 * p:style's a:lnRef.
 */
export const outlinedCardsOn = (bytes: Uint8Array, n: number, own: boolean): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="980" name="Cards"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${emu(0.6)}" y="${emu(2.9)}"/><a:ext cx="${emu(12.1)}" cy="${emu(1.4)}"/><a:chOff x="${emu(0.6)}" y="${emu(2.9)}"/><a:chExt cx="${emu(12.1)}" cy="${emu(1.4)}"/></a:xfrm></p:grpSpPr>${[0.6, 3.7, 6.8, 9.9].map((x, i) => outlinedCard(981 + i, x, own)).join("")}</p:grpSp></p:spTree>`,
      ),
  );

/** Slide n with a level rule "Rule" across it at y 3.00 in, from x 0.60 to 12.70 in: a connector with a 1 pt line. */
export const levelRuleOn = (bytes: Uint8Array, n: number): Uint8Array =>
  rewritten(
    bytes,
    (d) => d.slides[n - 1]?.part,
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="990" name="Rule"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="${emu(0.6)}" y="${emu(3)}"/><a:ext cx="${emu(12.1)}" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></p:spPr></p:cxnSp></p:spTree>`,
      ),
  );
