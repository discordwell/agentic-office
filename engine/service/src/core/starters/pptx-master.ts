// The deck starter's theme, master and notes master, for one of the themes of pptx-themes.ts. The master holds the
// title, text, date, footer and slide-number placeholders and the text styles: titles in the theme's heading face
// at 32 pt in dk2, text in Calibri at 24, 20, 18 and 16 pt with accent1 bullets. Every box is a whole number of EMU
// on a 0.6 in side margin of the 13.33 × 7.50 in slide. Its p:hf turns the slide number on, and the footer when the
// deck has one: a new slide takes them from its layout.
import { escapeText } from "../xml/escape.ts";
import type { DeckThemeSpec } from "./pptx-themes.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const PML_NS: string = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`;

export const SLIDE_W = 12_192_000;
export const SLIDE_H = 6_858_000;
/** EMU per inch, the side margin every content layout keeps, and the width inside it. */
export const IN = 914_400;
export const SIDE = 548_640;
export const FULL: number = SLIDE_W - 2 * SIDE;

export interface StarterBox {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
/** A box at `x` and `y` inches from the top left, `w` EMU wide and `h` inches high. */
export const box = (x: number, y: number, w: number, h: number): StarterBox => ({
  x: Math.round(x * IN),
  y: Math.round(y * IN),
  w,
  h: Math.round(h * IN),
});
/** A box given wholly in inches. */
export const inches = (x: number, y: number, w: number, h: number): StarterBox =>
  box(x, y, Math.round(w * IN), h);

/**
 * A content slide's title, two lines of 32 pt, top-anchored so every title starts on one line; the content starts
 * right under the second, so that a title of one line leaves no wide gap over it.
 */
export const TITLE: StarterBox = box(0.6, 0.48, FULL, 1.12);
export const CONTENT_Y = 1.65;
export const CONTENT_H = 4.9;
export const BODY: StarterBox = box(0.6, CONTENT_Y, FULL, CONTENT_H);
const FOOTER_Y = 6.88;
export const FOOTERS: Readonly<Record<"dt" | "ftr" | "sldNum", StarterBox>> = {
  dt: inches(8.93, FOOTER_Y, 2.4, 0.35),
  ftr: inches(0.6, FOOTER_Y, 8.0, 0.35),
  sldNum: inches(11.53, FOOTER_Y, 1.2, 0.35),
};

export const fill = (slot: string): string =>
  `<a:solidFill><a:schemeClr val="${slot}"/></a:solidFill>`;
/** A footer's grey: the text colour at two thirds. */
const GREY =
  '<a:solidFill><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill>';

export interface RunLook {
  readonly size: number;
  readonly slot: string;
  readonly font: "+mj" | "+mn";
  readonly bold?: boolean;
  /** Capitals and spacing in hundredths of a point, for a kicker line. */
  readonly caps?: boolean;
  readonly spc?: number;
  /** The colour of the marks of a list typed in it; the master's when not given. */
  readonly mark?: string;
}
export const run = (r: RunLook): string =>
  `<a:defRPr sz="${r.size}"${r.bold === true ? ' b="1"' : ""}${r.caps === true ? ' cap="all"' : ""}` +
  `${r.spc === undefined ? "" : ` spc="${r.spc}"`} kern="1200">${r.slot === "grey" ? GREY : fill(r.slot)}` +
  `<a:latin typeface="${r.font}-lt"/><a:ea typeface="${r.font}-ea"/><a:cs typeface="${r.font}-cs"/></a:defRPr>`;
/** A level's list marks in a theme colour. */
export const markClr = (slot: string): string =>
  `<a:buClr><a:schemeClr val="${slot}"/></a:buClr>`;
const LINES = '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc>';
const before = (pt: number): string => `<a:spcBef><a:spcPts val="${pt * 100}"/></a:spcBef>`;

/** Body levels 1 to 9: indent by level, an accent1 bullet that alternates, sizes 24, 20, 18, then 16 pt. */
function bodyLevels(): string {
  return Array.from({ length: 9 }, (_, i) => {
    const size = [2400, 2000, 1800][i] ?? 1600;
    const char = i % 2 === 0 ? "•" : "–";
    return (
      `<a:lvl${i + 1}pPr marL="${228_600 + i * 457_200}" indent="-228600" algn="l">${before(i === 0 ? 14 : 7)}` +
      `${markClr("accent1")}<a:buFont typeface="Arial"/><a:buChar char="${char}"/>` +
      `${run({ size, slot: "tx1", font: "+mn" })}</a:lvl${i + 1}pPr>`
    );
  }).join("");
}

function txStyles(t: DeckThemeSpec): string {
  const title = run({ size: 3200, slot: "tx2", font: "+mj", bold: t.bold });
  return [
    "<p:txStyles>",
    `<p:titleStyle><a:lvl1pPr algn="l">${LINES}${before(0)}<a:buNone/>${title}</a:lvl1pPr></p:titleStyle>`,
    `<p:bodyStyle>${bodyLevels()}</p:bodyStyle>`,
    `<p:otherStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr><a:lvl1pPr>${run({ size: 1800, slot: "tx1", font: "+mn" })}</a:lvl1pPr></p:otherStyle>`,
    "</p:txStyles>",
  ].join("");
}

export const xfrm = (b: StarterBox): string =>
  `<a:xfrm><a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.w}" cy="${b.h}"/></a:xfrm>`;
const prompt = (text: string, level = 0): string =>
  `<a:p>${level === 0 ? "" : `<a:pPr lvl="${level}"/>`}<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p>`;
export const TITLE_PROMPT: string = prompt("Click to edit Master title style");
export const TEXT_PROMPT: string = prompt("Click to edit Master text styles");
export const BODY_PROMPT: string = [
  "Click to edit Master text styles",
  "Second level",
  "Third level",
]
  .map((t, i) => prompt(t, i))
  .join("");
const field = (type: string, id: string, shown: string): string =>
  `<a:p><a:fld id="${id}" type="${type}"><a:rPr lang="en-US"/><a:t>${shown}</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>`;

/**
 * A placeholder of a layout or the master, with its prompt text. A band carries a geometry: PowerPoint draws no fill
 * on a layout placeholder without one, and LibreOffice draws it either way.
 */
export interface StarterPh {
  readonly id: number;
  readonly name: string;
  /** p:ph's attributes as written. */
  readonly ph: string;
  readonly box: StarterBox;
  readonly anchor?: "t" | "b" | "ctr";
  /** A fill slot behind the text, with 0.2 in insets at the sides. */
  readonly band?: string;
  /** The text's insets at the sides, in EMU, where they are not the master's or, on it, PowerPoint's own 0.1 in. */
  readonly sides?: number;
  readonly lst?: string;
  readonly text: string;
}
const BAND_SIDES = 182_880;
function bodyPr(p: StarterPh): string {
  const anchor = p.anchor === undefined ? "" : ` anchor="${p.anchor}"`;
  const sides = p.band === undefined ? p.sides : BAND_SIDES;
  const insets = sides === undefined ? "" : ` lIns="${sides}" rIns="${sides}"`;
  return `<a:bodyPr${insets}${anchor}/>`;
}
export const phXml = (p: StarterPh): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${p.id}" name="${p.name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph ${p.ph}/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(p.box)}${p.band === undefined ? "" : `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill(p.band)}`}</p:spPr>` +
  `<p:txBody>${bodyPr(p)}<a:lstStyle>${p.lst ?? ""}</a:lstStyle>${p.text}</p:txBody></p:sp>`;

/** A shape of the design, drawn on every slide of its layout: a filled rectangle with no line and no text. */
export const artXml = (id: number, name: string, b: StarterBox, slot: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>` +
  `<p:spPr>${xfrm(b)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill(slot)}<a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;

/** A tile of a cover's graphic, drawn on every slide of its layout: a rounded square in a theme colour, `mods` its tint. */
export const tileXml = (id: number, b: StarterBox, slot: string, mods = ""): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Cover Tile ${id}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>` +
  `<p:spPr>${xfrm(b)}<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 12000"/></a:avLst></a:prstGeom>` +
  `<a:solidFill><a:schemeClr val="${slot}">${mods}</a:schemeClr></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;

/** One plain level: no bullet or indent, in a size, a colour, a face and an alignment. */
export const plain = (r: RunLook, algn: "ctr" | "l" | "r" = "l"): string =>
  `<a:lvl1pPr marL="0" indent="0" algn="${algn}"><a:spcBef><a:spcPts val="0"/></a:spcBef>${r.mark === undefined ? "" : markClr(r.mark)}<a:buNone/>${run(r)}</a:lvl1pPr>`;

/** The date, footer and slide-number placeholders, ids from `id`, as the master and each content layout hold them;
 * the footer's text is the deck's footer, or empty. `slot` is their text's colour: grey, or light on a dark slide. */
export function footerPhs(id: number, footer: string | null, slot = "grey"): StarterPh[] {
  const footerLook = (algn: "l" | "r"): string => plain({ size: 1000, slot, font: "+mn" }, algn);
  return [
    {
      id,
      name: "Date Placeholder",
      ph: 'type="dt" sz="half" idx="10"',
      box: FOOTERS.dt,
      anchor: "ctr",
      lst: footerLook("r"),
      text: field("datetimeFigureOut", "{6A3C1F2E-0B5D-4C8A-9E21-7D4F3B2A1C10}", "1/1/2027"),
    },
    {
      id: id + 1,
      name: "Footer Placeholder",
      ph: 'type="ftr" sz="quarter" idx="11"',
      box: FOOTERS.ftr,
      anchor: "ctr",
      lst: footerLook("l"),
      text:
        footer === null
          ? '<a:p><a:endParaRPr lang="en-US"/></a:p>'
          : `<a:p><a:r><a:rPr lang="en-US"/><a:t>${escapeText(footer)}</a:t></a:r></a:p>`,
    },
    {
      id: id + 2,
      name: "Slide Number Placeholder",
      ph: 'type="sldNum" sz="quarter" idx="12"',
      box: FOOTERS.sldNum,
      anchor: "ctr",
      lst: footerLook("r"),
      text: field("slidenum", "{2B7E4D1A-6C3F-4E9B-8A52-1F0D9C3E7B44}", "‹#›"),
    },
  ];
}

/** The group every spTree opens with. */
export const TREE_HEAD: string =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const CLR_MAP =
  'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';

/** The master: its title, text and footer placeholders on white, its layouts as rId1 to rIdN, then the theme. */
export function masterXml(t: DeckThemeSpec, layouts: number, footer: string | null): string {
  const ids = Array.from(
    { length: layouts },
    (_, i) => `<p:sldLayoutId id="${2_147_483_649 + i}" r:id="rId${i + 1}"/>`,
  );
  // No inset at the sides: words, and a bullet, start where a table, a card and a band do, and the title's mark.
  const flush: readonly StarterPh[] = [
    {
      id: 2,
      name: "Title Placeholder 1",
      ph: 'type="title"',
      box: TITLE,
      anchor: "t",
      text: TITLE_PROMPT,
    },
    { id: 3, name: "Text Placeholder 2", ph: 'type="body" idx="1"', box: BODY, text: BODY_PROMPT },
    ...footerPhs(4, footer),
  ];
  const hf = `<p:hf hdr="0"${footer === null ? ' ftr="0"' : ""} dt="0"/>`;
  return (
    `<p:sldMaster ${PML_NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>` +
    `<p:spTree>${TREE_HEAD}${flush.map((p) => phXml({ ...p, sides: 0 })).join("")}</p:spTree></p:cSld><p:clrMap ${CLR_MAP}/>` +
    `<p:sldLayoutIdLst>${ids.join("")}</p:sldLayoutIdLst>${hf}${txStyles(t)}</p:sldMaster>`
  );
}

/** The notes master, so a slide's notes can be written: the slide image above the notes text. */
export function notesMasterXml(): string {
  const image =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>' +
    '<p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="685800"/><a:ext cx="5943600" cy="3343275"/></a:xfrm></p:spPr></p:sp>';
  const notes = phXml({
    id: 3,
    name: "Notes Placeholder 2",
    ph: 'type="body" sz="quarter" idx="3"',
    box: { x: 685_800, y: 4_343_400, w: 5_486_400, h: 4_114_800 },
    text: TEXT_PROMPT,
  });
  return (
    `<p:notesMaster ${PML_NS}><p:cSld><p:spTree>${TREE_HEAD}${image}${notes}</p:spTree></p:cSld>` +
    `<p:clrMap ${CLR_MAP}/><p:notesStyle><a:lvl1pPr>${run({ size: 1200, slot: "tx1", font: "+mn" })}</a:lvl1pPr></p:notesStyle></p:notesMaster>`
  );
}
