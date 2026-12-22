// DrawingML text (ECMA-376 Part 1): a text body's a:bodyPr, its a:lstStyle and its paragraphs, each with its a:pPr,
// runs, breaks, fields and equations. Only what the file states is read; inherit.ts resolves the rest. What a
// paragraph's own a:pPr states for its text (a:defRPr) is read as stated by each of its runs that leaves it out, and by
// its end mark: PowerPoint and LibreOffice draw it so, over the shape's list style.
import type { ColorValue, FontRef } from "@agentic-office/contracts";
import type { Emu, PartName } from "@agentic-office/types";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { firstColor } from "./color.ts";
import type {
  Autofit,
  BodyProps,
  Bullet,
  ListStyle,
  ParagraphModel,
  ParaProps,
  RunModel,
  RunProps,
  Spacing,
  TextBody,
} from "./model.ts";
import { A, A14, attr, bool, int, isEl, kid, MC, R, nsAttr, spanOf } from "./xml.ts";

const ALIGN: ReadonlySet<string> = new Set(["l", "ctr", "r", "just", "dist"]);
const ANCHOR: ReadonlySet<string> = new Set(["t", "ctr", "b", "just", "dist"]);

/** "+mj-lt" is the theme's major Latin face; any other typeface is a name. */
export function fontRef(typeface: string | undefined): FontRef | undefined {
  if (typeface === undefined || typeface === "") return undefined;
  const m = /^\+(mj|mn)-(lt|ea|cs)$/u.exec(typeface);
  if (m === null) return { name: typeface };
  return { theme: m[1] === "mj" ? "major" : "minor", script: m[2] as "lt" | "ea" | "cs" };
}

/** ST_TextFontScalePercentOrPercentString and its kin: 62500, or "62.5%". In percent. */
export function percent(v: string | undefined): number | null {
  if (v === undefined) return null;
  const s = v.trim();
  if (s.endsWith("%")) {
    const n = Number(s.slice(0, -1));
    return Number.isFinite(n) ? n : null;
  }
  const n = int(s);
  return n === null ? null : n / 1000;
}

function emuAttr(t: XmlTokens, el: number, name: string): Emu | null {
  return int(attr(t, el, name)) as Emu | null;
}

function fillColor(t: XmlTokens, el: number): ColorValue | undefined {
  const solid = kid(t, el, "solidFill", A);
  return solid === undefined ? undefined : (firstColor(t, solid) ?? undefined);
}

/** The a:hlinkClick an a:rPr or a p:cNvPr holds. */
export function linkOf(t: XmlTokens, el: number): RunProps["link"] {
  const h = kid(t, el, "hlinkClick", A);
  if (h === undefined) return undefined;
  return { rel: nsAttr(t, h, R, "id") ?? null, action: attr(t, h, "action") ?? null };
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

/** The defined entries only, so an absent property stays absent under exactOptionalPropertyTypes. */
function defined<T extends object>(o: { readonly [K in keyof T]: T[K] | undefined }): T {
  const out: Partial<Mutable<T>> = {};
  for (const [k, v] of Object.entries(o))
    if (v !== undefined) (out as Record<string, unknown>)[k] = v;
  return out as T;
}

const CAPS: ReadonlySet<string> = new Set(["none", "small", "all"]);

/** CT_TextCharacterProperties: a:rPr, a:defRPr or a:endParaRPr. */
export function runProps(t: XmlTokens, el: number | undefined): RunProps {
  if (el === undefined) return {};
  const b = attr(t, el, "b");
  const i = attr(t, el, "i");
  const cap = attr(t, el, "cap");
  return defined<RunProps>({
    font: fontRef(face(t, el, "latin")),
    ea: fontRef(face(t, el, "ea")),
    cs: fontRef(face(t, el, "cs")),
    size: int(attr(t, el, "sz")) ?? undefined,
    bold: b === undefined ? undefined : bool(b, false),
    italic: i === undefined ? undefined : bool(i, false),
    underline: attr(t, el, "u"),
    strike: attr(t, el, "strike"),
    caps: cap !== undefined && CAPS.has(cap) ? (cap as RunProps["caps"]) : undefined,
    color: fillColor(t, el),
    spacing: int(attr(t, el, "spc")) ?? undefined,
    baseline: int(attr(t, el, "baseline")) ?? undefined,
    link: linkOf(t, el),
  });
}

function face(t: XmlTokens, el: number, name: string): string | undefined {
  const f = kid(t, el, name, A);
  return f === undefined ? undefined : attr(t, f, "typeface");
}

function spacing(t: XmlTokens, el: number | undefined): Spacing | undefined {
  if (el === undefined) return undefined;
  const p = kid(t, el, "spcPct", A);
  if (p !== undefined) {
    const v = percent(attr(t, p, "val"));
    return v === null ? undefined : { pct: v };
  }
  const pts = kid(t, el, "spcPts", A);
  const v = pts === undefined ? null : int(attr(t, pts, "val"));
  return v === null ? undefined : { pts: v / 100 };
}

function bullet(t: XmlTokens, el: number): Bullet | undefined {
  if (kid(t, el, "buNone", A) !== undefined) return { kind: "none" };
  const ch = kid(t, el, "buChar", A);
  if (ch !== undefined) {
    const f = kid(t, el, "buFont", A);
    return {
      kind: "char",
      char: attr(t, ch, "char") ?? "",
      font: f === undefined ? null : (fontRef(attr(t, f, "typeface")) ?? null),
    };
  }
  const auto = kid(t, el, "buAutoNum", A);
  if (auto !== undefined)
    return {
      kind: "auto",
      scheme: attr(t, auto, "type") ?? "arabicPeriod",
      start: int(attr(t, auto, "startAt")) ?? 1,
    };
  return kid(t, el, "buBlip", A) === undefined ? undefined : { kind: "picture" };
}

/** a:buClr's colour, or a:buClrTx's: the words' own. */
function markColor(t: XmlTokens, el: number): ColorValue | "text" | undefined {
  if (kid(t, el, "buClrTx", A) !== undefined) return "text";
  const own = kid(t, el, "buClr", A);
  return own === undefined ? undefined : (firstColor(t, own) ?? undefined);
}

/** CT_TextParagraphProperties: a:pPr, or a level of a list style. */
export function paraProps(t: XmlTokens, el: number | undefined): ParaProps {
  if (el === undefined) return {};
  const algn = attr(t, el, "algn");
  const def = kid(t, el, "defRPr", A);
  return defined<ParaProps>({
    align: algn !== undefined && ALIGN.has(algn) ? (algn as ParaProps["align"]) : undefined,
    rtl: attr(t, el, "rtl") === undefined ? undefined : bool(attr(t, el, "rtl"), false),
    marL: emuAttr(t, el, "marL") ?? undefined,
    indent: emuAttr(t, el, "indent") ?? undefined,
    lineSpacing: spacing(t, kid(t, el, "lnSpc", A)),
    before: spacing(t, kid(t, el, "spcBef", A)),
    after: spacing(t, kid(t, el, "spcAft", A)),
    bullet: bullet(t, el),
    markColor: markColor(t, el),
    defRun: def === undefined ? undefined : runProps(t, def),
  });
}

/** a:lstStyle, p:titleStyle, p:defaultTextStyle and their kin: a:defPPr is level 0, a:lvlNpPr level N. */
export function listStyle(t: XmlTokens, el: number | undefined): ListStyle | null {
  if (el === undefined) return null;
  const out = new Map<number, ParaProps>();
  for (const c of childElements(t, el)) {
    const name = localName(tagName(t, c));
    const m = /^lvl([1-9])pPr$/u.exec(name);
    if (name === "defPPr" && isEl(t, c, name, A)) out.set(0, paraProps(t, c));
    else if (m !== null && isEl(t, c, name, A)) out.set(Number(m[1]), paraProps(t, c));
  }
  return out;
}

function autofit(t: XmlTokens, el: number): Autofit | null {
  if (kid(t, el, "noAutofit", A) !== undefined) return { kind: "none" };
  if (kid(t, el, "spAutoFit", A) !== undefined) return { kind: "grow" };
  const n = kid(t, el, "normAutofit", A);
  if (n === undefined) return null;
  return {
    kind: "shrink",
    fontScale: percent(attr(t, n, "fontScale")),
    lnSpcReduction: percent(attr(t, n, "lnSpcReduction")),
  };
}

const EMPTY_BODY: BodyProps = {
  wrap: null,
  insets: { l: null, t: null, r: null, b: null },
  anchor: null,
  vert: null,
  columns: null,
  columnGap: null,
  autofit: null,
  warp: null,
};

export function bodyProps(t: XmlTokens, el: number | undefined): BodyProps {
  if (el === undefined) return EMPTY_BODY;
  const wrap = attr(t, el, "wrap");
  const anchor = attr(t, el, "anchor");
  const warp = kid(t, el, "prstTxWarp", A);
  return {
    wrap: wrap === "none" || wrap === "square" ? wrap : null,
    insets: {
      l: emuAttr(t, el, "lIns"),
      t: emuAttr(t, el, "tIns"),
      r: emuAttr(t, el, "rIns"),
      b: emuAttr(t, el, "bIns"),
    },
    anchor: anchor !== undefined && ANCHOR.has(anchor) ? (anchor as BodyProps["anchor"]) : null,
    vert: attr(t, el, "vert") ?? null,
    columns: int(attr(t, el, "numCol")),
    columnGap: emuAttr(t, el, "spcCol"),
    autofit: autofit(t, el),
    warp: warp === undefined ? null : (attr(t, warp, "prst") ?? null),
  };
}

function alternateRuns(t: XmlTokens, part: PartName, el: number, def?: RunProps): RunModel[] {
  const choice = childElements(t, el).find((c) => isEl(t, c, "Choice", MC));
  if (choice !== undefined && kid(t, choice, "m", A14) !== undefined)
    return [{ kind: "math", src: spanOf(t, part, el) }];
  const fallback = kid(t, el, "Fallback", MC);
  return fallback === undefined ? [] : runsOf(t, part, fallback, def);
}

/** What a run or an end mark states: its own properties over its paragraph's a:defRPr, whose link is no run's. */
function statedRun(own: RunProps, def: RunProps | undefined): RunProps {
  if (def === undefined) return own;
  const { link: _, ...look } = def;
  return { ...look, ...own };
}

function runsOf(t: XmlTokens, part: PartName, el: number, def?: RunProps): RunModel[] {
  const out: RunModel[] = [];
  const propsOf = (c: number): RunProps => statedRun(runProps(t, kid(t, c, "rPr", A)), def);
  for (const c of childElements(t, el)) {
    const src = spanOf(t, part, c);
    if (isEl(t, c, "r", A)) {
      const text = kid(t, c, "t", A);
      const props = propsOf(c);
      out.push({ kind: "text", text: text === undefined ? "" : textContent(t, text), props, src });
    } else if (isEl(t, c, "br", A)) out.push({ kind: "break", props: propsOf(c), src });
    else if (isEl(t, c, "fld", A)) {
      const text = kid(t, c, "t", A);
      out.push({
        kind: "field",
        type: attr(t, c, "type") ?? "",
        text: text === undefined ? "" : textContent(t, text),
        props: propsOf(c),
        src,
      });
    } else if (isEl(t, c, "m", A14)) out.push({ kind: "math", src });
    else if (isEl(t, c, "AlternateContent", MC)) out.push(...alternateRuns(t, part, c, def));
  }
  return out;
}

export function paragraph(t: XmlTokens, part: PartName, el: number): ParagraphModel {
  const pPr = kid(t, el, "pPr", A);
  const lvl = pPr === undefined ? null : int(attr(t, pPr, "lvl"));
  const end = kid(t, el, "endParaRPr", A);
  const props = paraProps(t, pPr);
  const def = props.defRun;
  return {
    level: Math.min(9, Math.max(1, (lvl ?? 0) + 1)),
    props,
    runs: runsOf(t, part, el, def),
    end: end === undefined && def === undefined ? null : statedRun(runProps(t, end), def),
    src: spanOf(t, part, el),
  };
}

/** p:txBody, or a table cell's a:txBody. */
export function textBody(t: XmlTokens, part: PartName, el: number): TextBody {
  return {
    bodyPr: bodyProps(t, kid(t, el, "bodyPr", A)),
    lstStyle: listStyle(t, kid(t, el, "lstStyle", A)),
    paragraphs: childElements(t, el)
      .filter((c) => isEl(t, c, "p", A))
      .map((p) => paragraph(t, part, p)),
    src: spanOf(t, part, el),
  };
}
