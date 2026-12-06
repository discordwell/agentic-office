// Text bodies (ECMA-376 Part 1): a:bodyPr, a:lstStyle, paragraphs with a:pPr, runs with a:rPr, breaks and fields.
// Only what the file states is kept; the resolver gives the rest.
import { elements } from "../../reference/xml.ts";
import { colorIn } from "./color.ts";
import type {
  Autofit,
  BodyProps,
  Bullet,
  ListStyle,
  ParagraphRead,
  ParaProps,
  RunProps,
  RunRead,
  Spacing,
  TextBodyRead,
} from "./model.ts";
import { at, flag, int, kid, NS, rid, textOf, type XElement } from "./xml.ts";

const A = NS.a;
const CAPS = new Set(["none", "small", "all"]);
const ALIGN = new Set(["l", "ctr", "r", "just", "dist"]);
const ANCHOR = new Set(["t", "ctr", "b", "just", "dist"]);

function face(el: XElement | undefined, local: string): string | undefined {
  const f = kid(el, A, local);
  return f === undefined ? undefined : (at(f, "typeface") ?? "");
}

/** a:rPr, a:defRPr or a:endParaRPr. */
export function runProps(el: XElement | undefined): RunProps {
  if (el === undefined) return {};
  const caps = at(el, "cap");
  const fill = kid(el, A, "solidFill");
  const link = kid(el, A, "hlinkClick");
  const props: Record<string, unknown> = {
    latin: face(el, "latin"),
    ea: face(el, "ea"),
    cs: face(el, "cs"),
    size: int(at(el, "sz")),
    bold: flag(at(el, "b")),
    italic: flag(at(el, "i")),
    underline: at(el, "u"),
    strike: at(el, "strike"),
    caps: caps !== undefined && CAPS.has(caps) ? caps : undefined,
    color: fill === undefined ? undefined : (colorIn(fill) ?? undefined),
    spacing: int(at(el, "spc")),
    baseline: int(at(el, "baseline")),
    link:
      link === undefined
        ? undefined
        : { rel: rid(link) ?? null, action: at(link, "action") ?? null },
  };
  return Object.fromEntries(Object.entries(props).filter(([, v]) => v !== undefined)) as RunProps;
}

function spacing(el: XElement | undefined): Spacing | undefined {
  if (el === undefined) return undefined;
  const pct = int(at(kid(el, A, "spcPct"), "val"));
  if (pct !== undefined) return { pct: pct / 1000 };
  const pts = int(at(kid(el, A, "spcPts"), "val"));
  return pts === undefined ? undefined : { pts: pts / 100 };
}

function bullet(el: XElement): Bullet | undefined {
  for (const c of elements(el)) {
    if (c.uri !== A) continue;
    if (c.local === "buNone") return { kind: "none" };
    if (c.local === "buChar")
      return { kind: "char", char: at(c, "char") ?? "", font: face(el, "buFont") ?? null };
    if (c.local === "buAutoNum")
      return { kind: "auto", scheme: at(c, "type") ?? "", start: int(at(c, "startAt")) ?? 1 };
    if (c.local === "buBlip") return { kind: "picture" };
  }
  return undefined;
}

/** a:pPr or a:lvlNpPr. */
export function paraProps(el: XElement | undefined): ParaProps {
  if (el === undefined) return {};
  const align = at(el, "algn");
  const def = kid(el, A, "defRPr");
  const props: Record<string, unknown> = {
    align: align !== undefined && ALIGN.has(align) ? align : undefined,
    marL: int(at(el, "marL")),
    indent: int(at(el, "indent")),
    lineSpacing: spacing(kid(el, A, "lnSpc")),
    before: spacing(kid(el, A, "spcBef")),
    after: spacing(kid(el, A, "spcAft")),
    bullet: bullet(el),
    defRun: def === undefined ? undefined : runProps(def),
  };
  return Object.fromEntries(Object.entries(props).filter(([, v]) => v !== undefined)) as ParaProps;
}

/** a:lstStyle, p:titleStyle, p:bodyStyle, p:otherStyle, p:notesStyle or p:defaultTextStyle. */
export function listStyle(el: XElement | undefined): ListStyle | null {
  if (el === undefined) return null;
  const out = new Map<number, ParaProps>();
  for (const c of elements(el)) {
    if (c.uri !== A) continue;
    if (c.local === "defPPr") out.set(0, paraProps(c));
    const m = /^lvl([1-9])pPr$/.exec(c.local);
    if (m !== null) out.set(Number(m[1]), paraProps(c));
  }
  return out;
}

function autofit(el: XElement): Autofit | undefined {
  if (kid(el, A, "noAutofit") !== undefined) return { kind: "none" };
  if (kid(el, A, "spAutoFit") !== undefined) return { kind: "grow" };
  const n = kid(el, A, "normAutofit");
  if (n === undefined) return undefined;
  const scale = int(at(n, "fontScale"));
  const red = int(at(n, "lnSpcReduction"));
  return {
    kind: "shrink",
    fontScale: scale === undefined ? null : scale / 1000,
    lnSpcReduction: red === undefined ? null : red / 1000,
  };
}

export function bodyProps(el: XElement | undefined): BodyProps {
  if (el === undefined) return {};
  const wrap = at(el, "wrap");
  const anchor = at(el, "anchor");
  const props: Record<string, unknown> = {
    wrap: wrap === "none" || wrap === "square" ? wrap : undefined,
    lIns: int(at(el, "lIns")),
    tIns: int(at(el, "tIns")),
    rIns: int(at(el, "rIns")),
    bIns: int(at(el, "bIns")),
    anchor: anchor !== undefined && ANCHOR.has(anchor) ? anchor : undefined,
    vert: at(el, "vert"),
    numCol: int(at(el, "numCol")),
    spcCol: int(at(el, "spcCol")),
    autofit: autofit(el),
    warp: at(kid(el, A, "prstTxWarp"), "prst"),
  };
  return Object.fromEntries(Object.entries(props).filter(([, v]) => v !== undefined)) as BodyProps;
}

const tText = (el: XElement): string => {
  const t = kid(el, A, "t");
  return t === undefined ? "" : textOf(t);
};

function runs(p: XElement): RunRead[] {
  const out: RunRead[] = [];
  for (const c of elements(p)) {
    if (c.uri === A && c.local === "r")
      out.push({ kind: "text", text: tText(c), props: runProps(kid(c, A, "rPr")) });
    else if (c.uri === A && c.local === "br")
      out.push({ kind: "break", props: runProps(kid(c, A, "rPr")) });
    else if (c.uri === A && c.local === "fld")
      out.push({
        kind: "field",
        type: at(c, "type") ?? "",
        text: tText(c),
        props: runProps(kid(c, A, "rPr")),
      });
    else if (c.local === "m" || c.local === "AlternateContent")
      out.push({ kind: "math", text: textOf(c) });
  }
  return out;
}

export function paragraph(p: XElement): ParagraphRead {
  const pPr = kid(p, A, "pPr");
  const end = kid(p, A, "endParaRPr");
  const lvl = int(at(pPr, "lvl")) ?? 0;
  return {
    level: Math.min(9, Math.max(1, lvl + 1)),
    props: paraProps(pPr),
    runs: runs(p),
    end: end === undefined ? null : runProps(end),
  };
}

/** p:txBody, a:txBody or p:txBody inside a notes placeholder. */
export function textBody(el: XElement | undefined): TextBodyRead | null {
  if (el === undefined) return null;
  return {
    bodyPr: bodyProps(kid(el, A, "bodyPr")),
    lstStyle: listStyle(kid(el, A, "lstStyle")),
    paragraphs: elements(el)
      .filter((c) => c.uri === A && c.local === "p")
      .map(paragraph),
  };
}

/** The text a reader sees in a paragraph: runs and fields, a break as a newline, math as its text. */
export function paragraphText(p: ParagraphRead): string {
  return p.runs.map((r) => (r.kind === "break" ? "\n" : r.text)).join("");
}
