// The look of a slide's text as a layout's placeholder states it: every level's paragraph and run properties, written in
// full, since a placeholder takes what it leaves out from the master, whose look no slide of a hand-drawn deck shows.
import type { FontRef } from "@agentic-office/contracts";
import { colorXml } from "../deck-write/class-look.ts";
import {
  effectiveBody,
  effectivePara,
  effectiveRun,
  writtenColor,
  type DeckModel,
  type EffectivePara,
  type EffectiveRun,
} from "../pml/index.ts";
import { paragraphText } from "../pieces/members.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { IN, type Seen } from "./seen.ts";

interface Level {
  readonly para: EffectivePara;
  readonly run: EffectiveRun;
  readonly fill: string;
  readonly spacing: number | undefined;
  /** The mark's own colour, size and face, as the paragraph writes them. */
  readonly mark: string;
  /** Which way its words run, where the paragraph states it: a master may run its lists right to left. */
  readonly way: string;
}

const MARKS = /<(?:\w+:)?(buClrTx|buClr|buSzTx|buSzPct|buSzPts|buFontTx|buFont)\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?\1>)/gu;

/** The paragraph of each level that says the most, with its look. */
function levelsOf(deck: DeckModel, t: XmlTokens, s: Seen, a: string): Map<number, Level> {
  const at = { piece: [s.at] };
  const most = new Map<number, { n: number; i: number }>();
  const paragraphs = s.piece.text?.paragraphs ?? [];
  paragraphs.forEach((p, i) => {
    const n = paragraphText(p).trim().length;
    if (n > (most.get(p.level)?.n ?? 0)) most.set(p.level, { n, i });
  });
  const out = new Map<number, Level>();
  for (const [level, { i }] of most) {
    const p = paragraphs[i];
    const texts = (p?.runs ?? []).map((r, k) => ({ k, n: r.kind === "text" || r.kind === "field" ? r.text.trim().length : 0 }));
    const k = texts.sort((x, y) => y.n - x.n)[0]?.k ?? 0;
    const props = p?.runs[k];
    const color = writtenColor(deck, s.slide, at, i, k);
    const src = p === undefined ? "" : t.source.slice(p.src.from, p.src.to);
    const own = /^<[^>]*>\s*<(?:\w+:)?pPr\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?pPr>)/u.exec(src)?.[1] ?? "";
    out.set(level, {
      para: effectivePara(deck, s.slide, at, i),
      run: effectiveRun(deck, s.slide, at, i, k),
      fill: color === null ? "" : colorXml(a, color),
      spacing: props !== undefined && props.kind !== "math" ? props.props.spacing : undefined,
      mark: (own.match(MARKS) ?? []).join(""),
      way: /^<[^>]*>\s*<(?:\w+:)?pPr\b[^>]*?(\srtl="[^"]*")/u.exec(src)?.[1] ?? "",
    });
  }
  return out;
}

const faceName = (ref: FontRef): string => ("theme" in ref ? `+${ref.theme === "major" ? "mj" : "mn"}-${ref.script}` : ref.name);
const spacingXml = (a: string, el: string, s: EffectivePara["before"]): string =>
  `<${a}${el}>${"pct" in s ? `<${a}spcPct val="${Math.round(s.pct * 1000)}"/>` : `<${a}spcPts val="${Math.round(s.pts * 100)}"/>`}</${a}${el}>`;

function bulletXml(a: string, b: EffectivePara["bullet"], mark: string): string {
  if (b.kind === "char") {
    const face = mark.includes("buFont") || b.font === null ? "" : `<${a}buFont typeface="${escapeAttribute(faceName(b.font))}"/>`;
    return `${mark}${face}<${a}buChar char="${escapeAttribute(b.char)}"/>`;
  }
  return b.kind === "auto" ? `${mark}<${a}buAutoNum type="${b.scheme}"/>` : `<${a}buNone/>`;
}

function levelXml(a: string, n: number, l: Level, scale: number): string {
  const { para, run } = l;
  const size = Math.round((run.sizePt * scale) / 0.5) * 50;
  const attrs = [
    `sz="${size}" b="${run.bold ? 1 : 0}" i="${run.italic ? 1 : 0}" cap="${run.caps}"`,
    ...(l.spacing === undefined ? [] : [`spc="${l.spacing}"`]),
  ].join(" ");
  const face = `<${a}latin typeface="${escapeAttribute(faceName(run.fontRef))}"/>`;
  return (
    `<${a}lvl${n}pPr marL="${para.marL}" indent="${para.indent}" algn="${para.align}"${l.way}>` +
    `${spacingXml(a, "lnSpc", para.lineSpacing)}${spacingXml(a, "spcBef", para.before)}${spacingXml(a, "spcAft", para.after)}` +
    `${bulletXml(a, para.bullet, l.mark)}<${a}defRPr ${attrs}>${l.fill}${face}</${a}defRPr></${a}lvl${n}pPr>`
  );
}

/** The level under `l`, which the deck's slides show nowhere: indented, a little smaller, marked. */
function under(l: Level): Level {
  const step = 0.25 * IN;
  const bullet = l.para.bullet.kind === "none" ? { kind: "char" as const, char: "•", font: { name: "Arial" } } : l.para.bullet;
  const marL = l.para.marL + step + (l.para.bullet.kind === "none" ? 0 : Math.max(0, -l.para.indent - step));
  const sizePt = l.run.sizePt <= 12 ? l.run.sizePt : Math.max(12, l.run.sizePt - 2);
  return { ...l, para: { ...l.para, bullet, marL: marL as EffectivePara["marL"], indent: -step as EffectivePara["indent"] }, run: { ...l.run, sizePt, bold: false } };
}

/** The a:lstStyle that gives a placeholder the look of the piece's words, `levels` deep. */
export function listStyle(deck: DeckModel, t: XmlTokens, s: Seen, a: string, levels: number): string {
  const own = levelsOf(deck, t, s, a);
  const fit = effectiveBody(deck, s.slide, s.piece).autofit;
  const scale = fit?.kind === "shrink" ? (fit.fontScale ?? 100) / 100 : 1;
  let last = own.get(1) ?? [...own.values()][0];
  if (last === undefined) return `<${a}lstStyle/>`;
  const out: string[] = [];
  for (let n = 1; n <= levels; n++) {
    last = own.get(n) ?? (n === 1 ? last : under(last));
    out.push(levelXml(a, n, last, scale));
  }
  return `<${a}lstStyle>${out.join("")}</${a}lstStyle>`;
}

/** The a:bodyPr of the placeholder: the piece's insets, anchor, direction and columns, its words shrinking to fit. */
export function bodyXml(deck: DeckModel, s: Seen, a: string, anchor?: "b"): string {
  const b = effectiveBody(deck, s.slide, s.piece);
  const vert = b.vert === null || b.vert === "horz" ? "" : ` vert="${escapeAttribute(b.vert)}"`;
  const cols = (b.columns ?? 1) > 1 ? ` numCol="${b.columns}" spcCol="${b.columnGap ?? 0}"` : "";
  const { l, t, r, b: under } = b.insets;
  return `<${a}bodyPr${vert} wrap="square" lIns="${l}" tIns="${t}" rIns="${r}" bIns="${under}"${cols} anchor="${anchor ?? b.anchor ?? "t"}"><${a}normAutofit/></${a}bodyPr>`;
}
