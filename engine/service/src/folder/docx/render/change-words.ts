// A run's and a paragraph's tracked format change in the folder's words: each value as the recorded properties gave it
// and as the text has it now, both through its styles, as a reader saw it and sees it.
import { sameFace, scriptFont, scriptsTold, type Script } from "@agentic-office/contracts/marks";
import {
  borderOf,
  child,
  drawnIn,
  edgeOf,
  effectiveProps,
  mergePara,
  paragraphStyleName,
  readNumPr,
  readParaProps,
  readRunProps,
  styleParaProps,
  wVal,
  type Named,
  type ParaProps,
  type RunProps,
  type StyleSheet,
} from "../../../core/index.ts";
import { differing, named, onOff, turn, type Changed } from "./changed.ts";
import { ALIGNED, alignOf, borderWords } from "./look-words.ts";
import { indentWords } from "./own-para.ts";

const RUN_NAMES: Readonly<Record<string, string>> = {
  "w:caps": "all capitals",
  "w:smallCaps": "small capitals",
  "w:spacing": "letter spacing",
  "w:kern": "kerning",
  "w:position": "raised or lowered words",
  "w:w": "letter width",
  "w:shd": "shading",
  "w:bdr": "border",
  "w:u": "underline",
  "w:rFonts": "font",
  "w:lang": "language",
};
/** The properties the turns below tell; a difference in one that reads alike, as a double underline does, is named. */
const RUN_TOLD = {
  "w:b": ["b"],
  "w:i": ["i"],
  "w:u": ["u"],
  "w:strike": ["s"],
  "w:dstrike": ["dstrike"],
  "w:vertAlign": ["vert"],
  "w:vanish": ["vanish"],
  "w:color": ["color"],
  "w:sz": ["sz"],
  "w:highlight": ["highlight"],
  "w:lang": ["lang"],
} as const satisfies Readonly<Record<string, readonly (keyof RunProps)[]>>;
/** Properties of complex-script text only, and the style, which its own turn tells. */
const RUN_QUIET: ReadonlySet<string> = new Set(["w:rStyle", "w:bCs", "w:iCs", "w:szCs", "w:cs", "w:rtl"]);

const inkOf = (c: string | undefined): string =>
  c === undefined || c.toUpperCase() === "AUTO" || c === "000000" ? "auto" : c.toUpperCase();
const VERT = { sup: "superscript", sub: "subscript", base: "on the line" } as const;
const not = (on: boolean | undefined, word: string): string => (on === true ? word : `not ${word}`);

/** The typeface of the letters of each of `scripts`, once where they all turn alike. */
function fontTurns(was: RunProps, now: RunProps, scripts: readonly Script[]): string[] {
  const all = scripts.map((s) => ({ s, from: drawnIn(was, s) ?? "none", to: drawnIn(now, s) ?? "none" }));
  const [first] = all;
  const one = all.every((x) => sameFace(x.from, first?.from) && sameFace(x.to, first?.to));
  return (one ? all.slice(0, 1) : all).flatMap((x) => turn(x.from, x.to, one ? "font" : scriptFont(x.s)));
}

function runTurns(was: RunProps, now: RunProps, fonts: readonly string[]): string[] {
  const points = (p: RunProps): string => `${String(Number(p.sz ?? "20") / 2)} pt`;
  const flag = (k: "b" | "i" | "u" | "s" | "dstrike", word: string): string[] =>
    turn(not(was[k], word), not(now[k], word));
  return [
    ...fonts,
    ...turn(points(was), points(now)),
    ...flag("b", "bold"),
    ...flag("i", "italic"),
    ...flag("u", "underlined"),
    ...flag("s", "struck through"),
    ...flag("dstrike", "double struck through"),
    ...turn(VERT[was.vert ?? "base"], VERT[now.vert ?? "base"]),
    ...turn(was.vanish === true ? "hidden" : "shown", now.vanish === true ? "hidden" : "shown"),
    ...turn(inkOf(was.color), inkOf(now.color), "colour"),
    ...turn(was.highlight ?? "none", now.highlight ?? "none", "highlight"),
    ...turn(was.lang ?? "none", now.lang ?? "none", "lang"),
  ];
}

const styleName = (sheet: StyleSheet, id: string | null): string =>
  id === null ? "none" : (sheet.byId.get(id)?.name ?? id);

/**
 * What a run's, or a paragraph mark's, w:rPrChange at `change` changes, in a paragraph of style `pStyle`; `text`: the
 * run's words.
 */
export function runChanged(
  sheet: StyleSheet,
  n: Named,
  change: number,
  pStyle: string | null,
  text: string,
): Changed {
  const rPr = n.t.parent[change] ?? -1;
  const old = child(n, change, "w:rPr");
  const [now, was] = [readRunProps(n, rPr), readRunProps(n, old)];
  const [a, b] = [now, was].map((r) => effectiveProps(sheet, pStyle, r.rStyle, r.props)) as [RunProps, RunProps];
  const fonts = fontTurns(b, a, scriptsTold(text, a));
  const told = new Set([
    ...(fonts.length === 0 ? [] : ["w:rFonts"]),
    ...Object.entries(RUN_TOLD).flatMap(([name, keys]) => (keys.some((k) => a[k] !== b[k]) ? [name] : [])),
  ]);
  return {
    turns: [
      ...turn(styleName(sheet, was.rStyle), styleName(sheet, now.rStyle), "character style"),
      ...runTurns(b, a, fonts),
    ],
    names: named(
      differing(n, rPr, old).filter((d) => !RUN_QUIET.has(d)),
      RUN_NAMES,
      told,
    ),
  };
}

const PARA_NAMES: Readonly<Record<string, string>> = {
  "w:tabs": "tab stops",
  "w:pBdr": "border",
  "w:shd": "shading",
  "w:spacing": "spacing",
  "w:contextualSpacing": "space between paragraphs of one style",
  "w:widowControl": "widow control",
  "w:outlineLvl": "outline level",
  "w:suppressLineNumbers": "line numbers",
  "w:suppressAutoHyphens": "hyphenation",
  "w:framePr": "frame",
  "w:bidi": "text direction",
  "w:textAlignment": "text alignment on the line",
};
/** The properties a paragraph's turns tell. */
const PARA_TOLD: ReadonlySet<string> = new Set([
  "w:pStyle",
  "w:jc",
  "w:ind",
  "w:numPr",
  "w:keepNext",
  "w:keepLines",
  "w:pageBreakBefore",
  // The paragraph mark's own look has a change of its own, and a section's setup too.
  "w:rPr",
  "w:sectPr",
]);

const pt = (twips: number | undefined): string => `${String(Math.round((twips ?? 0) / 2) / 10)} pt`;
const lineWords = (p: ParaProps): string =>
  p.line === undefined || (p.lineRule ?? "auto") === "auto"
    ? String(Math.round(((p.line ?? 240) / 240) * 100) / 100)
    : `${p.lineRule === "exact" ? "exactly" : "at least"} ${pt(p.line)}`;
const alignWords = (p: ParaProps): string => {
  const align = alignOf(edgeOf(p.align ?? "left", p.bidi));
  return ALIGNED[align] ?? align;
};
const indentOf = (p: ParaProps): string => {
  const words = indentWords({ left: p.left ?? 0, first: p.first ?? 0 });
  return words.length === 0 ? "no indent" : words.join(" ");
};

/** The list a w:pPr puts its paragraph in: "no list", or its level there. */
function listWords(n: Named, pPr: number): string {
  const num = readNumPr(n, child(n, pPr, "w:numPr"));
  return num === null || (num.numId ?? 0) === 0 ? "no list" : `list level ${String((num.ilvl ?? 0) + 1)}`;
}

function listTurn(n: Named, now: number, was: number): string[] {
  const [a, b] = [listWords(n, now), listWords(n, was)];
  if (a !== b) return turn(b, a);
  const id = (pPr: number): number | null => readNumPr(n, child(n, pPr, "w:numPr"))?.numId ?? null;
  return a === "no list" || id(now) === id(was) ? [] : ["another list → this list"];
}

/** Each of a paragraph's own properties that differ, as its styles and it gave them and give them. */
function paraTurns(was: ParaProps, now: ParaProps, own: (k: keyof ParaProps) => boolean): string[] {
  const at = (keys: readonly (keyof ParaProps)[], turns: () => string[]): string[] =>
    keys.some(own) ? turns() : [];
  const edge = (p: ParaProps): string => borderWords(borderOf(p)) ?? "none";
  return [
    ...at(["align"], () => turn(alignWords(was), alignWords(now))),
    ...at(["left", "first"], () => turn(indentOf(was), indentOf(now))),
    ...at(["right"], () => turn(pt(was.right), pt(now.right), "right indent")),
    ...at(["before"], () => turn(pt(was.before), pt(now.before), "space before")),
    ...at(["after"], () => turn(pt(was.after), pt(now.after), "space after")),
    ...at(["line", "lineRule"], () => turn(lineWords(was), lineWords(now), "line spacing")),
    ...at(["keepNext"], () => onOff(was.keepNext, now.keepNext, "keep with next")),
    ...at(["keepLines"], () => onOff(was.keepLines, now.keepLines, "keep lines together")),
    ...at(["pageBreak"], () => onOff(was.pageBreak, now.pageBreak, "page break before")),
    ...at(["borders"], () => turn(edge(was), edge(now), "border")),
    ...at(["fill"], () => turn(was.fill ?? "none", now.fill ?? "none", "shading")),
  ];
}

/** What a paragraph's w:pPrChange at `change` changes. */
export function paragraphChanged(sheet: StyleSheet, n: Named, change: number): Changed {
  const pPr = n.t.parent[change] ?? -1;
  const old = child(n, change, "w:pPr");
  const read = (el: number): { readonly id: string | null; readonly own: ParaProps; readonly all: ParaProps } => {
    const style = child(n, el, "w:pStyle");
    const id = style < 0 ? null : (wVal(n, style) ?? null);
    const own = readParaProps(n, el);
    return { id, own, all: mergePara(styleParaProps(sheet, id), own) };
  };
  const [now, was] = [read(pPr), read(old)];
  const own = (k: keyof ParaProps): boolean => JSON.stringify(now.own[k]) !== JSON.stringify(was.own[k]);
  const turns = paraTurns(was.all, now.all, own);
  const told = new Set(PARA_TOLD);
  if (turns.some((t) => /^(?:space|line spacing)/u.test(t))) told.add("w:spacing");
  if (turns.some((t) => t.startsWith("border "))) told.add("w:pBdr");
  if (turns.some((t) => t.startsWith("shading "))) told.add("w:shd");
  return {
    turns: [
      ...turn(paragraphStyleName(sheet, was.id), paragraphStyleName(sheet, now.id), "style"),
      ...listTurn(n, pPr, old),
      ...turns,
    ],
    names: named(differing(n, pPr, old), PARA_NAMES, told),
  };
}

/** What a paragraph's numbering put in by a w:ins in its w:numPr, or changed by a w:numberingChange, changes. */
export function numberingChanged(n: Named, change: number): Changed {
  // w:numberingChange keeps the old number as a code no reader reads (ECMA-376 Part 1 17.13.5.23, w:original).
  if (n.name[change] !== "w:ins") return { turns: [], names: ["numbering"] };
  const pPr = n.t.parent[n.t.parent[change] ?? -1] ?? -1;
  return { turns: turn("no list", listWords(n, pPr)), names: [] };
}
