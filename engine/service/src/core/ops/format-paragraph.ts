// doc.format's paragraph action: a paragraph's space before and after, line spacing, keep with next and alignment,
// its border and fill, written tracked on its own properties; or, with toStyle, on its paragraph style, with its face
// and own languages (style-language.ts), which every paragraph of the style follows. Word has no tracked form for a
// style's definition, so that one is written directly and noted ("Some changes have no revision form"). A block or
// style that already has every value is no_change.
import type { ParaSetEffect, RefusalReason } from "@agentic-office/contracts";
import type { SetParagraph } from "@agentic-office/types";
import type { Inherited, ParaSet } from "../revisions/write/para.ts";
import type { RunFace } from "../styles/style-run.ts";
import {
  borderOf,
  cellParaProps,
  effectiveProps,
  holds,
  mergePara,
  ownLeft,
  paragraphStyleName,
  styleParaProps,
  styleStops,
  type ParaProps,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";
import {
  attr,
  child,
  children,
  type Named,
  type Piece,
  type WBlock,
  type WPara,
  type WTable,
} from "../wml/index.ts";
import { slotsInUse } from "../constructs/marked.ts";
import { viewOf } from "../projection/view.ts";
import { styleLanguage } from "./style-language.ts";
import { paraFacts } from "./format-facts.ts";
import { formatPlan, type FormatPlan } from "./format-plan.ts";
import type { Context, Found, Target } from "./targets.ts";

const ALIGN = { left: "left", center: "center", right: "right", justify: "both" } as const;

/** The op's values as the file states them: twentieths of a point, 240ths of a line, w:jc's value. */
export function paraSet(op: SetParagraph): ParaSet {
  const set: { -readonly [K in keyof ParaSet]: ParaSet[K] } = {};
  const units = (v: number | null, one: number): number | null =>
    v === null ? null : Math.round(v * one);
  if (op.spaceBefore !== undefined) set.before = units(op.spaceBefore, 20);
  if (op.spaceAfter !== undefined) set.after = units(op.spaceAfter, 20);
  if (op.lineSpacing !== undefined) set.line = units(op.lineSpacing, 240);
  if (op.keepWithNext !== undefined) set.keepNext = op.keepWithNext;
  if (op.keepLines !== undefined) set.keepLines = op.keepLines;
  if (op.pageBreakBefore !== undefined) set.pageBreak = op.pageBreakBefore;
  if (op.align !== undefined) set.align = op.align === null ? null : ALIGN[op.align];
  if (op.border !== undefined)
    set.border =
      op.border === null ? null : { sides: op.border, color: op.borderColor ?? "auto" };
  if (op.shade !== undefined) set.shade = op.shade;
  const tw = (v: number | undefined): number | undefined =>
    v === undefined ? undefined : Math.round(v * 20);
  if (op.indent !== undefined)
    set.indent =
      op.indent === null
        ? null
        : Object.fromEntries(
            (["left", "right", "first"] as const).flatMap((k) => {
              const v = tw(op.indent?.[k]);
              return v === undefined ? [] : [[k, v]];
            }),
          );
  if (op.tabs !== undefined)
    set.tabs =
      op.tabs === null ? null : op.tabs.map((t) => ({ ...t, pos: Math.round(t.pos * 20) }));
  return set;
}

/** The own indent and tab stops `set` names, which `p` already has, and none of its own of a look `set` takes off. */
function ownHolds(n: Named, p: WPara, set: ParaSet): boolean {
  const own = p.para;
  if (ownLeft(own, set)) return false;
  const want = set.indent;
  const indent =
    want === undefined ||
    (want === null
      ? own.left === undefined && own.right === undefined && own.first === undefined
      : own.left === want.left && own.right === want.right && own.first === want.first);
  return indent && (set.tabs === undefined || tabsXml(n, p) === JSON.stringify(set.tabs ?? []));
}

/** A paragraph's own tab stops, those that clear a style's left out, as `set.tabs` would say them. */
function tabsXml(n: Named, p: WPara): string {
  const tabs = child(n, child(n, p.at, "w:pPr"), "w:tabs");
  const stops = (tabs < 0 ? [] : children(n, tabs))
    .filter((t) => attr(n, t, "w", "val") !== "clear")
    .map((t) => {
      const align = attr(n, t, "w", "val");
      const leader = attr(n, t, "w", "leader");
      return {
        pos: Number(attr(n, t, "w", "pos") ?? 0),
        ...(align === undefined || align === "left" || align === "start" ? {} : { align }),
        ...(leader === undefined || leader === "none" ? {} : { leader }),
      };
    });
  return JSON.stringify(stops);
}

/** The properties `set` gives over `now`, as a style then reads them. */
function applied(now: ParaProps, set: ParaSet): ParaProps {
  const { border, shade, ...rest } = set;
  const spacing = Object.fromEntries(Object.entries(rest).filter(([, v]) => v !== null));
  const drawn = SIDES_OF[border?.sides ?? "none"] ?? [];
  const edge = { val: "single", sz: null, color: border?.color ?? null };
  const borders =
    (border ?? null) === null
      ? {}
      : { borders: Object.fromEntries(EDGES.map((s) => [s, drawn.includes(s) ? edge : NIL])) };
  return mergePara(now, {
    ...spacing,
    ...((set.line ?? null) === null ? {} : { lineRule: "auto" as const }),
    ...borders,
    ...((shade ?? null) === null ? {} : { fill: shade as string }),
  });
}

const EDGES = ["top", "left", "bottom", "right"] as const;
const NIL = { val: "nil", sz: null, color: null };
const SIDES_OF: Readonly<Record<string, readonly string[]>> = {
  box: EDGES,
  top: ["top"],
  bottom: ["bottom"],
  left: ["left"],
  none: [],
};

/** What style `id` gives a paragraph of it, which turning a property off overrides. */
function inheritedOf(sheet: StyleSheet, id: string | null): Inherited {
  const p = id === null ? sheet.paraDefaults : styleParaProps(sheet, id);
  return {
    keep: p.keepNext === true,
    lines: p.keepLines === true,
    border: borderOf(p).sides !== "none",
    shade: (p.fill ?? "none") !== "none",
  };
}

/** The tabs among a paragraph's words, those of a tracked deletion aside. */
export function tabsIn(pieces: readonly Piece[]): number {
  return pieces.reduce((sum, x) => {
    if (x.k === "link" || x.k === "control") return sum + tabsIn(x.children);
    return x.k === "tab" && !x.revs.some((r) => r.kind === "del") ? sum + 1 : sum;
  }, 0);
}

/**
 * Where the style's tab stops lie that own stops `set` gives the paragraph stand in place of: all of them, as the line
 * shows its own stops alone; none where its words hold more tabs than it names stops, which then still need them.
 */
const stopsReplaced = (sheet: StyleSheet, style: string | null, p: WPara, set: ParaSet): number[] =>
  (set.tabs ?? []).length < Math.max(1, tabsIn(p.pieces))
    ? []
    : styleStops(sheet, style).map((s) => s.pos);

/** A border colour with no border to colour. */
const colorWithoutBorder = (index: number): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].borderColor`,
      problem: "borderColor without border",
      expected: 'border: "box", "top", "bottom" or "left", with borderColor',
      didYouMean: null,
    },
  ],
});

/** The paragraphs of style `id` among `blocks`, in cells too; one with no style has the default style. */
function count(blocks: readonly WBlock[], id: string, sheet: StyleSheet): number {
  let n = 0;
  for (const b of blocks)
    if (b.k === "p") n += (b.styleId ?? sheet.defaultParagraph) === id ? 1 : 0;
    else if (b.k === "sdt") n += count(b.blocks, id, sheet);
    else for (const r of b.rows) for (const c of r.cells) n += count(c.blocks, id, sheet);
  return n;
}

/** A face is a style's: a paragraph's own font is run formatting, which a run format sets. */
const faceWithoutStyle = (index: number, field: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].${field}`,
      problem: `${field} without toStyle`,
      expected: "toStyle: true, so the paragraph's style takes the face",
      didYouMean: null,
    },
  ],
});

/** The face fields an op names: font, size, colour, bold, italic, and the style's own languages. */
const FACE = ["font", "size", "color", "bold", "italic", "language"] as const;

/** "Calibri 11 pt": a face as a note says it, with the colour, bold and italic the op names. */
function faceText(p: RunProps, op: SetParagraph): string {
  const color =
    p.color === undefined || p.color === "auto" || p.color === "000000" ? "black" : p.color;
  return [
    ...(op.font === undefined && op.size === undefined
      ? []
      : [p.font ?? "", p.sz === undefined ? "" : `${Number(p.sz) / 2} pt`]),
    op.color === undefined ? "" : `colour ${color}`,
    op.bold === undefined ? "" : p.b === true ? "bold" : "not bold",
    op.italic === undefined ? "" : p.i === true ? "italic" : "not italic",
  ]
    .filter((x) => x !== "")
    .join(" ");
}

/**
 * The face the op gives style `id`, when it differs from the face the style has: the run properties to write, in the
 * file's half-points, and the note's words before and after; null when the op names no face or the style has it.
 */
function styleFace(
  sheet: StyleSheet,
  id: string,
  op: SetParagraph,
): {
  readonly run: RunFace;
  readonly said: { readonly before: string; readonly after: string };
} | null {
  if (FACE.every((f) => f === "language" || op[f] === undefined)) return null;
  const now = effectiveProps(sheet, id, null, {});
  const half = op.size === undefined ? undefined : String(Math.round(op.size * 2));
  const next: RunProps = {
    ...now,
    ...(op.font === undefined ? {} : { font: op.font }),
    ...(half === undefined ? {} : { sz: half }),
    ...(op.color === undefined ? {} : { color: op.color }),
    ...(op.bold === undefined ? {} : { b: op.bold }),
    ...(op.italic === undefined ? {} : { i: op.italic }),
  };
  const before = faceText(now, op);
  const after = faceText(next, op);
  if (before === after) return null;
  const run: RunFace = {
    ...(op.font === undefined ? {} : { font: op.font }),
    ...(half === undefined ? {} : { size: half }),
    ...(op.color === undefined ? {} : { color: op.color }),
    ...(op.bold === undefined ? {} : { bold: op.bold }),
    ...(op.italic === undefined ? {} : { italic: op.italic }),
  };
  return { run, said: { before, after } };
}

/** The paragraphs of style `id` whose runs set their own font or size, which a new face of the style leaves as is. */
function ownFace(blocks: readonly WBlock[], id: string, sheet: StyleSheet): number {
  let n = 0;
  for (const b of blocks)
    if (b.k === "p") {
      const own = b.pieces.some(
        (x) =>
          x.k === "text" &&
          x.text.trim() !== "" &&
          (x.direct.font !== undefined || x.direct.sz !== undefined),
      );
      n += (b.styleId ?? sheet.defaultParagraph) === id && own ? 1 : 0;
    } else if (b.k === "sdt") n += ownFace(b.blocks, id, sheet);
    else for (const r of b.rows) for (const c of r.cells) n += ownFace(c.blocks, id, sheet);
  return n;
}

const already = (index: number): RefusalReason => ({
  code: "no_change",
  index,
  why: "already_formatted",
});

const blockText = (t: Target): string => (t.block.body.k === "text" ? t.block.body.text : "");

/** The innermost table whose cells hold paragraph `at`, or null outside every table. */
function tableHolding(blocks: readonly WBlock[], at: number): WTable | null {
  for (const b of blocks) {
    const inner = b.k === "sdt" ? tableHolding(b.blocks, at) : null;
    if (inner !== null) return inner;
    if (b.k !== "tbl") continue;
    for (const cell of b.rows.flatMap((r) => r.cells)) {
      if (cell.blocks.some((x) => x.k === "p" && x.at === at)) return b;
      const nested = tableHolding(cell.blocks, at);
      if (nested !== null) return nested;
    }
  }
  return null;
}

/** The plan of a paragraph format on block `t`, its own properties or its style's. */
export function resolveParagraph(
  c: Context,
  op: SetParagraph,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  const sheet = c.wdoc.sheet;
  const set = paraSet(op);
  const style = p.styleId ?? sheet.defaultParagraph;
  const styled = styleParaProps(sheet, style);
  const declared = (toStyle: boolean): ParaSetEffect => ({
    ...set,
    ...(toStyle ? { toStyle: true as const } : {}),
  });
  if (op.borderColor !== undefined && (op.border ?? "none") === "none")
    return { ok: false, reason: colorWithoutBorder(index) };
  if (op.toStyle !== true) {
    const face = FACE.find((f) => op[f] !== undefined);
    if (face !== undefined) return { ok: false, reason: faceWithoutStyle(index, face) };
    // A cell's paragraph takes its table style's spacing between the defaults and its own style's.
    const blocks = c.wdoc.stories.find((s) => s.named === n)?.blocks ?? [];
    const table = tableHolding(blocks, p.at);
    const now = table === null ? styled : cellParaProps(sheet, table.styleId, style);
    if (holds(mergePara(now, p.para), set) && ownHolds(n, p, set))
      return { ok: false, reason: already(index) };
    return {
      ok: true,
      value: formatPlan(op, index, t, n, p, {
        paragraph: {
          props: set,
          inherited: { ...inheritedOf(sheet, style), stops: stopsReplaced(sheet, style, p, set) },
        },
        declared: { what: "paragraph", text: blockText(t), paragraph: declared(false) },
      }),
    };
  }
  if (style === null || sheet.byId.get(style)?.type !== "paragraph")
    return {
      ok: false,
      reason: {
        code: "invalid_input",
        issues: [
          {
            path: `ops[${index}].toStyle`,
            problem: "the block has no paragraph style the document defines",
            expected: "a block whose style the styles part defines",
            didYouMean: null,
          },
        ],
      },
    };
  const face = styleFace(sheet, style, op);
  const language =
    op.language === undefined
      ? null
      : styleLanguage(sheet, style, op.language, slotsInUse(viewOf(c.state.doc)), index);
  if (language !== null && "code" in language) return { ok: false, reason: language };
  if (holds(styled, set) && face === null && language === null)
    return { ok: false, reason: already(index) };
  const said = [face?.said, language?.said].filter((x) => x !== undefined);
  const run = {
    ...face?.run,
    ...(language === null ? {} : { language: language.edit }),
  };
  const base = sheet.byId.get(style)?.basedOn ?? null;
  const body = c.wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const margins = c.wdoc.stories
    .filter((s) => s.scope.startsWith("hdr") || s.scope.startsWith("ftr"))
    .reduce((k, s) => k + count(s.blocks, style, sheet), 0);
  return {
    ok: true,
    value: formatPlan(op, index, t, n, p, {
      declared: { what: "paragraph", text: blockText(t), paragraph: declared(true) },
      notes: [
        {
          note: "style_changed",
          style: paragraphStyleName(sheet, style),
          before: paraFacts(styled),
          after: paraFacts(applied(styled, set)),
          paragraphs: count(body, style, sheet),
          ...(margins === 0 ? {} : { margins }),
          ...(said.length === 0
            ? {}
            : {
                face: {
                  before: said.map((x) => x.before).join(", "),
                  after: said.map((x) => x.after).join(", "),
                },
              }),
          ...(face === null ? {} : { own: ownFace(body, style, sheet) }),
        },
      ],
      defines: [
        {
          k: "restyle",
          id: style,
          set,
          inherited: inheritedOf(sheet, base),
          ...(Object.keys(run).length === 0 ? {} : { run }),
        },
      ],
    }),
  };
}
