// doc.format's paragraph action: a paragraph's space before and after, line spacing, keep with next and alignment,
// its border and fill, written tracked on its own properties; or, with toStyle, on its paragraph style, with its face
// and own languages (style-language.ts), which every paragraph of the style follows. Word has no tracked form for a
// style's definition, so that one is written directly and noted ("Some changes have no revision form"); `ofStyle` names
// another style than the block's. A block or style that already has every value is no_change.
import type { ParaSetEffect, RefusalReason } from "@agentic-office/contracts";
import type { SetParagraph } from "@agentic-office/types";
import type { Inherited, ParaSet } from "../revisions/write/para.ts";
import {
  borderOf,
  cellParaProps,
  edgeOf,
  holds,
  indentHolds,
  mergePara,
  mergeProps,
  ownLeft,
  paragraphStyleName,
  SLOT_SCRIPT,
  styleParaProps,
  styleStops,
  withFaces,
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
  wVal,
} from "../wml/index.ts";
import { slotsInUse } from "../constructs/marked.ts";
import { viewOf } from "../projection/view.ts";
import { styleAsked } from "./style-asked.ts";
import { styleFollows } from "./style-copies.ts";
import { countOf, FACE, faceWithoutStyle, styleFace, styleNotDefined } from "./style-face.ts";
import { styleLanguage } from "./style-language.ts";
import { paraFacts } from "./format-facts.ts";
import { formatPlan, type FormatPlan } from "./format-plan.ts";
import type { Context, Found, Target } from "./targets.ts";

const ALIGN = { left: "left", center: "center", right: "right", justify: "both" } as const;

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

/** The op's values as the file states them: twentieths of a point, 240ths of a line, w:jc's value. */
export function paraSet(op: SetParagraph): Mutable<ParaSet> {
  const set: Mutable<ParaSet> = {};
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
    pageBreak: p.pageBreak === true,
    ...(p.counted === undefined ? {} : { counted: p.counted }),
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

const already = (index: number): RefusalReason => ({
  code: "no_change",
  index,
  why: "already_formatted",
});

const blockText = (t: Target): string => (t.block.body.k === "text" ? t.block.body.text : "");

/** What starts last of those at or before `at`: the one that holds it, where one does. */
const lastBy = <T extends { readonly at: number }>(all: readonly T[], at: number): T | undefined =>
  all.findLast((x) => x.at <= at);

/** The innermost table whose cells hold paragraph `at`, `holder` where these blocks do, or null outside every table. */
function tableHolding(
  blocks: readonly WBlock[],
  at: number,
  holder: WTable | null = null,
): WTable | null {
  const b = lastBy(blocks, at);
  if (b?.k === "sdt") return tableHolding(b.blocks, at, holder);
  if (b?.k !== "tbl") return b?.at === at ? holder : null;
  return tableHolding(lastBy(lastBy(b.rows, at)?.cells ?? [], at)?.blocks ?? [], at, b);
}

/**
 * Adds to `set` what makes the space it asks for show where the paragraph's style shows none between two of its
 * paragraphs, as a list's items (w:contextualSpacing): that is turned off, and a space on the other side, which did
 * not show until now, is none. The space taken off takes that along. `style`: its style's properties.
 */
function partFromKin(n: Named, p: WPara, set: Mutable<ParaSet>, style: ParaProps): void {
  if (style.close !== true) return;
  const has = mergePara(style, p.para);
  const sides = ["before", "after"] as const;
  const kin = (step: -1 | 1): boolean => {
    const beside = children(n, n.t.parent[p.at] ?? -1);
    const next = beside[beside.indexOf(p.at) + step] ?? -1;
    return next >= 0 && n.name[next] === "w:p" && styleAt(n, next) === styleAt(n, p.at);
  };
  const shown = { before: !kin(-1), after: !kin(1) };
  if (has.close === true) {
    if (!sides.some((k) => (set[k] ?? 0) > 0 && !shown[k])) return;
    set.close = false;
    for (const k of sides) if (set[k] === undefined && !shown[k] && (has[k] ?? 0) > 0) set[k] = 0;
  } else if (sides.some((k) => set[k] === null) && sides.every((k) => (set[k] === undefined ? (p.para[k] ?? 0) : (set[k] ?? 0)) === 0)) {
    set.close = null;
    for (const k of sides) if (set[k] === undefined && p.para[k] === 0) set[k] = null;
    // The other side keeps its space, and this one would show its style's now.
  } else for (const k of sides) if (set[k] === null && !shown[k] && (style[k] ?? 0) > 0) set[k] = 0;
}

const styleAt = (n: Named, p: number): string | undefined => {
  const style = child(n, child(n, p, "w:pPr"), "w:pStyle");
  return style < 0 ? undefined : wVal(n, style);
};

/** The plan of a paragraph format on block `t`, its own properties or its style's. */
export function resolveParagraph(
  c: Context,
  op: SetParagraph,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  const { id: style, sheet, made } = styleAsked(c, op, p);
  const set = paraSet(op);
  const styled = styleParaProps(sheet, style);
  const declared = (toStyle: boolean): ParaSetEffect => ({
    ...set,
    ...(toStyle ? { toStyle: true as const } : {}),
    ...(op.ofStyle === undefined ? {} : { ofStyle: style }),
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
    if (typeof set.align === "string") set.align = edgeOf(set.align, p.para.bidi ?? now.bidi);
    partFromKin(n, p, set, now);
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
  if (made === null && sheet.byId.get(style)?.type !== "paragraph")
    return { ok: false, reason: styleNotDefined(sheet, style, index) };
  const slots = slotsInUse(viewOf(c.state.doc));
  const face = styleFace(
    sheet,
    style,
    op,
    slots.map((s) => SLOT_SCRIPT[s]),
  );
  const language =
    op.language === undefined
      ? null
      : styleLanguage(sheet, style, op.language, slots, index);
  if (language !== null && "code" in language) return { ok: false, reason: language };
  // Of a style's indents, those the format does not name stay.
  const own = sheet.byId.get(style)?.para;
  const kept = Object.entries({ left: own?.left, right: own?.right, first: own?.first }).filter(([, v]) => v !== undefined);
  if (set.indent != null) set.indent = { ...Object.fromEntries(kept), ...set.indent };
  if (holds(styled, set) && indentHolds(styled, set.indent) && face === null && language === null)
    return { ok: false, reason: already(index) };
  const said = [face?.said, language?.said].filter((x) => x !== undefined);
  const run = {
    ...face?.run,
    ...(language === null ? {} : { language: language.edit }),
  };
  const follows = styleFollows(c, op, style);
  const base = sheet.byId.get(style)?.basedOn ?? null;
  const body = c.wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const margins = c.wdoc.stories
    .filter((s) => s.scope.startsWith("hdr") || s.scope.startsWith("ftr"))
    .reduce((k, s) => k + countOf(s.blocks, style, sheet), 0);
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
          paragraphs: countOf(body, style, sheet),
          ...(margins === 0 ? {} : { margins }),
          ...(said.length === 0
            ? {}
            : {
                face: {
                  before: said.map((x) => x.before).join(", "),
                  after: said.map((x) => x.after).join(", "),
                },
              }),
          ...(follows.kept.length === 0 ? {} : { kept: follows.kept }),
          ...(c.tracked !== true ? { direct: true as const } : follows.runs.length === 0 ? {} : { along: true as const }),
        },
      ],
      defines: [
        ...(made === null ? [] : [{ k: "style" as const, id: style, xml: made }]),
        {
          k: "restyle",
          id: style,
          set,
          inherited: {
            ...inheritedOf(sheet, base),
            recolour: set.border != null && set.border.sides !== "none" && borderOf(own ?? {}).sides === set.border.sides,
          },
          ...(Object.keys(run).length === 0 ? {} : { run }),
        },
        ...follows.levels,
      ],
      ...(follows.runs.length === 0 ? {} : { follows: follows.runs }),
    }),
  };
}

/** The sheet as a format of its style `id` (toStyle) leaves it, for the next format of a run of them. */
export function restyledSheet(sheet: StyleSheet, id: string, op: SetParagraph): StyleSheet {
  const def = sheet.byId.get(id);
  if (def === undefined) return sheet;
  const { indent, tabs: _, ...set } = paraSet(op);
  const run: RunProps = {
    ...(op.font === undefined && op.fonts === undefined ? {} : withFaces(def.rPr, op)),
    ...(op.size === undefined ? {} : { sz: String(Math.round(op.size * 2)) }),
    ...(op.color === undefined ? {} : { color: op.color }),
    ...(op.bold === undefined ? {} : { b: op.bold }),
    ...(op.italic === undefined ? {} : { i: op.italic }),
  };
  const para = { ...applied(def.para, set), ...indent };
  return { ...sheet, byId: new Map([...sheet.byId, [id, { ...def, para, rPr: mergeProps(def.rPr, run) }]]) };
}
