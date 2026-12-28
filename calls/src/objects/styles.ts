// The paragraph styles of a file: those its lines have, each with the look its paragraphs take from it, what the typed
// edits ask of them, and what of them differs between two files.
import { borderOf, builtinNamed, displayName, findStyle, lackedStyle, styleParaProps, viewOf, type StyleSheet, type WPara } from "@agentic-office/service/core";
import { styleLookOf } from "@agentic-office/service/folder";
import type { AnchorId, DocOp, SetParagraph } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import type { Asked } from "./asked.ts";
import { Unwritten, type Draft } from "./draft.ts";
import type { Places } from "./place.ts";
import type { Look, Style } from "./types.ts";

const sheetOf = (layout: Layout): StyleSheet => viewOf(layout.doc).wdoc.sheet;
const points = (twips: number | undefined): number => Math.round((twips ?? 0) / 2) / 10;

function lookOf(sheet: StyleSheet, id: string | null): Look {
  const look = styleLookOf(sheet, id);
  const para = styleParaProps(sheet, id);
  const { sides, color } = borderOf(para);
  const has = new Set(look.marks);
  const drawn = sides === "none" ? {} : { color: color === "AUTO" ? null : color };
  return {
    font: look.font,
    size: look.size,
    bold: has.has("b"),
    italic: has.has("i"),
    color: look.color,
    before: look.before,
    after: look.after,
    line: look.line,
    align: look.align === "both" ? "justify" : look.align === "center" || look.align === "right" ? look.align : "left",
    left: points(para.left),
    right: points(para.right),
    first: points(para.first),
    keepWithNext: look.keep,
    keepLines: look.lines,
    pageBreakBefore: look.pageBreak,
    border: { sides, ...drawn },
    fill: look.fill === "none" ? null : look.fill,
  };
}

/** The style of each paragraph that a line shows, a row's cells' among them. */
function* usesOf(layout: Layout): Generator<{ readonly id: string | null; readonly para: WPara; readonly line: Laid }> {
  for (const s of viewOf(layout.doc).stories)
    for (const b of s.blocks) {
      const line = b.source.k === "p" ? layout.lineAt(b.scope, b.path) : undefined;
      if (b.source.k === "p" && line !== undefined) yield { id: b.source.para.styleId, para: b.source.para, line };
    }
}

/** Whether Word has a style of this name, whatever the file defines. */
const wordsOwn = (sheet: StyleSheet, name: string): boolean =>
  sheet.latent.exceptions.has(name.toLowerCase()) || builtinNamed(name, "paragraph") !== null || /^(?:normal|header|footer|toc (?:[1-9]|heading)|table of figures)$/iu.test(name);

interface Known {
  readonly name: string;
  readonly look: Look;
  readonly basedOn: string | null;
}
/** Every paragraph style of the file by its id, the Normal it may leave out too, and whether Word has one of that name. */
function definedIn(layout: Layout): Map<string, Known & { readonly own: boolean }> {
  const sheet = lackedStyle(sheetOf(layout), "Normal")?.sheet ?? sheetOf(layout);
  const name = (id: string): string => displayName(sheet, id, id);
  return new Map(
    [...sheet.byId].flatMap(([id, s]) =>
      s.type !== "paragraph"
        ? []
        : [[id, { name: name(id), look: lookOf(sheet, id), basedOn: s.basedOn === null ? null : name(s.basedOn), own: !wordsOwn(sheet, s.name ?? id) }] as const],
    ),
  );
}

/** The paragraph styles in use, the most used first. */
export function stylesOf(layout: Layout): Style[] {
  const sheet = sheetOf(layout);
  const uses = new Map<string, number>();
  for (const { id } of usesOf(layout)) {
    const style = id !== null && sheet.byId.get(id)?.type === "paragraph" ? id : (sheet.defaultParagraph ?? "Normal");
    uses.set(style, (uses.get(style) ?? 0) + 1);
  }
  const defined = definedIn(layout);
  return [...uses]
    .sort(([, a], [, b]) => b - a)
    .flatMap(([id, paragraphs]) => {
      const d = defined.get(id);
      return d === undefined ? [] : [{ style: d.name, paragraphs, basedOn: d.basedOn, look: d.look }];
    });
}

/** The name of the style that each line's paragraph has; none for a table, a row or an object. */
export function styleOn(layout: Layout): ReadonlyMap<Laid, string> {
  const sheet = sheetOf(layout);
  const out = new Map<Laid, string>();
  for (const { id, line } of usesOf(layout)) if (line.kind !== "row") out.set(line, displayName(sheet, id ?? sheet.defaultParagraph, "Normal"));
  return out;
}

/** What a line's text need not say of it: that its paragraph has another style than in the older file. */
export function restyled(before: Layout, after: Layout, was: ReadonlyMap<Laid, Laid>): ReadonlyMap<Laid, string> {
  const [old, now] = [styleOn(before), styleOn(after)];
  return new Map([...was].flatMap(([l, then]) => (now.get(l) === old.get(then) ? [] : [[l, `style ${old.get(then) ?? "none"} → ${now.get(l) ?? "none"}`] as const])));
}

/** A line's text without the names of its paragraphs' styles: `read` leaves out that of the style most lines have. */
export function unstyled(layout: Layout, l: Laid): string {
  const sheet = sheetOf(layout);
  const names = new Set([...sheet.byId.keys()].map((id) => displayName(sheet, id, id)));
  return l.text.replace(/\[([^\]·]+)(\] | · )/gu, (m, name: string, end: string) => (!names.has(name.trim()) ? m : end === "] " ? "" : "["));
}

const NAMES: Readonly<Record<keyof Look, string>> = {
  font: "font",
  size: "size",
  bold: "bold",
  italic: "italic",
  color: "colour",
  before: "space before",
  after: "space after",
  line: "line spacing",
  align: "aligned",
  left: "left indent",
  right: "right indent",
  first: "first line",
  keepWithNext: "keep with next",
  keepLines: "keep lines together",
  pageBreakBefore: "page break before",
  border: "border",
  fill: "fill",
};
const said = (v: Look[keyof Look]): string =>
  v === null ? "none" : v === true ? "on" : v === false ? "off" : typeof v === "object" ? `${v.sides}${v.color == null ? "" : ` ${v.color}`}` : String(v);

const lookWords = (was: Look, now: Look): string =>
  (Object.keys(NAMES) as (keyof Look)[]).flatMap((k) => (said(was[k]) === said(now[k]) ? [] : [`${NAMES[k]} ${said(was[k])} → ${said(now[k])}`])).join(" · ");

/** A style that differs between two files; `was` and `now` its name in each, null where it has none of it. */
export interface StyleChange {
  readonly was: string | null;
  readonly now: string | null;
  readonly what: string;
}

/**
 * The styles that look otherwise, those that lines have or that take their look of another; and the document's own ones
 * made or gone. One of Word's that comes along with the first line that has it is told by that line, unless an edit
 * asked for its look. `asked`: the names of those, in small letters.
 */
export function stylesChanged(before: Layout, after: Layout, asked: ReadonlyMap<string, number>): readonly StyleChange[] {
  const [old, now] = [definedIn(before), definedIn(after)];
  const used = new Set([...usesOf(before), ...usesOf(after)].map((u) => u.id));
  const inUse = (id: string): boolean => used.has(id) || (used.has(null) && id === (sheetOf(after).defaultParagraph ?? "Normal"));
  const asStated = (layout: Layout, id: string): string => JSON.stringify(sheetOf(layout).byId.get(id));
  return [...new Set([...old.keys(), ...now.keys()])].flatMap((id): StyleChange[] => {
    const [a, b] = [old.get(id), now.get(id)];
    if (a === undefined || b === undefined) {
      const one = a ?? b;
      if (one === undefined || (!one.own && !asked.has(one.name.toLowerCase()))) return [];
      const base = [...(b === undefined ? old : now).values()].find((s) => s.name === one.basedOn);
      const own = lookWords(base?.look ?? lookOf(sheetOf(b === undefined ? before : after), null), one.look);
      const what = [...(base === undefined ? [] : [`based on ${base.name}`]), ...(own === "" ? [] : [own])].join(" · ");
      return [{ was: a?.name ?? null, now: b?.name ?? null, what }];
    }
    const words = lookWords(a.look, b.look);
    const told = words !== "" && (inUse(id) || asStated(before, id) !== asStated(after, id));
    return told ? [{ was: a.name, now: b.name, what: words }] : [];
  });
}

/** What of the look asked is other than the look there is: `read`'s own look with one thing changed asks that one. */
function other(asked: Partial<Look>, is: Look): Partial<Look> {
  const keys = Object.keys(asked) as (keyof Look)[];
  return Object.fromEntries(keys.flatMap((k) => (said(asked[k] ?? null).toLowerCase() === said(is[k]).toLowerCase() ? [] : [[k, asked[k]] as const])));
}

/** The look asked, as the engine's paragraph format of a style takes it. */
function formatOf(look: Partial<Look>): Partial<SetParagraph> {
  const { font, size, bold, italic, color, before, after, line, align, left, right, first, keepWithNext, keepLines, pageBreakBefore, border, fill } = look;
  const indent = { ...(left === undefined ? {} : { left }), ...(right === undefined ? {} : { right }), ...(first === undefined ? {} : { first }) };
  const given = {
    font: font ?? undefined,
    size: size ?? undefined,
    bold,
    italic,
    color: color ?? undefined,
    spaceBefore: before,
    spaceAfter: after,
    lineSpacing: line ?? undefined,
    align,
    keepWithNext,
    keepLines,
    pageBreakBefore,
    border: border === undefined || border.sides === "other" ? undefined : border.sides,
    borderColor: border?.sides === "none" ? undefined : (border?.color ?? undefined),
    shade: fill === undefined ? undefined : (fill ?? "none"),
    indent: Object.keys(indent).length === 0 ? undefined : indent,
  };
  return Object.fromEntries(Object.entries(given).filter(([, v]) => v !== undefined));
}

/** The looks and styles of a call, written on its draft. */
class Styles {
  readonly #draft: Draft;
  readonly #layout: Layout;
  readonly #standing: (l: Laid) => boolean;

  constructor(draft: Draft, layout: Layout, standing: (l: Laid) => boolean) {
    this.#draft = draft;
    this.#layout = layout;
    this.#standing = standing;
  }

  /** A paragraph of the body: the engine takes a style's look beside one, whatever style that has. */
  #beside(edit: number): AnchorId {
    const text = this.#layout.lines.find((l) => l.scope === "body" && ["paragraph", "heading", "list_item"].includes(l.kind) && l.pending.length === 0 && this.#standing(l));
    if (text === undefined) throw new Unwritten({ edit, code: "body_empty", said: "The body has no paragraph beside which a style can be written: put a line of text in it first." });
    return text.line;
  }

  /** `like`: the style of the file given whose look `style` has so far. */
  async look(edit: number, style: string, given: Partial<Look>, like = style): Promise<void> {
    const sheet = sheetOf(this.#layout);
    const own = findStyle(sheet, like, "paragraph");
    const lacked = own.ok ? null : lackedStyle(sheet, like);
    const asks = other(given, own.ok ? lookOf(sheet, own.style.id) : lookOf(lacked?.sheet ?? sheet, lacked?.id ?? null));
    const [bare] = Object.entries(asks).filter(([k, v]) => (v === null && k !== "fill") || (k === "border" && (v as Look["border"]).sides === "other"));
    if (bare !== undefined) throw new Unwritten({ edit, code: "look_unread", said: `\`${bare[0]}\` of the style ${style} cannot be taken off: give it a value.` });
    if (Object.keys(asks).length === 0) return;
    await this.#draft.write([{ edit, op: { op: "set_paragraph", anchor: this.#beside(edit), toStyle: true, ofStyle: style, ...formatOf(asks) } }]);
  }

  async make(a: Extract<Asked, { k: "new_style" }>): Promise<void> {
    await this.#draft.write([{ edit: a.edit, op: { op: "make_style", name: a.style, like: a.like } }]);
    await this.look(a.edit, a.style, a.look, a.like);
  }
}

export async function makeStyles(draft: Draft, layout: Layout, asked: readonly Asked[]): Promise<void> {
  const s = new Styles(draft, layout, () => true);
  for (const a of asked) if (a.k === "new_style") await s.make(a);
}

/** The looks, then the lines that take a style. */
export async function writeStyles(draft: Draft, layout: Layout, asked: readonly Asked[], places: Places): Promise<void> {
  const s = new Styles(draft, layout, places.standing);
  for (const a of asked) if (a.k === "look") await s.look(a.edit, a.style, a.look);
  await draft.write(asked.flatMap((a) => (a.k !== "style" ? [] : a.lines.map((l) => ({ edit: a.edit, op: { op: "set_style", anchor: l.line, style: a.style } satisfies DocOp })))));
}
