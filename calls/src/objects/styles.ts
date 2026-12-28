// The paragraph styles of a file: those its lines have, each with the look its paragraphs take from it, what the typed
// edits ask of them, and what of them differs between two files.
import {
  borderOf,
  builtinNamed,
  displayName,
  edgeOf,
  findStyle,
  lackedStyle,
  listLevel,
  restyledSheet,
  sheetWithNew,
  styleLevel,
  styleNumbering,
  styleParaProps,
  viewOf,
  type Numbering,
  type StyleSheet,
  type WPara,
} from "@agentic-office/service/core";
import { styleLookOf } from "@agentic-office/service/folder";
import type { AnchorId, DocOp, SetParagraph } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import type { Asked } from "./asked.ts";
import { Unwritten, type Draft } from "./draft.ts";
import type { Places } from "./place.ts";
import type { Look, Style } from "./types.ts";

/** The styles of a file with the lists that some of them are numbered by. */
interface Sheet {
  readonly sheet: StyleSheet;
  readonly numbering: Numbering;
}
const sheetIn = ({ doc }: Layout): Sheet => viewOf(doc).wdoc;
const sheetOf = (layout: Layout): StyleSheet => sheetIn(layout).sheet;

/** Word's space for "automatic", as a web page has it between its paragraphs. */
const AUTOMATIC = 14;
const points = (twips: number | undefined): number => Math.round((twips ?? 0) / 2) / 10;
const hex = (color: string | null): string | null => color?.replace(/^#/u, "") ?? null;

function lookOf({ sheet, numbering }: Sheet, id: string | null): Look {
  const look = styleLookOf(sheet, id);
  const para = styleParaProps(sheet, id);
  const { sides, color } = borderOf(para);
  const has = new Set(look.marks);
  const drawn = sides === "none" ? {} : { color: color === "AUTO" ? null : hex(color) };
  const align = edgeOf(para.align ?? "left", para.bidi);
  // A style that a list numbers stands where its level does, unless it says otherwise.
  const num = styleNumbering(sheet, id);
  const level = num?.numId == null ? undefined : listLevel(numbering, sheet, num.numId, num.ilvl ?? styleLevel(numbering, sheet, num.numId, id))?.indent;
  const [start, end] = [para.left ?? level?.left, para.right];
  const space = (k: "before" | "after"): number => ((para.counted?.[`${k}Autospacing`] ?? 0) === 0 ? look[k] : AUTOMATIC);
  return {
    font: look.font,
    size: look.size,
    bold: has.has("b"),
    italic: has.has("i"),
    color: hex(look.color),
    before: space("before"),
    after: space("after"),
    line: look.line,
    align: align === "center" ? "center" : align === "right" || align === "end" ? "right" : align === "left" || align === "start" ? "left" : "justify",
    left: points(para.bidi === true ? end : start),
    right: points(para.bidi === true ? start : end),
    first: points(para.first ?? level?.first),
    keepWithNext: look.keep,
    keepLines: look.lines,
    pageBreakBefore: look.pageBreak,
    border: { sides, ...drawn },
    fill: look.fill === "none" ? null : hex(look.fill),
  };
}

/** The id of the paragraph style that a name names: a style of that name before one whose id it is. */
function idNamed(sheet: StyleSheet, name: string): string | undefined {
  const want = name.trim().toLowerCase();
  const all = [...sheet.byId].filter(([, s]) => s.type === "paragraph");
  const [id] = all.find(([k]) => displayName(sheet, k, k).toLowerCase() === want) ?? [];
  const found = id === undefined ? findStyle(sheet, name, "paragraph") : undefined;
  return id ?? (found?.ok === true ? found.style.id : undefined);
}

/** Whether the file or Word has a paragraph style of this name; else the nearest there are. */
export function styleKnown(layout: Layout, name: string): { readonly known: true } | { readonly known: false; readonly near: string } {
  const sheet = sheetOf(layout);
  if (idNamed(sheet, name) !== undefined || lackedStyle(sheet, name) !== null) return { known: true };
  const found = findStyle(sheet, name, "paragraph");
  return { known: false, near: found.ok ? "" : found.candidates.slice(0, 5).map((c) => c.name).join(", ") };
}
/** Whether Word keeps a name for a style that is no paragraph's, as "Table Grid". */
export const keptByWord = (name: string): boolean => builtinNamed(name, "table") !== null || builtinNamed(name, "character") !== null || /^default paragraph font$/iu.test(name.trim());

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
  const { sheet: as, numbering } = sheetIn(layout);
  const sheet = lackedStyle(as, "Normal")?.sheet ?? as;
  const name = (id: string): string => displayName(sheet, id, id);
  return new Map(
    [...sheet.byId].flatMap(([id, s]) =>
      s.type !== "paragraph"
        ? []
        : [[id, { name: name(id), look: lookOf({ sheet, numbering }, id), basedOn: s.basedOn === null ? null : name(s.basedOn), own: !wordsOwn(sheet, s.name ?? id) }] as const],
    ),
  );
}

/** The id of the style a paragraph is drawn in: the default one's where its own names none that the file defines. */
const drawnIn = (sheet: StyleSheet, id: string | null): string =>
  id !== null && sheet.byId.get(id)?.type === "paragraph" ? id : (sheet.defaultParagraph ?? "Normal");

/** The paragraph styles in use, the most used first. */
export function stylesOf(layout: Layout): Style[] {
  const sheet = sheetOf(layout);
  const uses = new Map<string, number>();
  for (const { id } of usesOf(layout)) uses.set(drawnIn(sheet, id), (uses.get(drawnIn(sheet, id)) ?? 0) + 1);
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
  for (const { id, line } of usesOf(layout)) if (line.kind !== "row") out.set(line, displayName(sheet, drawnIn(sheet, id), "Normal"));
  return out;
}

/** What a line's text need not say of it: that its paragraph has another style than in the older file. */
export function restyled(before: Layout, after: Layout, was: ReadonlyMap<Laid, Laid>): ReadonlyMap<Laid, string> {
  const [old, now] = [styleOn(before), styleOn(after)];
  return new Map([...was].flatMap(([l, then]) => (now.get(l) === old.get(then) ? [] : [[l, `style ${old.get(then) ?? "none"} → ${now.get(l) ?? "none"}`] as const])));
}

/** What a header's or footer's line says of its place, which is no look of it. */
const PLACE = /^(?:sections? \d|(?:first-page |even-page )?(?:header|footer)\b)/u;

/**
 * A line's text without the looks it states, which `read` says as they differ from its style's, and without its style's
 * name, which it leaves out for the style most lines have: other markup or another place shows in what is left.
 */
export const unlooked = ({ text }: Laid): string =>
  text
    .replace(/\[([^[\]]*)\]\{[^{}]*\}/gu, "$1")
    .replace(/\[([^[\]]*)\] ?/gu, (_, tag: string) => tag.split(" · ").filter((x) => PLACE.test(x)).join(" · "));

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
      const own = lookWords(base?.look ?? lookOf(sheetIn(b === undefined ? before : after), null), one.look);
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
  // A border with no colour given keeps the one it has.
  const all = asked.border?.color === undefined && asked.border !== undefined ? { ...asked, border: { ...asked.border, color: is.border.color ?? null } } : asked;
  const same = (k: keyof Look): boolean => said(all[k] ?? null).toLowerCase() === said(is[k]).toLowerCase() || (k === "border" && all.border?.sides === "none" && is.border.sides === "none");
  return Object.fromEntries((Object.keys(all) as (keyof Look)[]).flatMap((k) => (same(k) ? [] : [[k, all[k]] as const])));
}

/** The look asked, as the engine's format of a style takes it, whose edges are turned over in a `bidi` style as the file's are. */
function formatOf(look: Partial<Look>, bidi: boolean, scripts: boolean): Omit<Partial<SetParagraph>, "op" | "anchor"> {
  const { font, size, bold, italic, color, before, after, line, align, left, right, first, keepWithNext, keepLines, pageBreakBefore, border, fill } = look;
  const [start, end] = bidi ? [right, left] : [left, right];
  const indent = { ...(start === undefined ? {} : { left: start }), ...(end === undefined ? {} : { right: end }), ...(first === undefined ? {} : { first }) };
  const given = {
    ...(scripts && font != null ? { fonts: { latin: font } } : { font: font ?? undefined }),
    size: size ?? undefined,
    bold,
    italic,
    color: color === null ? "auto" : color,
    spaceBefore: before,
    spaceAfter: after,
    lineSpacing: line ?? undefined,
    align: align === undefined ? undefined : edgeOf(align, bidi),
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

type Made = Extract<Asked, { k: "new_style" }>;

/** The looks and styles of a call, written on its draft; each is measured against what those before it left. */
class Styles {
  readonly #draft: Draft;
  readonly #layout: Layout;
  readonly #standing: (l: Laid) => boolean;
  #now: Sheet;

  constructor(draft: Draft, layout: Layout, standing: (l: Laid) => boolean) {
    this.#draft = draft;
    this.#layout = layout;
    this.#standing = standing;
    this.#now = sheetIn(layout);
  }

  /** A paragraph of the file: the engine takes a style's look beside one, whatever style that has. */
  #beside(edit: number): AnchorId {
    for (const { line } of usesOf(this.#layout)) if (line.kind !== "row" && this.#standing(line)) return line.line;
    throw new Unwritten({ edit, code: "body_empty", said: "The file has no paragraph outside its tables beside which a style can be written: put a line of text in it first." });
  }

  /** The operation that gives a style what of the look it has not; null for none. */
  #format(edit: number, style: string, given: Partial<Look>): Omit<Partial<SetParagraph>, "op" | "anchor"> | null {
    const { sheet, numbering } = this.#now;
    const id = idNamed(sheet, style);
    const lacked = id === undefined ? lackedStyle(sheet, style) : null;
    const [as, of] = [lacked?.sheet ?? sheet, id ?? lacked?.id ?? null];
    const asks = other(given, lookOf({ sheet: as, numbering }, of));
    const bare = Object.entries(asks).find(([k, v]) => (v === null && k !== "fill" && k !== "color") || (k === "border" && (v as Look["border"]).sides === "other"));
    if (bare !== undefined)
      throw new Unwritten({ edit, code: "look_unread", said: `\`${bare[0]}\` of the style ${style} cannot be made ${bare[1] === null ? "null" : "other"}, which \`read\` gives where the file says none that these words name: give it a value, or leave it out.` });
    if (Object.keys(asks).length === 0) return null;
    const format = formatOf(asks, styleParaProps(as, of).bidi === true, styleLookOf(as, of, ["latin", "eastAsia", "complex"]).fonts !== undefined);
    if (of !== null) this.#now = { sheet: restyledSheet(as, of, { op: "set_paragraph", anchor: "" as AnchorId, ...format }), numbering };
    return format;
  }

  async look(edit: number, style: string, given: Partial<Look>): Promise<void> {
    const ofStyle = idNamed(this.#now.sheet, style) ?? style;
    const format = this.#format(edit, style, given);
    if (format === null) return;
    const wrote = await this.#draft.write([{ edit, op: { op: "set_paragraph", anchor: this.#beside(edit), toStyle: true, ofStyle, ...format } }]);
    const name = style.trim().toLowerCase();
    if (wrote.size > 0 && !this.#draft.styles.has(name)) this.#draft.styles.set(name, edit);
  }

  /** A new style; with `written`, one that is on the draft already, taken into account for those after it. */
  async make({ edit, style, like, look }: Made, written: boolean): Promise<void> {
    if (!written) {
      await this.#draft.write([{ edit, op: { op: "make_style", name: style, like: idNamed(this.#now.sheet, like) ?? like } }]);
      this.#draft.styles.set(style.toLowerCase(), edit);
    }
    this.#now = { ...this.#now, sheet: sheetWithNew(viewOf(this.#layout.doc).wdoc, this.#now.sheet, style, idNamed(this.#now.sheet, like) ?? like) };
    if (written) this.#format(edit, style, look);
    else await this.look(edit, style, look);
  }

  async put({ edit, lines, style }: Extract<Asked, { k: "style" }>): Promise<void> {
    const id = idNamed(this.#now.sheet, style) ?? style;
    await this.#draft.write(lines.map((l) => ({ edit, op: { op: "set_style", anchor: l.line, style: id } satisfies DocOp })));
  }
}

/** The new styles of a call, each after the one of them it is like. */
function inOrder(asked: readonly Asked[]): Made[] {
  const left = new Map(asked.flatMap((a) => (a.k === "new_style" ? [[a.style.toLowerCase(), a] as const] : [])));
  const out: Made[] = [];
  const take = (a: Made): void => {
    left.delete(a.style.toLowerCase());
    const like = left.get(a.like.trim().toLowerCase());
    if (like !== undefined) take(like);
    out.push(a);
  };
  for (const a of [...left.values()]) if (left.has(a.style.toLowerCase())) take(a);
  return out;
}

export async function makeStyles(draft: Draft, layout: Layout, asked: readonly Asked[]): Promise<void> {
  const s = new Styles(draft, layout, () => true);
  for (const a of inOrder(asked)) await s.make(a, false);
}

/** The looks, then the lines that take a style. */
export async function writeStyles(draft: Draft, layout: Layout, asked: readonly Asked[], places: Places): Promise<void> {
  if (!asked.some((a) => a.k === "look" || a.k === "style")) return;
  const s = new Styles(draft, layout, places.standing);
  for (const a of inOrder(asked)) await s.make(a, true);
  for (const a of asked) if (a.k === "look") await s.look(a.edit, a.style, a.look);
  for (const a of asked) if (a.k === "style") await s.put(a);
}
