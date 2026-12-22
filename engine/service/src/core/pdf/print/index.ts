// core/pdf/print: lines of words put on a page as part of its own print: like the line they follow or as they say, in
// a font that holds their letters, of which only those letters go into the file. Each is set, broken and placed on
// free paper before anything is written; a line with no room, or with letters no font at hand holds, says so.
import type { Rect } from "@agentic-office/types";
import { PartFont } from "../face/part.ts";
import type { ObjectDoc } from "../objects/index.ts";
import { catalogOf, displaySize, type PageModel, type PdfModel } from "../read/index.ts";
import { textAt } from "../read/values.ts";
import type { Page } from "../words/page.ts";
import type { PlannedLetter } from "../words/planned.ts";
import { sideOf, type Side } from "../words/side.ts";
import { bareArea, bareSpot, plainStep, roleOf } from "./bare.ts";
import type { Fonts, SetRun, SetText } from "./choose.ts";
import { entryOf, entryRows } from "./entry.ts";
import { House, type Role } from "./house.ts";
import { linesOf, nearestLook, type Look } from "./look.ts";
import { baseAt, boxOfRow, filled, freeDown, placedAt, rowsOf, Taken, textArea, type PlacedRow, type Spot } from "./place.ts";
import { regionOf, settable, shaped, type Region } from "./script.ts";
import type { LineMark } from "./tags.ts";
import type { DrawnLine } from "./write.ts";

/** A new line of a page's file: what it follows, its words, and what it says of its place and look. */
export interface NewLine {
  /** From 1. */
  readonly page: number;
  /** The block of the page it follows, from 0, or none at the page's start; `after`: the new line it follows, if one. */
  readonly under: number | null;
  readonly after: NewLine | null;
  readonly text: string;
  /** The page number of a contents entry, whose title `text` is; null for a line of words. */
  readonly number: string | null;
  /** 1: after one "#", the heading that opens a page where it is its first line; 2: after more, one under that; 0: text. */
  readonly heading: 0 | 1 | 2;
  readonly said: Said;
}
/** What a line says of itself; null for what it leaves to the lines round it. */
export interface Said {
  /** Percents of the page as it is shown, to the top of the letters and to their left. */
  readonly down: number | null;
  readonly across: number | null;
  readonly side: "left" | "right" | "centre" | null;
  readonly size: number | null;
  /** "#rrggbb". */
  readonly colour: string | null;
  readonly bold: boolean | null;
  readonly italic: boolean | null;
  readonly font: string | null;
}

export type NewRefusal =
  /** Letters no font of the file or the machine holds. */
  | { readonly why: "letters"; readonly missing: readonly string[] }
  /** Letters that join, stack or run to the left, which ao does not set. */
  | { readonly why: "shaped"; readonly missing: readonly string[] }
  /** On a scan, whose picture's words ao cannot keep clear of, and it says no place. */
  | { readonly why: "where" }
  /** A word wider than the paper's text, at this size. */
  | { readonly why: "wide"; readonly size: number }
  /** What the page has where the line would stand, the foot of the file's text among it, and how far down it would stand free. */
  | { readonly why: "taken"; readonly on: { readonly words: string } | "edge" | "foot" | "drawing"; readonly down: number; readonly free: number | null };

export interface Printed {
  readonly line: NewLine;
  readonly look: Look;
  readonly rows: readonly PlacedRow[];
  readonly size: number;
  /** How far down the page its letters' top is, in whole percents. */
  readonly down: number;
  readonly instead: SetText["instead"];
  /** The fonts it is set in: a family of the machine's, or a font of the file's by its name there. */
  readonly fonts: readonly string[];
}
/** A line that runs in the margins of the file's pages: printed where theirs stands, or `there`, on the page already. */
export interface Ran {
  readonly line: NewLine;
  readonly runs: { readonly there: boolean; readonly row: "top" | "bottom" | null; readonly text: string };
}
export type NewAnswer = Printed | Ran | { readonly line: NewLine; readonly refused: NewRefusal };

const PLAIN: Look = {
  size: 11,
  colour: "#000000",
  style: { bold: false, italic: false, serif: false, fixed: false },
  fonts: { wide: null, plain: null },
  leading: 1.25,
};

const looksAlike = (a: Look, b: Look | null): boolean => a.size === b?.size && a.colour === b.colour;

/** The look a line starts from: its kind's nearest, a heading's over a file without one a half larger and bold. */
function likeOf(doc: ObjectDoc, model: PdfModel, p: Page, l: NewLine, role: Role, house: House): Look {
  const { page } = p;
  const from = (blockAt(p, l.under) ?? -1) + 1;
  const text = nearestLook(doc, model, page, from, "text");
  if (l.heading === 0) return text ?? nearestLook(doc, model, page, from, "heading") ?? PLAIN;
  const heading = nearestLook(doc, model, page, from, "heading");
  // The heading that opens a page is no pattern for one lower down on it, where the file has a kind for those.
  if (heading !== null) return role === "part" && looksAlike(heading, house.look("open")) ? (house.look("part") ?? heading) : heading;
  const base = text ?? PLAIN;
  return { ...base, size: Math.round(base.size * 1.5), style: { ...base.style, bold: true }, fonts: { wide: null, plain: null } };
}

/** The look a line has: what it says over what it is like; a style of its own takes no font of the other's. */
function lookNow(like: Look, s: Said): Look {
  const [bold, italic] = [s.bold ?? like.style.bold, s.italic ?? like.style.italic];
  const own = bold === like.style.bold && italic === like.style.italic;
  return {
    ...like,
    size: s.size ?? like.size,
    colour: s.colour ?? like.colour,
    style: { ...like.style, bold, italic },
    fonts: own ? like.fonts : { wide: null, plain: null },
  };
}

interface Before {
  readonly base: number;
  /** Where its first line starts and its last ends. */
  readonly from: number;
  readonly to: number;
  readonly size: number;
  readonly side: Side;
  readonly step: number | null;
  readonly role: Role;
  /** It said its side or place, which a line after it that says none keeps to. */
  readonly own: boolean;
}

const FOOT: ReadonlySet<string> = new Set(["footer", "page_number"]);

/**
 * The place among a page's blocks of the one its file's line `under` prints, or for the page's foot of the text's last
 * over it, as a line written after the page's number goes on with the text; null at the page's start.
 */
export function blockAt(p: Page, under: number | null): number | null {
  if (under === null) return null;
  const anchor = p.blocks[under]?.view.anchor;
  const k = p.page.blocks.findIndex((b) => b.anchor === anchor);
  const at = k < 0 ? Math.min(under, p.page.blocks.length - 1) : k;
  if (!FOOT.has(p.page.blocks[at]?.kind ?? "")) return at;
  const last = p.page.blocks.slice(0, at).findLastIndex((b) => !FOOT.has(b.kind) && b.kind !== "header");
  return last < 0 ? at : last;
}

/** A line's letters, a contents entry's dots and number among them. */
const textOf = (words: string, number: string | null): string => (number === null ? words : `${words}.${number}`);

interface Setting extends SetText {
  readonly rows: (room: number) => (readonly SetRun[])[] | null;
}

/** The page's lines put on it one after another. */
export class Printer {
  private readonly doc: ObjectDoc;
  private readonly model: PdfModel;
  private readonly p: Page;
  private readonly fonts: Fonts;
  private readonly taken: Taken;
  private readonly done = new Map<NewLine, Printed & Pick<Before, "side" | "step" | "role" | "own">>();
  private readonly house: House;
  /** The page has no print of its own but what runs on every page. */
  private readonly bare: boolean;
  /** The new lines of such a page, which are to look alike; none on any other. */
  private readonly among: readonly NewLine[];
  /** `fresh`: the page's new lines; `changed`: where its changed ones are to stand. */
  constructor(doc: ObjectDoc, model: PdfModel, p: Page, fonts: Fonts, fresh: readonly NewLine[], changed: readonly Rect[]) {
    [this.doc, this.model, this.p, this.fonts] = [doc, model, p, fonts];
    this.house = new House(doc, model, model.pages.indexOf(p.page));
    this.bare = p.page.blocks.every((b) => FOOT.has(b.kind) || b.kind === "header");
    this.among = this.bare ? fresh : [];
    this.taken = new Taken(p, model);
    for (const r of changed) this.taken.add(r);
  }

  /** The line the new one follows, as it stands, one not printed passed over; null at a page's start. */
  private before(l: NewLine): Before | null {
    let after = l.after;
    while (after !== null && !this.done.has(after)) after = after.after;
    const had = after === null ? undefined : this.done.get(after);
    const [top, row] = [had?.rows[0], had?.rows.at(-1)];
    if (had !== undefined && top !== undefined && row !== undefined)
      return { base: row.base, from: top.x, to: top.x + top.width, size: had.size, side: had.side, step: had.step, role: had.role, own: had.own };
    if (this.bare) return null;
    const { page, lines } = this.p;
    const n = blockAt(this.p, l.under);
    const b = n === null ? undefined : page.blocks[n];
    const level = b?.lines.filter((i) => page.lines[i]?.dir === 0) ?? [];
    const [first, k] = [level[0], level.at(-1)];
    const line = k === undefined ? undefined : page.lines[k];
    const [start, end] = [lines.at[first ?? -1], lines.at[k ?? -1]];
    if (b === undefined || k === undefined || line === undefined || start === undefined || end === undefined) return null;
    return {
      base: line.base,
      from: start.from,
      to: end.to,
      size: Math.max(1, ...line.spans.map((s) => s.size)),
      side: b.kind === "table" ? "left" : sideOf(lines, k, b.lines),
      own: false,
      role: b.kind === "heading" ? (n === 0 ? "open" : "part") : b.kind === "list_item" ? "item" : "text",
      // A table's last row has its cells' room under it, and then the text's.
      step: b.kind === "table" ? 2.2 * Math.max(1, ...line.spans.map((s) => s.size)) : (this.stepTo(level, page.blocks[(n ?? 0) - 1]) ?? this.apart(level, page.blocks[(n ?? 0) - 1])),
    };
  }

  /**
   * How far entries stand apart that are a line each, as the last of `level`, the lines of a block, and the one over
   * it; null where they are a paragraph's, which one ends at the text's side to run on in the next.
   */
  private stepTo(level: readonly number[], above: PageModel["blocks"][number] | undefined): number | null {
    const { page, lines } = this.p;
    const k = level.at(-1) ?? -1;
    const over = level.at(-2) ?? above?.lines.at(-1) ?? -1;
    const [line, before, at, up] = [page.lines[k], page.lines[over], lines.at[k], lines.at[over]];
    if (line === undefined || before === undefined || at === undefined || up === undefined || before.dir !== 0) return null;
    const size = Math.max(1, ...line.spans.map((s) => s.size));
    const step = line.base - before.base;
    const short = up.to < textArea(this.model, page).x1 - 4 * size;
    return short && Math.abs(up.from - at.from) < 2 && step > 0.9 * size && step < 3 * size ? step : null;
  }

  /** How far a paragraph's first line, of `level`, stands under the last of the one above it with the same left. */
  private apart(level: readonly number[], above: PageModel["blocks"][number] | undefined): number | null {
    const { page, lines } = this.p;
    const [a, b] = [above?.kind === "table" ? -1 : (above?.lines.at(-1) ?? -1), level[0] ?? -1];
    const [over, line, up, at] = [page.lines[a], page.lines[b], lines.at[above?.lines[0] ?? -1], lines.at[b]];
    if (over === undefined || line === undefined || up === undefined || at === undefined || over.dir !== 0) return null;
    const [was, size] = [over, line].map((l) => Math.max(1, ...l.spans.map((s) => s.size)));
    const step = line.base - over.base;
    return was === size && Math.abs(up.from - at.from) < 2 && step > 1.1 * (size ?? 1) && step < 4 * (size ?? 1) ? step : null;
  }

  /** From the line before to a line of `role`: as the page shows it, else as the file does. */
  private gap(before: Before, role: Role, size: number): number {
    const shown = this.house.step(before.role, role);
    return (before.role === role ? (before.step ?? shown) : (shown ?? before.step)) ?? plainStep(before.size, size, role);
  }

  private spot(l: NewLine, role: Role, size: number, before: Before | null): Spot {
    const { w, h } = displaySize(this.p.page);
    const area = textArea(this.model, this.p.page);
    const said = l.said.side ?? (l.said.across === null ? (before?.side ?? "left") : "left");
    const side = said === "both" || l.number !== null ? "left" : said;
    const [from, to] = l.said.side === null && before !== null ? [Math.min(before.from, area.x1 - size), Math.max(area.x1, before.to)] : [area.x0, area.x1];
    const middle = l.said.side === null && before !== null && side === "centre" ? (before.from + before.to) / 2 : w / 2;
    const x = l.said.across !== null ? (l.said.across / 100) * w : side === "right" ? (l.said.side === null ? (before?.to ?? to) : to) : side === "centre" ? middle : from;
    const gap = before === null ? 0 : this.gap(before, role, size);
    const base =
      l.said.down !== null
        ? baseAt(l.said.down, h, size)
        : before !== null
          ? before.base + gap
          : baseAt((100 * area.top) / h, h, size);
    const room = side === "centre" ? 2 * Math.min(x - area.x0, area.x1 - x) : side === "right" ? x - area.x0 : area.x1 - x;
    return { side, x, room, base };
  }

  /**
   * The rows where they stand, or as little further down as is free, up to two lines and over no other text, where the
   * line they follow, `before`, is alone what sets their place.
   */
  private eased(rows: readonly PlacedRow[], size: number, before: Before | null): readonly PlacedRow[] {
    const top = rows[0];
    if (before === null || top === undefined) return rows;
    const free = (by: number): PlacedRow[] | null => {
      const all = rows.map((r) => ({ ...r, base: r.base + by }));
      return all.every((r) => this.taken.under(boxOfRow(r, size), size) === null) ? all : null;
    };
    for (let by = 0; by <= 2.4 * size; by += size / 5) {
      const box = boxOfRow({ ...top, base: top.base + by }, size);
      const passed = this.p.page.lines.some((q) => q.base > before.base + 0.5 * size && q.rect.bottom < box.bottom && q.rect.x0 < box.x1 && q.rect.x1 > box.x0);
      const all = passed ? null : free(by);
      if (all !== null || passed) return all ?? rows;
    }
    return rows;
  }

  /** What a line would stand on: words, as the page prints them, or a line or picture. */
  private onAt(r: Rect): { words: string } | "drawing" {
    const l = this.p.page.lines.find((q) => q.rect.x0 < r.x1 && r.x0 < q.rect.x1 && q.rect.top < r.bottom && r.top < q.rect.bottom);
    return l === undefined ? "drawing" : { words: l.text.trim() };
  }

  /** A line's look as the file sets such lines, on a page with no print of its own, or as the lines near it have it. */
  private lookFor(l: NewLine, role: Role): Look {
    const style = this.bare ? this.house.look(role) : null;
    return lookNow(style ?? likeOf(this.doc, this.model, this.p, l, role, this.house), l.said);
  }

  /** Where a line goes, and the sides it may use there; `free`: it said none, so it may start at the text's side. */
  private standFor(l: NewLine, role: Role, size: number, before: Before | null): { readonly spot: Spot; readonly area: Rect; readonly free: boolean } {
    const free = l.said.across === null && l.said.side === null;
    if (!this.bare || !free || before?.own === true) return { spot: this.spot(l, role, size, before), area: textArea(this.model, this.p.page), free };
    const area = bareArea(this.model, this.p.page, this.house, size);
    return { spot: bareSpot(l, { role, size, page: this.p.page, house: this.house, area }, before), area, free };
  }

  /** The rows of a line, those of a text the file sets from side to side as wide as their room. */
  private rowsFor(set: Setting, role: Role, spot: Spot, size: number, before: Before | null): (readonly SetRun[])[] | null {
    const rows = set.rows(spot.room);
    const wide = role === "text" && spot.side === "left" && (this.bare ? this.house.filled() : before?.side === "both");
    return rows === null || !wide ? rows : filled(rows, spot.room, size);
  }

  /** A line's words set in their fonts, and the rows they make in a room; or the letters no font at hand holds. */
  private setLine(l: NewLine, text: string, look: Look, region: Region): Setting | { readonly missing: readonly string[] } {
    const alike = this.among.filter((x) => x.heading === l.heading && x.said.font === l.said.font);
    const set = this.fonts.set(textOf(text, l.number), alike.map((x) => textOf(settable(x.text), x.number)).join(""), look, l.said.font, region);
    if ("missing" in set) return set;
    if (l.number === null) return { ...set, rows: (room) => rowsOf(set.runs, look.size, room) };
    const entry = entryOf(set.runs, [...text].length);
    return { ...set, rows: (room) => entryRows(entry, look.size, room) };
  }

  print(l: NewLine): NewAnswer {
    const text = settable(l.text);
    const odd = shaped(text);
    if (odd.length > 0) return { line: l, refused: { why: "shaped", missing: odd } };
    const { page } = this.p;
    if (page.text === "scanned" && l.said.down === null && l.after === null) return { line: l, refused: { why: "where" } };
    const before = this.before(l);
    const role = roleOf(l, before === null);
    const look = this.lookFor(l, role);
    const region = regionOf(text, [...this.among, ...page.lines].map((x) => x.text).join(" "), textAt(this.doc, catalogOf(this.doc), "Lang"));
    const set = this.setLine(l, text, look, region);
    if ("missing" in set) return { line: l, refused: { why: "letters", missing: set.missing } };
    const { spot: near, area, free } = this.standFor(l, role, look.size, before);
    const beside = this.rowsFor(set, role, near, look.size, before);
    // Under words at the page's far side a line of its own that has no room there starts at the text's side.
    const own = beside === null && free;
    const spot: Spot = own ? { ...near, side: "left", x: area.x0, room: area.x1 - area.x0 } : near;
    const rows = own ? this.rowsFor(set, role, spot, look.size, before) : beside;
    if (rows === null) return { line: l, refused: { why: "wide", size: look.size } };
    const placed = this.eased(placedAt(rows, look.size, look.leading * look.size, spot), look.size, l.said.down === null ? before : null);
    const on = placed.map((r) => this.taken.under(boxOfRow(r, look.size), look.size)).find((x) => x !== null);
    const past = this.bare && l.said.down === null && (placed.at(-1)?.base ?? 0) > area.bottom;
    const down = Math.max(0, Math.round((100 * ((placed[0]?.base ?? spot.base) - 0.88 * look.size)) / displaySize(page).h));
    if (past) return { line: l, refused: { why: "taken", on: "foot", down, free: null } };
    if (on !== undefined && on !== null) {
      const { h } = displaySize(page);
      return { line: l, refused: { why: "taken", on: on === "edge" ? on : this.onAt(on), down, free: freeDown(this.taken, placed, look.size, h) } };
    }
    for (const r of placed) this.taken.add(boxOfRow(r, look.size));
    const done: Printed = {
      line: l,
      look,
      rows: placed,
      size: look.size,
      down,
      instead: set.instead,
      fonts: [...new Set(set.runs.map((r) => (r.font instanceof PartFont ? r.font.family : r.font.baseFont.replace(/^[A-Z]{6}\+/u, ""))))],
    };
    this.done.set(l, { ...done, side: spot.side, step: before?.step ?? null, role, own: !free || before?.own === true });
    return done;
  }

  /** The lines printed so far, in the order they were asked for. */
  get printed(): readonly NewLine[] {
    return [...this.done.keys()];
  }

  /** They as they are drawn, each inside its mark where `marks` has one. */
  drawn(marks: ReadonlyMap<NewLine, LineMark>): DrawnLine[] {
    return [...this.done].map(([l, d]) => {
      const m = marks.get(l);
      return { rows: d.rows, size: d.size, colour: d.look.colour, mark: m === undefined ? null : `/${m.type} <</MCID ${m.mcid}>> BDC` };
    });
  }
}

/** The boxes new lines stand in, and their letters as the page is to show them. */
export const boxesOfLine = (d: DrawnLine): Rect[] => d.rows.map((r) => boxOfRow(r, d.size));
export function lettersOfLine(d: DrawnLine): PlannedLetter[] {
  return d.rows.flatMap((r) => {
    let x = r.x;
    return r.runs.flatMap((run) =>
      run.letters.flatMap((l) => {
        const at = x;
        x += l.w * d.size;
        return l.ch === " " ? [] : [{ ch: l.ch, size: d.size, x: at, y: r.base }];
      }),
    );
  });
}
export { nameKey, NO_FONTS, type FaceAsk, type MachineFonts, type Style } from "./shelf.ts";
