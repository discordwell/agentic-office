// core/pdf/print: lines of words put on a page as part of its own print: like the line they follow or as they say, in
// a font that holds their letters, of which only those letters go into the file. Each is set, broken and placed on
// free paper before anything is written; a line with no room, or with letters no font at hand holds, says so.
import type { Rect } from "@agentic-office/types";
import { PartFont } from "../face/part.ts";
import type { ObjectDoc } from "../objects/index.ts";
import { catalogOf, displaySize, type PdfModel } from "../read/index.ts";
import { textAt } from "../read/values.ts";
import type { Page } from "../words/page.ts";
import { beforeOf, footOf, type Before } from "./before.ts";
import { bareArea, bareSpot, plainStep, roleOf } from "./bare.ts";
import type { Fonts, SetRun, SetText } from "./choose.ts";
import { lineOf, rowsIn, type Done, type SetLine } from "./done.ts";
import { entryOf, entryRows } from "./entry.ts";
import { House, type Role } from "./house.ts";
import { likeOf, lookNow } from "./like-near.ts";
import { blockAt, entryOfLine, figure, FOOT, type NewAnswer, type NewLine, type NewRefusal } from "./lines.ts";
import type { Look } from "./look.ts";
import { Patterns, type Like } from "./pattern.ts";
import { baseAt, boxOfRow, filled, freeDown, placedAt, rowsOf, Taken, textArea, type PlacedRow, type Spot } from "./place.ts";
import { amongOf, type Among } from "./rows.ts";
import { regionOf, settable, shaped, type Region } from "./script.ts";
import { LikeSetter, type SetPieces } from "./set-like.ts";
import { movedRect, type Opening } from "./shift.ts";
import { amongLike, amongText, roomFor, type Room, type Standing } from "./stand.ts";
import type { LineMark } from "./tags.ts";
import { besides, inContents, thereOf } from "./there.ts";
import type { DrawnLine } from "./write.ts";

/** A line's letters, a contents entry's dots and number among them. */
const textOf = (words: string, number: string | null): string => (number === null ? words : `${words}.${number}`);

const fontNames = (sets: readonly SetText[]): string[] => [
  ...new Set(sets.flatMap((s) => s.runs.map((r) => (r.font instanceof PartFont ? r.font.family : r.font.baseFont.replace(/^[A-Z]{6}\+|-Regular$/gu, ""))))),
];
/** The letters of a row alone, without what it reaches over and under them, which rows as close as theirs share. */
const tight = (r: PlacedRow, size: number): Rect => ({ x0: r.x, x1: r.x + r.width, top: r.base - 0.7 * size, bottom: r.base + 0.05 * size });

interface Setting extends SetText {
  readonly rows: (room: number) => (readonly SetRun[])[] | null;
}

/** The page's lines put on it one after another. */
export class Printer {
  private readonly doc: ObjectDoc;
  private readonly model: PdfModel;
  /** The page as it is with the lines so far: what stood in their way moved down. */
  private p: Page;
  private readonly fonts: Fonts;
  private taken: Taken;
  /** Where new and changed lines stand. */
  private added: Rect[];
  private readonly done = new Map<NewLine, Done>();
  private readonly foot: number;
  private readonly house: House;
  /** The page has no print of its own but what runs on every page. */
  private readonly bare: boolean;
  /** The new lines of such a page, which are to look alike; none on any other. */
  private readonly among: readonly NewLine[];
  /** Nothing on the page is to be moved. */
  private readonly still: boolean;
  /** `fresh`: the page's new lines; `changed`: where its changed ones are to stand. */
  constructor(doc: ObjectDoc, model: PdfModel, p: Page, fonts: Fonts, of: { readonly fresh: readonly NewLine[]; readonly changed: readonly Rect[]; readonly still: boolean }) {
    const { fresh, changed, still } = of;
    [this.doc, this.model, this.p, this.fonts] = [doc, model, p, fonts];
    this.house = new House(doc, model, model.pages.indexOf(p.page));
    this.bare = p.page.blocks.every((b) => FOOT.has(b.kind) || b.kind === "header");
    this.among = this.bare ? fresh : [];
    this.foot = footOf(model, p.page);
    this.added = [...changed];
    this.still = still;
    this.taken = this.takenOn(p, this.added);
  }

  private takenOn(p: Page, added: readonly Rect[]): Taken {
    const taken = new Taken(p, this.model);
    for (const r of added) taken.add(r);
    return taken;
  }

  /** The new line that `l` follows, one not printed passed over. */
  private after(l: NewLine): Done | null {
    let after = l.after;
    while (after !== null && !this.done.has(after)) after = after.after;
    return after === null ? null : (this.done.get(after) ?? null);
  }
  /** The line the new one follows, as it stands; null at a page's start. */
  private before(l: NewLine): Before | null {
    const had = this.after(l);
    const [top, row] = [had?.rows[0], had?.rows.at(-1)];
    if (had !== null && top !== undefined && row !== undefined)
      return { base: row.base, from: top.x, to: top.x + top.width, size: had.size, side: had.side, step: had.step, role: had.role, own: had.own };
    return this.bare ? null : beforeOf(this.p, this.model, blockAt(this.p, l.under), l.row);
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

  /** What is over a line where it would stand, once the page has made room for it; null for free paper. */
  private onIn(room: Extract<Room, { page: Page }>, boxes: readonly Rect[]): Rect | "edge" | null {
    const moved = room.opening === null ? this.added : this.added.map((r) => movedRect([room.opening as Opening], r));
    const taken = this.takenOn(room.page, moved);
    return boxes.map((b) => taken.under(b, 0)).find((x) => x !== null) ?? null;
  }

  /** The page takes a line, with the room made for it. */
  private put(l: NewLine, set: SetLine, room: Extract<Room, { page: Page }>): Done {
    const { opening } = room;
    if (opening !== null) {
      this.p = room.page;
      this.added = this.added.map((r) => movedRect([opening], r));
      for (const [k, d] of this.done) {
        const goes = (r: PlacedRow): boolean => r.base > opening.level && r.base <= opening.end;
        const now = (rows: readonly PlacedRow[]): PlacedRow[] => rows.map((r) => (goes(r) ? { ...r, base: r.base + opening.by } : r));
        if (d.rows.some(goes)) this.done.set(k, { ...d, rows: now(d.rows), pieces: d.pieces.map((x) => ({ ...x, rows: now(x.rows) })) });
      }
    }
    this.added.push(...set.rows.map((r) => boxOfRow(r, set.size)));
    this.taken = this.takenOn(this.p, this.added);
    const down = this.downOf(set.rows[0]?.base ?? 0, set.size);
    const done = { ...set, line: l, down, by: room.by, goes: null };
    this.done.set(l, done);
    return done;
  }

  private downOf(base: number, size: number): number {
    return Math.max(0, Math.round((100 * (base - 0.88 * size)) / displaySize(this.p.page).h));
  }

  /** What is in the way of a line, and what would be free for it. */
  private inTheWay(l: NewLine, on: Rect | "edge", rows: readonly PlacedRow[], size: number, lines: number | null): NewAnswer {
    const free = freeDown(this.taken, rows, size, displaySize(this.p.page).h);
    return { line: l, refused: { why: "taken", on: on === "edge" ? on : this.onAt(on), down: this.downOf(rows[0]?.base ?? 0, size), free, lines } };
  }

  /** A line's letters as those of the rows it is like, or why they cannot be set. */
  private setAs(l: NewLine, like: Like): SetPieces | { readonly line: NewLine; readonly refused: NewRefusal } {
    const { page } = this.p;
    const setter = new LikeSetter(this.fonts, page.lines.map((x) => x.text).join(" "), textAt(this.doc, catalogOf(this.doc), "Lang"), textArea(this.model, page).x1);
    const set = setter.setAs(l, like);
    if ("missing" in set) return { line: l, refused: { why: "letters", missing: set.missing } };
    return "wide" in set ? { line: l, refused: { why: "wide", size: set.wide } } : set;
  }

  /** An entry of a contents list the page has already, with the number it lacks; null for one that is new. */
  private printThere(l: NewLine, like: Like, among: Among): NewAnswer | null {
    const now = entryOfLine(l);
    const there = now === null || !inContents(this.p, like) ? null : thereOf(this.p, among.rows, l, now, like);
    if (now === null || there === null) return null;
    if (there.number !== null && figure(there.number) !== figure(now.number)) return { line: l, refused: { why: "there", says: there.number } };
    const set = this.setAs(l, like);
    if ("refused" in set) return set;
    const pieces = set.pieces.map((x) => ({ ...x, rows: x.rows.map((r) => ({ ...r, base: r.base + there.row.last })) }));
    const title = like.how.kind === "entry" ? like.how.of : pieces[0]?.of;
    const lacks = there.number === null ? pieces.slice(pieces.findIndex((x) => x.of === title) + 1) : [];
    const { size } = set.look;
    const on = lacks.flatMap((x) => x.rows.map((r) => this.taken.under(tight(r, x.size), 0))).find((x) => x !== null) ?? null;
    if (on !== null) return this.inTheWay(l, on, rowsIn(lacks), size, null);
    const as = { look: set.look, rows: rowsIn(pieces), pieces, lacks, there: there.row, size, instead: set.instead, fonts: fontNames(set.sets), side: "left", step: null, role: roleOf(l, false), own: false, like } as const;
    return this.put(l, as, { page: this.p, by: 0, opening: null });
  }

  /** A line among rows of its kind: set as they are, and what stands under it moved down. */
  private printAmong(l: NewLine, like: Like, among: Among, follows: boolean): NewAnswer {
    const set = this.setAs(l, like);
    if ("refused" in set) return set;
    const { size } = set.look;
    const title = set.pieces.find((x) => like.how.kind === "entry" && x.of === like.how.of)?.rows ?? [];
    const at = amongLike(this.p, among, like, { size, rows: rowsIn(set.pieces), title }, follows);
    const pieces = set.pieces.map((x) => ({ ...x, rows: x.rows.map((r) => ({ ...r, base: r.base + at.base + this.offBase(like, x.of) })) }));
    const rows = rowsIn(pieces);
    const boxes = pieces.flatMap((x) => x.rows.map((r) => tight(r, x.size)));
    const room = this.room(among, at, rows, size);
    if ("lines" in room) return this.inTheWay(l, among.next?.rect ?? "edge", rows, size, room.lines);
    const on = this.onIn(room, boxes);
    if (on !== null) return this.inTheWay(l, on, rows, size, null);
    const step = at.gap;
    return this.put(l, { look: set.look, rows, pieces, lacks: null, there: null, size, instead: set.instead, fonts: fontNames(set.sets), side: "left", step, role: roleOf(l, false), own: false, like }, room);
  }

  /** How far under its row's baseline a letter stands, as the mark of a point or a cell in other letters may. */
  private offBase({ row }: Like, of: number | null): number {
    const y = this.p.chars[of ?? -1]?.origin.y;
    return [row.first, row.last].flatMap((b) => (y !== undefined && Math.abs(y - b) < 3 ? [y - b] : []))[0] ?? 0;
  }

  private room(among: Among, at: Standing, rows: readonly PlacedRow[], size: number): Room {
    return roomFor(this.p, this.model, among.next, at, rows.at(-1)?.base ?? at.base, { size, foot: this.foot, added: this.added, fixed: this.still });
  }

  print(l: NewLine): NewAnswer {
    const text = settable(l.text);
    const odd = shaped(text);
    if (odd.length > 0) return { line: l, refused: { why: "shaped", missing: odd } };
    const { page } = this.p;
    if (page.text === "scanned" && l.said.down === null && l.after === null) return { line: l, refused: { why: "where" } };
    const had = this.after(l);
    const among = this.bare || l.said.down !== null || page.text === "scanned" ? null : amongOf(this.p, l, blockAt(this.p, l.under), had === null ? null : lineOf(had));
    const like = among === null ? null : new Patterns(this.doc, this.p, textArea(this.model, page)).like(l, had === null ? besides(this.p, among, l) : { ...among, over: had.like?.row ?? null });
    const mended = among === null || like === null ? null : this.printThere(l, like, among);
    if (mended !== null) return mended;
    if (l.mends === true) return { line: l, refused: { why: "there", says: null } };
    if (among !== null && like !== null) return this.printAmong(l, like, among, had?.like != null);
    if (l.cells !== null && l.number === null) return { line: l, refused: { why: "cells" } };
    return this.printText(l, text, among);
  }

  /** A line set like the text or the headings near it. */
  private printText(l: NewLine, text: string, among: Among | null): NewAnswer {
    const { page } = this.p;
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
    const placed = placedAt(rows, look.size, look.leading * look.size, spot);
    const as = (at: readonly PlacedRow[]): SetLine => ({
      look,
      rows: at,
      pieces: [{ rows: at, size: look.size, colour: look.colour, cell: 0, of: null }],
      lacks: null,
      there: null,
      size: look.size,
      instead: set.instead,
      fonts: fontNames([set]),
      side: spot.side,
      step: before?.step ?? null,
      role,
      own: !free || before?.own === true,
      like: null,
    });
    const at = among === null ? null : amongText(this.p, among, before, this.house, { base: spot.base, size: look.size, role });
    const room = at === null || among === null ? null : this.room(among, at, placed, look.size);
    if (room !== null && "page" in room && room.opening !== null && this.onIn(room, placed.map((r) => tight(r, look.size))) === null) return this.put(l, as(placed), room);
    const eased = this.eased(placed, look.size, l.said.down === null ? before : null);
    const on = eased.map((r) => this.taken.under(boxOfRow(r, look.size), look.size)).find((x) => x !== null) ?? null;
    if (this.bare && l.said.down === null && (eased.at(-1)?.base ?? 0) > area.bottom)
      return { line: l, refused: { why: "taken", on: "foot", down: this.downOf(eased[0]?.base ?? spot.base, look.size), free: null, lines: null } };
    if (on !== null) return this.inTheWay(l, on, eased, look.size, room !== null && "lines" in room ? room.lines : null);
    return this.put(l, as(eased), { page: this.p, by: 0, opening: null });
  }

  /** The lines printed so far, in the order they were asked for. */
  get printed(): readonly Done[] {
    return [...this.done.values()];
  }
  /** The page with the room made for them. */
  get page(): Page {
    return this.p;
  }

  /** They as they are drawn, each piece inside its mark where `marks` has one. */
  drawn(marks: ReadonlyMap<NewLine, readonly LineMark[]>): DrawnLine[] {
    return [...this.done].flatMap(([l, d]) =>
      (d.lacks ?? d.pieces).map(({ rows, size, colour }, k) => {
        const m = marks.get(l)?.[k];
        return { rows, size, colour, mark: m === undefined ? null : m.mcid === null ? "/Artifact BMC" : `/${m.type} <</MCID ${m.mcid}>> BDC` };
      }),
    );
  }
}

export { boxesOfLine, lettersOfLine } from "./done.ts";
export type { NewAnswer, NewLine, NewRefusal, Printed, Ran, Said } from "./lines.ts";
export { inPlaceOf, nameKey, NO_FONTS, type FaceAsk, type MachineFonts, type Style } from "./shelf.ts";
