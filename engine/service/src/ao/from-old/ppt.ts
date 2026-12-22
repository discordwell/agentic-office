// What stands in a PowerPoint 97 to 2003 deck (.ppt, [MS-PPT]): each slide's words, its notes and whether it is
// hidden, and the deck's tables, pictures, objects, comments and footers, read from its records. A save adds records to
// the end and a list of where each now stands, so the reader follows those lists from the last save back.
import { compoundFile } from "../../core/opc/ole2.ts";
import { workMeter } from "../../core/xml/index.ts";
import type { DeckSlide, DeckStands, DeckThing } from "./deck-types.ts";
import { artRecords, everyRecord, propertyOf, showsPicture, type ArtRecord } from "./office-art.ts";
import type { OldRead } from "./types.ts";
import { wordsIn } from "./words.ts";

const TYPE = {
  document: 0x03e8,
  slide: 0x03ee,
  slideAtom: 0x03ef,
  inList: 0x03f3,
  show: 0x03f9,
  macros: 0x0400,
  lists: 0x0ff0,
  edit: 0x0ff5,
  places: 0x1772,
  outline: 0x0f9e,
  textHead: 0x0f9f,
  chars: 0x0fa0,
  bytes: 0x0fa8,
  ownText: 0x0fba,
  footers: 0x0fd9,
  footerFlags: 0x0fda,
  objectOf: 0x0bc1,
  tagData: 0x138b,
  comment: 0x2ee0,
  group: 0xf003,
  shape: 0xf004,
} as const;
/** The marks in a text that a number, a date, a header or a footer is drawn in place of. */
const FIELDS = new Set([0x0fd8, 0x0ff7, 0x0ff8, 0x0ff9, 0x0ffa, 0x1015]);
const LOCKED = 0xf3d1c4df;
const [SLIDES, NOTES] = [0, 2];
const [FOOTER, COMMENT_TEXT] = [2, 1];
/** tableProperties: the group is a table where its lowest bit is set. */
const TABLE = 0x039f;
/** pibFlags: how a picture is kept, and its flag for one that stands in a file elsewhere. */
const [PICTURE_KEPT, LINKED] = [0x0106, 8];

const UTF16 = new TextDecoder("utf-16le");
const LATIN = new TextDecoder("windows-1252");

/** A slide or notes page as the deck's lists name it: its number, where it stands and its outline's texts. */
interface Listed {
  readonly id: number;
  readonly at: ArtRecord | null;
  readonly outline: readonly string[];
}

class PptReader {
  readonly #data: Uint8Array;
  readonly #view: DataView;
  readonly things: Record<DeckThing, number> = { tables: 0, pictures: 0, objects: 0, comments: 0 };
  readonly footers = new Set<string>();
  readonly comments: string[] = [];
  linked = 0;

  constructor(data: Uint8Array) {
    this.#data = data;
    this.#view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  }

  /** The record at an offset of the stream, or null for none there. */
  recordAt(offset: number): ArtRecord | null {
    return offset + 8 > this.#data.length ? null : (artRecords(this.#view, offset, this.#data.length).next().value ?? null);
  }

  /** Where each numbered record stands after the last save, the deck's own number, and whether the deck is locked. */
  places(lastEdit: number): { readonly of: ReadonlyMap<number, number>; readonly deck: number; readonly locked: boolean } {
    const of = new Map<number, number>();
    const seen = new Set<number>();
    let [deck, locked] = [0, false];
    for (let at = lastEdit; at > 0 && !seen.has(at);) {
      seen.add(at);
      const edit = this.recordAt(at);
      if (edit?.type !== TYPE.edit) break;
      if (seen.size === 1) deck = this.#view.getUint32(edit.at + 16, true);
      locked ||= edit.end - edit.at >= 32 && this.#view.getUint32(edit.at + 28, true) !== 0;
      this.#placesIn(this.recordAt(this.#view.getUint32(edit.at + 12, true)), of);
      at = this.#view.getUint32(edit.at + 8, true);
    }
    return { of, deck, locked };
  }

  #placesIn(list: ArtRecord | null, of: Map<number, number>): void {
    if (list?.type !== TYPE.places) return;
    for (let p = list.at; p + 4 <= list.end;) {
      const head = this.#view.getUint32(p, true);
      const [first, count] = [head & 0xfffff, head >>> 20];
      p += 4;
      for (let k = 0; k < count && p + 4 <= list.end; k++, p += 4)
        if (!of.has(first + k)) of.set(first + k, this.#view.getUint32(p, true));
    }
  }

  #inside(r: ArtRecord): Generator<ArtRecord> {
    return artRecords(this.#view, r.at, r.end);
  }

  /** The texts that lie side by side in a record, each begun by its kind; its fields' marks are out of it. */
  texts(records: Iterable<ArtRecord>): string[] {
    const out: { s: string; fields: number[] }[] = [];
    for (const r of records) {
      const last = out.at(-1);
      if (r.type === TYPE.textHead) out.push({ s: "", fields: [] });
      else if (last === undefined) continue;
      else if (r.type === TYPE.chars) last.s = UTF16.decode(this.#data.subarray(r.at, r.end));
      else if (r.type === TYPE.bytes) last.s = LATIN.decode(this.#data.subarray(r.at, r.end));
      else if (FIELDS.has(r.type)) last.fields.push(this.#view.getUint32(r.at, true));
    }
    return out.map(({ s, fields }) => (fields.length === 0 ? s : [...s].filter((_, k) => !fields.includes(k)).join("")));
  }

  /** The slides or the notes pages of the deck, in their order. */
  listed(deck: ArtRecord, which: number, places: ReadonlyMap<number, number>): Listed[] {
    const list = [...this.#inside(deck)].find((r) => r.type === TYPE.lists && r.instance === which);
    const records = list === undefined ? [] : [...this.#inside(list)];
    const heads = records.flatMap((r, k) => (r.type === TYPE.inList ? [k] : []));
    return heads.map((k, n) => {
      const r = records[k] as ArtRecord;
      return {
        id: this.#view.getUint32(r.at + 12, true),
        at: this.recordAt(places.get(this.#view.getUint32(r.at, true)) ?? this.#data.length),
        outline: this.texts(records.slice(k + 1, heads[n + 1] ?? records.length)),
      };
    });
  }

  /** The words of a slide's or a notes page's shapes: a text of the page's own, or one of its outline by its number. */
  shapeTexts(page: Listed): string[] {
    if (page.at === null) return [];
    const boxes = [...everyRecord(this.#view, page.at.at, page.at.end)].filter((r) => r.type === 0xf00d);
    return boxes.flatMap((box) => {
      const records = [...this.#inside(box)];
      const ref = records.find((r) => r.type === TYPE.outline);
      const own = ref === undefined ? undefined : page.outline[this.#view.getUint32(ref.at, true)];
      return own === undefined ? this.texts(records) : [own];
    });
  }

  /** Counts a slide's shapes: a table is a group that says so, a picture a shape that shows one and is no object. */
  count(slide: ArtRecord): void {
    for (const r of everyRecord(this.#view, slide.at, slide.end)) {
      if (r.type === TYPE.group && this.#isTable(r)) this.things.tables++;
      if (r.type === TYPE.shape) this.#shape(r);
      if (r.type === TYPE.tagData) this.#comments(r);
    }
  }

  #isTable(group: ArtRecord): boolean {
    const first = [...this.#inside(group)].find((r) => r.type === TYPE.shape);
    return first !== undefined && [...this.#inside(first)].some((r) => ((propertyOf(this.#view, r, TABLE) ?? 0) & 1) !== 0);
  }

  #shape(shape: ArtRecord): void {
    const records = [...everyRecord(this.#view, shape.at, shape.end)];
    const links = records.some((r) => ((propertyOf(this.#view, r, PICTURE_KEPT) ?? 0) & LINKED) !== 0);
    if (links) this.linked++;
    if (records.some((r) => r.type === TYPE.objectOf)) this.things.objects++;
    else if (links || records.some((r) => showsPicture(this.#view, r))) this.things.pictures++;
  }

  #comments(tag: ArtRecord): void {
    for (const c of this.#inside(tag)) {
      if (c.type !== TYPE.comment) continue;
      this.things.comments++;
      this.comments.push(...wordsIn(this.#ownText(c, COMMENT_TEXT)));
    }
  }

  #ownText(holder: ArtRecord, instance: number): string {
    const r = [...this.#inside(holder)].find((k) => k.type === TYPE.ownText && k.instance === instance);
    return r === undefined ? "" : UTF16.decode(this.#data.subarray(r.at, r.end));
  }

  /** The footer's words, where the slide, or else the deck, has it shown. */
  footer(slide: ArtRecord, deck: ArtRecord): void {
    const own = [...this.#inside(slide)].find((r) => r.type === TYPE.footers) ?? [...this.#inside(deck)].find((r) => r.type === TYPE.footers && r.instance === 3);
    const flags = own === undefined ? undefined : [...this.#inside(own)].find((r) => r.type === TYPE.footerFlags);
    if (own !== undefined && flags !== undefined && (this.#view.getUint16(flags.at + 2, true) & 0x20) !== 0)
      for (const w of wordsIn(this.#ownText(own, FOOTER))) this.footers.add(w);
  }

  slide(page: Listed, notes: readonly Listed[], deck: ArtRecord): DeckSlide {
    const at = page.at;
    const inside = at === null ? [] : [...this.#inside(at)];
    const head = inside.find((r) => r.type === TYPE.slideAtom);
    const show = inside.find((r) => r.type === TYPE.show);
    const id = head === undefined ? 0 : this.#view.getUint32(head.at + 16, true);
    const own = id === 0 ? undefined : notes.find((n) => n.id === id);
    if (at !== null) {
      this.count(at);
      this.footer(at, deck);
    }
    return {
      words: wordsIn(this.shapeTexts(page).join("\n")),
      notes: own === undefined ? [] : wordsIn(this.shapeTexts(own).join("\n")),
      hidden: show !== undefined && ((this.#data[show.at + 10] ?? 0) & 4) !== 0,
    };
  }

  hasMacros(deck: ArtRecord): boolean {
    return [...everyRecord(this.#view, deck.at, deck.end)].some((r) => r.type === TYPE.macros && this.#view.getUint32(r.at + 4, true) !== 0);
  }
}

export function pptStands(bytes: Uint8Array): OldRead<DeckStands> {
  const file = compoundFile(bytes, workMeter());
  if (file?.names.has("EncryptionInfo") === true) return { kind: "locked" };
  const [stream, user] = [file?.stream("PowerPoint Document") ?? null, file?.stream("Current User") ?? null];
  if (stream === null || user === null) return { kind: "unread", why: "it is no PowerPoint 97 to 2003 deck" };
  const last = new DataView(user.buffer, user.byteOffset, user.byteLength);
  if (last.getUint32(12, true) === LOCKED) return { kind: "locked" };
  const reader = new PptReader(stream);
  const places = reader.places(last.getUint32(16, true));
  if (places.locked) return { kind: "locked" };
  const deck = reader.recordAt(places.of.get(places.deck) ?? stream.length);
  if (deck?.type !== TYPE.document) return { kind: "unread", why: "the list of where its slides stand is damaged" };
  const notes = reader.listed(deck, NOTES, places.of);
  const slides = reader.listed(deck, SLIDES, places.of).map((page) => reader.slide(page, notes, deck));
  return {
    kind: "read",
    stands: { slides, things: reader.things, footers: [...reader.footers], comments: reader.comments, linked: reader.linked, macros: reader.hasMacros(deck) },
  };
}
