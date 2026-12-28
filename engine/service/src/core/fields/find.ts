// The fields of a form that a person fills in, wherever they stand: a content control among words or round a paragraph,
// a cell or several paragraphs, and an older form field (w:ffData), in the body, a head, a note, a text box or another
// control. One in a text box stands in each form the file holds the box in, and is one field.
import type { OpenDocument } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import { dateOf } from "../constructs/date.ts";
import { isHintStyle } from "../constructs/write-fill.ts";
import { placesByRun } from "../kept.ts";
import { boxBlocks } from "../projection/box-words.ts";
import type { ViewBlock } from "../projection/model.ts";
import { present } from "../projection/present.ts";
import { rowDeleted } from "../projection/table-view.ts";
import { viewOf } from "../projection/view.ts";
import { removes } from "../revisions/read/shape.ts";
import { toggleOn } from "../wml/names.ts";
import {
  attr,
  child,
  fieldName,
  wVal,
  type ControlProps,
  type Named,
  type ObjectPiece,
  type Piece,
  type WBlock,
  type WCell,
  type WDoc,
  type WPara,
  type WSdtBlock,
} from "../wml/index.ts";
import { bindingOf, type Tie } from "./data.ts";
import { hintOf } from "./hint.ts";

export type ControlPiece = Extract<Piece, { k: "control" }>;
export type OlderPiece = Extract<Piece, { k: "field" }>;

/** One place a field stands at. */
export interface FieldSite {
  readonly scope: StoryScope;
  /** The block whose line shows it, by its index among its story's. */
  readonly block: number;
  readonly n: Named;
  /** The paragraph that holds it; null for a control round several. */
  readonly para: WPara | null;
  readonly is: ControlPiece | OlderPiece | WSdtBlock;
}

export type FieldKind = "words" | "choice" | "tick" | "date" | "number" | "picture";
/**
 * Why a field takes no value: its owner locked it, Word works it out, it holds more than words or several of a cell's
 * paragraphs, or is tied to text with its formats (w15:dataBinding). */
export type Shut = "locked" | "worked_out" | "holds_more" | "picture" | "two_forms" | "cell" | "formatted";

export interface FormField {
  /** Its own name in the file, with its number after "~" where the file gives that to several. */
  readonly key: string;
  /** Its w:id, or an older field's name; "" for none. */
  readonly raw: string;
  readonly kind: FieldKind;
  /** What its maker called it for a person, w:alias, and for a program, w:tag or an older field's name; "" for none. */
  readonly title: string;
  readonly tag: string;
  /** Its words, a line for each paragraph and line of them, or a box's state; "" while it shows its hint. */
  readonly value: string | boolean;
  /** The words it shows in place of a value; null where it shows none. */
  readonly hint: string | null;
  readonly choices: readonly string[];
  /** A list that takes other words too, as a combo box does. */
  readonly free: boolean;
  /** How it shows a date or a number, as Word writes such a pattern, and the language of a date's names. */
  readonly pattern: string | null;
  readonly lid: string | null;
  /** A date's day, "2027-03-02"; null for none. */
  readonly day: string | null;
  /** The most characters it takes; null for any number. */
  readonly max: number | null;
  readonly shut: Shut | null;
  /** The data it is tied to, which Word puts in its place as it opens the file: `value` is what that holds. */
  readonly tie: Tie | null;
  /** The path of a tie that is not read: a value goes into the words alone. */
  readonly unread: string | null;
  /** The words the file shows still, its hint among them, where the data says otherwise; null where they agree. */
  readonly stale: string | null;
  readonly sites: readonly FieldSite[];
}

type Found = Omit<FormField, "key">;

/** The kinds of control that hold a value of their own. */
const VALUES: ReadonlySet<ControlProps["kind"]> = new Set(["rich_text", "plain_text", "combo_box", "drop_down", "date", "checkbox", "picture"]);
const OLDER = new Set(["FORMTEXT", "FORMDROPDOWN", "FORMCHECKBOX"]);

/** Words as they are, a line's end and a tab no signs. */
const plain = (text: string): string => text.replaceAll("↵", "\n").replaceAll("⇥", "\t");

class Finder {
  readonly found: Found[] = [];
  private readonly doc: OpenDocument;
  private readonly wdoc: WDoc;
  private readonly at: Pick<FieldSite, "scope" | "block" | "n">;

  constructor(doc: OpenDocument, at: Pick<FieldSite, "scope" | "block" | "n">) {
    this.doc = doc;
    this.wdoc = viewOf(doc).wdoc;
    this.at = at;
  }

  blocks(blocks: readonly WBlock[]): void {
    for (const b of blocks) {
      if (b.k === "p") this.pieces(b.pieces, b, true);
      else if (b.k === "sdt") this.sdt(b);
      else for (const r of b.rows) if (!rowDeleted(r)) for (const c of r.cells) this.blocks(c.blocks);
    }
  }

  /** `inside`: the paragraph is in a text box or a control, whose own boxes have no block. */
  pieces(pieces: readonly Piece[], para: WPara, inside: boolean): void {
    for (const p of pieces) {
      if (p.k === "link") this.pieces(p.children, para, inside);
      else if (p.k === "object" && inside && !removes(p.revs)) this.object(p);
      else if (p.k === "control" && !removes(p.revs)) this.control(p, para, inside);
      else if (p.k === "field" && !removes(p.revs)) {
        if (OLDER.has(fieldName(p.instr)) || p.box !== undefined) this.older(p, para);
        else this.pieces(p.result, para, inside);
      }
    }
  }

  /** The fields of a text box, each at its place in every form the file holds the box in. */
  object(piece: ObjectPiece): void {
    const story = this.wdoc.stories.find((s) => s.scope === this.at.scope);
    if (story === undefined || piece.inner.length === 0) return;
    const [first = [], ...beside] = boxBlocks(story, this.wdoc, piece).map((blocks) => {
      const form = new Finder(this.doc, this.at);
      form.blocks(blocks);
      return form.found;
    });
    const alike = beside.every((f) => f.length === first.length && f.every((x, k) => x.raw === first[k]?.raw && x.kind === first[k]?.kind));
    const sitesOf = (k: number): FieldSite[] => beside.flatMap((form) => form[k]?.sites ?? []);
    for (const [k, f] of first.entries())
      this.found.push(alike ? { ...f, sites: [...f.sites, ...sitesOf(k)] } : { ...f, shut: f.shut ?? "two_forms" });
  }

  /** What stands in a control; whether that holds fields of its own, and the control is only their frame. */
  private frames(look: (inner: Finder) => void): boolean {
    const inner = new Finder(this.doc, this.at);
    look(inner);
    this.found.push(...inner.found);
    return inner.found.length > 0;
  }

  sdt(b: WSdtBlock): void {
    if (this.frames((inner) => inner.blocks(b.blocks)) || !VALUES.has(b.props.kind)) return;
    const paras = b.blocks.flatMap((x) => (x.k === "p" ? [x] : []));
    const words = paras.filter((p) => p.mark === null || !removes([p.mark]) || !p.pieces.every((x) => "revs" in x && removes(x.revs)));
    this.add(b.props, { ...this.at, para: null, is: b }, words.map((p) => p.pieces), paras.length < b.blocks.length || paras.length === 0 ? "holds_more" : null);
  }

  /** A control round a cell of several paragraphs, each of which is a block of its own. */
  cell(cell: WCell): void {
    if (cell.control === undefined || !VALUES.has(cell.control.props.kind)) return;
    const { at, props } = cell.control;
    const inner = new Finder(this.doc, this.at);
    inner.blocks(cell.blocks);
    const is: WSdtBlock = { k: "sdt", at, tag: props.tag ?? "", props, blocks: cell.blocks };
    if (inner.found.length === 0) this.add(props, { ...this.at, para: null, is }, cell.blocks.flatMap((b) => (b.k === "p" ? [b.pieces] : [])), "cell");
  }

  private control(p: ControlPiece, para: WPara, inside: boolean): void {
    if (p.props.box === null && this.frames((inner) => inner.pieces(p.children, para, inside))) return;
    if (VALUES.has(p.props.kind)) this.add(p.props, { ...this.at, para, is: p }, [p.children], null);
  }

  /** Whether a control's words are a hint, in the style of one or those it names: a rejection gives back a hint, and not its flag. */
  private hints(paras: readonly (readonly Piece[])[], words: string, n: Named, props: ControlProps): boolean {
    const all = paras.flatMap(wordsIn);
    if (all.length === 0) return false;
    return all.every((p) => isHintStyle(this.wdoc.sheet, p.rStyle)) || (props.pr >= 0 && hintOf(this.doc, this.wdoc, n, props)?.words === words);
  }

  private add(props: ControlProps, site: FieldSite, paras: readonly (readonly Piece[])[], why: Shut | null): void {
    const { n } = site;
    const id = props.pr < 0 ? -1 : child(n, props.pr, "w:id");
    const reads = paras.map((p) => present(p, this.wdoc));
    const words = plain(reads.map((r) => r.text).join("\n"));
    const more = reads.some((r) => r.units.length > 0 || r.inline.some((t) => t.t === "atom"));
    const hint = (props.placeholder || this.hints(paras, words, n, props)) && props.box === null ? words : null;
    const kind = KINDS[props.kind] ?? "words";
    const value = props.box !== null ? props.box.checked : hint === null ? words : "";
    const prompt = hint ?? (props.items.length > 0 && props.pr >= 0 ? (hintOf(this.doc, this.wdoc, n, props)?.words ?? null) : null);
    const locked = props.lock === "content" || props.lock === "both";
    const { tie, unread } = bindingOf(this.doc, n, props.pr);
    const formatted = props.pr >= 0 && child(n, props.pr, "w15:dataBinding") >= 0;
    const f: Found = {
      raw: id < 0 ? "" : (wVal(n, id) ?? ""),
      kind,
      title: props.title ?? "",
      tag: props.tag ?? "",
      value,
      hint,
      // Word starts a list with its prompt, an item with no value of its own: chosen, it puts the prompt back.
      choices: props.items.flatMap((i) => (i.value === "" || i.display === "" || i.display === prompt ? [] : [i.display])),
      free: props.kind === "combo_box",
      pattern: props.date?.format ?? null,
      lid: props.date?.lid ?? null,
      day: kind === "date" && typeof value === "string" ? dayOf(value, props.date?.format ?? null, props.date?.lid ?? null, props.date?.full ?? null) : null,
      max: null,
      shut: locked ? "locked" : kind === "picture" ? "picture" : formatted ? "formatted" : (why ?? (more && props.box === null ? "holds_more" : null)),
      tie,
      unread,
      stale: null,
      sites: [site],
    };
    // Word goes by the data. An empty place it leaves to what stands there.
    const said = tie === null || tie.held === "" || kind === "picture" ? null : shownFrom(f, tie.held);
    const differs = said !== null && (typeof said.value === "boolean" ? said.value !== value : bare(said.value) !== bare(words) && !(said.day !== null && namesDay(words, said.day)));
    // Words in the look of a hint are none of it where the data holds them.
    if (said !== null && (differs || hint !== null)) this.found.push({ ...f, value: said.value, day: said.day, stale: typeof value === "boolean" ? (value ? "☒" : "☐") : words });
    else this.found.push(said?.day == null ? f : { ...f, day: said.day });
  }

  private older(p: OlderPiece, para: WPara): void {
    const { n } = this.at;
    // One that runs on over paragraphs is a piece of each.
    if (this.found.some((f) => f.sites.some((s) => s.is.k === "field" && s.is.at === p.at))) return;
    const name = olderName(n, p.at);
    const { form } = p;
    const list = form?.k === "list" ? form : undefined;
    const input = form?.k === "text" ? form : undefined;
    const read = present(p.result, this.wdoc);
    const shown = plain(read.text);
    const lid = [...wordsIn(p.result).map((x) => x.props.lang), para.markProps.lang].find((x) => x !== undefined) ?? null;
    const words = list === undefined ? (shown.trim() === "" ? "" : shown) : (list.entries[list.chosen] ?? "");
    const kind: FieldKind = p.box !== undefined ? "tick" : list !== undefined ? "choice" : input?.type === "number" ? "number" : input?.type === "date" ? "date" : "words";
    const pattern = input?.format ?? null;
    const worked = input !== undefined && WORKED.has(input.type);
    this.found.push({
      raw: name,
      kind,
      title: "",
      tag: name,
      value: p.box ?? words,
      hint: null,
      choices: list?.entries ?? [],
      free: false,
      pattern: pattern === "" ? null : pattern,
      lid,
      day: kind === "date" ? dayOf(words, pattern, lid, null) : null,
      max: input?.max ?? null,
      shut: olderShut(n, p.at) ? "locked" : worked ? "worked_out" : (form === undefined && p.box === undefined) || p.end < 0 || read.inline.some((t) => t.t === "atom") ? "holds_more" : null,
      tie: null,
      unread: null,
      stale: null,
      sites: [{ ...this.at, para, is: p }],
    });
  }
}

const KINDS: Readonly<Partial<Record<ControlProps["kind"], FieldKind>>> = {
  combo_box: "choice",
  drop_down: "choice",
  date: "date",
  checkbox: "tick",
  picture: "picture",
};
/** The kinds of text field whose words Word works out (17.18.34 ST_FFTextType). */
const WORKED: ReadonlySet<string> = new Set(["calculated", "currentTime", "currentDate"]);

/** A child of an older field's data (w:ffData), by its token; -1 for none. */
function olderData(n: Named, field: number, name: string): number {
  for (let i = field; i <= (n.t.pair[field] ?? field); i++) if (n.name[i] === "w:ffData") return child(n, i, name);
  return -1;
}
/** An older field's name, which is its bookmark's too. */
function olderName(n: Named, field: number): string {
  const name = olderData(n, field, "w:name");
  return name < 0 ? "" : (attr(n, name, "w", "val") ?? "");
}
/** Whether its maker switched it off (w:enabled). */
function olderShut(n: Named, field: number): boolean {
  const enabled = olderData(n, field, "w:enabled");
  return enabled >= 0 && !toggleOn(n, enabled);
}

type Text = Extract<Piece, { k: "text" }>;
/** The words these pieces show, that no pending change takes away. */
const wordsIn = (pieces: readonly Piece[]): Text[] =>
  pieces.flatMap((p) => (p.k === "text" ? (removes(p.revs) || p.text.trim() === "" ? [] : [p]) : p.k === "control" || p.k === "link" ? wordsIn(p.children) : p.k === "field" ? wordsIn(p.result) : []));

/** The day a date's field shows: the one the file stores where the words are its, else what they say, if that is a day. */
function dayOf(words: string, pattern: string | null, lid: string | null, stored: string | null): string | null {
  if (words === "") return null;
  if (stored !== null && dateOf(stored.slice(0, 10), { format: pattern ?? "", lid })?.shown === words) return stored.slice(0, 10);
  const bare = (pattern ?? "").replaceAll(/'[^']*'/gu, "");
  const whole = /d/iu.test(bare.replaceAll(/d{3,}/giu, "")) && bare.includes("M") && /y/iu.test(bare);
  const read = (whole ? dateOf(words, { format: pattern ?? "", lid }) : null)?.full.slice(0, 10);
  // One left from a value that was rejected is of other words.
  return read ?? (stored !== null && namesDay(words, stored.slice(0, 10)) ? stored.slice(0, 10) : null);
}

/** Whether words name a day in whatever pattern: by its year and its number, or by its year alone. */
function namesDay(words: string, day: string): boolean {
  const [y = 0, , d = 0] = day.split("-").map(Number);
  const numbers = (words.match(/\d+/gu) ?? []).map(Number);
  return (numbers.includes(y) || numbers.includes(y % 100)) && (numbers.length === 1 || numbers.includes(d));
}

const bare = (words: string): string => words.replace(/\s+/gu, " ").trim();

/** What a field shows of its data: an item's words for its value, a date in its own pattern, a tick. */
export function shownFrom(f: Pick<FormField, "kind" | "pattern" | "lid"> & Pick<FormField, "sites">, held: string): { readonly value: string | boolean; readonly day: string | null } {
  const [site] = f.sites;
  if (f.kind === "tick") return { value: /^(?:1|true)$/iu.test(held.trim()), day: null };
  if (held === "") return { value: "", day: null };
  if (f.kind === "choice" && site !== undefined && site.is.k !== "field") return { value: site.is.props.items.find((i) => i.value === held)?.display ?? held, day: null };
  const day = f.kind === "date" ? /^\d{4}-\d\d-\d\d(?=T|Z|$)/u.exec(held.trim())?.[0] : undefined;
  if (day === undefined) return { value: held, day: null };
  return { value: (f.pattern === null ? null : dateOf(day, { format: f.pattern, lid: f.lid })?.shown) ?? day, day };
}

/** What the data takes where a field tied to it is given a value (w:storeMappedDataAs, 17.5.2.41, for a date). */
export function heldFor(f: FormField, value: string | boolean, day: string | undefined): string {
  const [site] = f.sites;
  if (typeof value === "boolean") return /^[01]$/u.test(f.tie?.held ?? "") ? (value ? "1" : "0") : `${value}`;
  if (value === "" || site === undefined || site.is.k === "field") return value;
  const { props } = site.is;
  if (f.kind === "choice") return props.items.find((i) => i.display === value)?.value ?? value;
  if (f.kind !== "date" || day === undefined) return value;
  const as = props.date === null ? -1 : child(site.n, props.date.at, "w:storeMappedDataAs");
  const kind = as < 0 ? "dateTime" : (wVal(site.n, as) ?? "dateTime");
  return kind === "text" ? value : kind === "date" ? day : `${day}T00:00:00`;
}

/** The fields one block's line shows. */
function fieldsOn(doc: OpenDocument, story: number, block: number, b: ViewBlock): Found[] {
  const view = viewOf(doc);
  const { wdoc } = view;
  const held = wdoc.stories.find((s) => s.scope === b.scope);
  if (held === undefined || view.stories[story] === undefined) return [];
  const all = new Finder(doc, { scope: b.scope, block, n: held.named });
  if (b.source.k === "p" && b.body.k === "text") all.pieces(b.source.para.pieces, b.source.para, false);
  else if (b.source.k === "sdt") all.sdt(b.source.sdt);
  else if (b.source.k === "object") all.object(b.source.piece);
  else if (b.source.k === "row" && b.source.cell !== undefined) all.cell(b.source.cell);
  return all.found;
}

const pieceMay = (p: Piece): boolean =>
  p.k === "control" || (p.k === "link" ? p.children.some(pieceMay) : p.k === "field" && (OLDER.has(fieldName(p.instr)) || p.box !== undefined || p.result.some(pieceMay)));
/** Whether a block may show a field, by what it holds alone. */
const blockMay = ({ source: s }: ViewBlock): boolean =>
  s.k === "p" ? s.para.pieces.some(pieceMay) : s.k === "object" ? s.piece.inner.length > 0 : s.k === "row" ? s.cell?.control !== undefined : s.k === "sdt";
const mayHold = placesByRun(blockMay);

/** One field that runs on over blocks is the first one's. */
function once(all: readonly Found[]): Found[] {
  const seen = new Set<string>();
  return all.filter(({ sites: [site] }) => {
    const at = `${site?.scope} ${site?.is.at}`;
    if (site === undefined || seen.has(at)) return false;
    seen.add(at);
    return true;
  });
}

const known = new WeakMap<OpenDocument, readonly FormField[]>();

/** Every field of the document, in the order of its stories' blocks. */
export function formFields(doc: OpenDocument): readonly FormField[] {
  const had = known.get(doc);
  if (had !== undefined) return had;
  const all = once(viewOf(doc).stories.flatMap((s, story) => (s.scope === "cmt" ? [] : mayHold(s.blocks).flatMap((k) => fieldsOn(doc, story, k, s.blocks[k] as ViewBlock)))));
  const seen = new Map<string, number>();
  const out = all.map((f): FormField => {
    const nth = (seen.get(f.raw) ?? 0) + 1;
    seen.set(f.raw, nth);
    return { key: nth === 1 && f.raw !== "" ? f.raw : `${f.raw}~${nth}`, ...f };
  });
  known.set(doc, out);
  return out;
}

/** Fields of the same own name that one block shows, in order: which of them a field is, from 1. */
export const nthOf = (all: readonly FormField[], f: FormField): number =>
  all.filter((x) => x.raw === f.raw && x.sites[0]?.scope === f.sites[0]?.scope && x.sites[0]?.block === f.sites[0]?.block).indexOf(f) + 1;

/** The field that a control at this token of its story is, where it is tied to data. */
export const tiedField = (doc: OpenDocument, scope: StoryScope, at: number): FormField | undefined =>
  formFields(doc).find((f) => f.tie !== null && f.sites.some((s) => s.scope === scope && s.is.at === at));

/** What the text of a field reads in the file, whatever its data says; "" for its hint. */
export const textIn = (f: FormField): string | boolean => (f.kind === "tick" ? (f.stale === null) === (f.value === true) : f.hint !== null ? "" : (f.stale ?? f.value));

/** A field its maker locked shows its data all the same; one that holds more than words is Word's to bring up to date. */
export const WRITTEN: ReadonlySet<Shut | null> = new Set([null, "locked"]);
