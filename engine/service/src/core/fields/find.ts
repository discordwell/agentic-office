// The fields of a form that a person fills in, wherever they stand: a content control among words or round a paragraph,
// a cell or several paragraphs, and an older form field (w:ffData), in the body, a head, a note, a text box or another
// control. One in a text box stands in each form the file holds the box in, and is one field.
import type { StoryScope } from "@agentic-office/types";
import { dateOf } from "../constructs/date.ts";
import { boxBlocks } from "../projection/box-words.ts";
import type { DocView, ViewBlock } from "../projection/model.ts";
import { present } from "../projection/present.ts";
import { rowDeleted } from "../projection/table-view.ts";
import { removes } from "../revisions/read/shape.ts";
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
  type WDoc,
  type WPara,
  type WSdtBlock,
} from "../wml/index.ts";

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
/** Why a field takes no value: its owner locked it, Word works it out, or it holds more than words. */
export type Shut = "locked" | "worked_out" | "holds_more" | "picture" | "two_forms";

export interface FormField {
  /** Its w:id, or an older field's name; with its number after "~" where the file gives one to several. */
  readonly key: string;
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
  readonly sites: readonly FieldSite[];
}

type Found = Omit<FormField, "key"> & { readonly raw: string };

/** The kinds of control that hold a value of their own. */
const VALUES: ReadonlySet<ControlProps["kind"]> = new Set(["rich_text", "plain_text", "combo_box", "drop_down", "date", "checkbox", "picture"]);
const OLDER = new Set(["FORMTEXT", "FORMDROPDOWN", "FORMCHECKBOX"]);

/** Words as they are, a line's end and a tab no signs. */
const plain = (text: string): string => text.replaceAll("↵", "\n").replaceAll("⇥", "\t");

class Finder {
  readonly found: Found[] = [];
  private readonly wdoc: WDoc;
  private readonly at: Pick<FieldSite, "scope" | "block" | "n">;

  constructor(wdoc: WDoc, at: Pick<FieldSite, "scope" | "block" | "n">) {
    this.wdoc = wdoc;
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
      const form = new Finder(this.wdoc, this.at);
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
    const inner = new Finder(this.wdoc, this.at);
    look(inner);
    this.found.push(...inner.found);
    return inner.found.length > 0;
  }

  sdt(b: WSdtBlock): void {
    if (this.frames((inner) => inner.blocks(b.blocks)) || !VALUES.has(b.props.kind)) return;
    const paras = b.blocks.flatMap((x) => (x.k === "p" ? [x] : []));
    const words = paras.filter((p) => p.mark === null || !removes([p.mark]) || !p.pieces.every((x) => "revs" in x && removes(x.revs)));
    this.add(b.props, { ...this.at, para: null, is: b }, words.map((p) => present(p.pieces, this.wdoc).text).join("\n"), paras.length < b.blocks.length || paras.length === 0);
  }

  private control(p: ControlPiece, para: WPara, inside: boolean): void {
    if (p.props.box === null && this.frames((inner) => inner.pieces(p.children, para, inside))) return;
    if (VALUES.has(p.props.kind)) this.add(p.props, { ...this.at, para, is: p }, present(p.children, this.wdoc).text, false);
  }

  private add(props: ControlProps, site: FieldSite, shown: string, more: boolean): void {
    const { n } = site;
    const id = props.pr < 0 ? -1 : child(n, props.pr, "w:id");
    const words = plain(shown);
    const hint = props.placeholder && props.box === null ? words : null;
    const kind = KINDS[props.kind] ?? "words";
    const value = props.box !== null ? props.box.checked : hint === null ? words : "";
    const day = kind !== "date" || value === "" ? null : (props.date?.full ?? null);
    const locked = props.lock === "content" || props.lock === "both";
    this.found.push({
      raw: id < 0 ? "" : (wVal(n, id) ?? ""),
      kind,
      title: props.title ?? "",
      tag: props.tag ?? "",
      value,
      hint,
      // Word starts a list with its prompt, an item with no value of its own: chosen, it puts the prompt back.
      choices: props.items.flatMap((i) => (i.value === "" || i.display === "" || i.display === hint ? [] : [i.display])),
      free: props.kind === "combo_box",
      pattern: props.date?.format ?? null,
      lid: props.date?.lid ?? null,
      day: day === null ? null : day.slice(0, 10),
      max: null,
      shut: locked ? "locked" : kind === "picture" ? "picture" : more || /⟦/u.test(shown) ? "holds_more" : null,
      sites: [site],
    });
  }

  private older(p: OlderPiece, para: WPara): void {
    const { n } = this.at;
    // One that runs on over paragraphs is a piece of each.
    if (this.found.some((f) => f.sites.some((s) => s.is.k === "field" && s.is.at === p.at))) return;
    const name = olderName(n, p.at);
    const { form } = p;
    const list = form?.k === "list" ? form : undefined;
    const input = form?.k === "text" ? form : undefined;
    const shown = plain(present(p.result, this.wdoc).text);
    const words = list === undefined ? (shown.trim() === "" ? "" : shown) : (list.entries[list.chosen] ?? "");
    const kind: FieldKind = p.box !== undefined ? "tick" : list !== undefined ? "choice" : input?.type === "number" ? "number" : input?.type === "date" ? "date" : "words";
    const pattern = input?.format ?? null;
    const day = kind !== "date" || words === "" ? null : (dateOf(words, { format: pattern ?? "", lid: null })?.full.slice(0, 10) ?? null);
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
      lid: null,
      day,
      max: input?.max ?? null,
      shut: worked ? "worked_out" : (form === undefined && p.box === undefined) || p.end < 0 || /⟦/u.test(shown) ? "holds_more" : null,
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

/** An older field's name (w:ffData's w:name), which is its bookmark's too. */
function olderName(n: Named, field: number): string {
  for (let i = field; i <= (n.t.pair[field] ?? field); i++) {
    const name = n.name[i] === "w:ffData" ? child(n, i, "w:name") : -1;
    if (name >= 0) return attr(n, name, "w", "val") ?? "";
  }
  return "";
}

/** The fields one block's line shows. */
function fieldsOn(view: DocView, story: number, block: number, b: ViewBlock): Found[] {
  const { wdoc } = view;
  const held = wdoc.stories.find((s) => s.scope === b.scope);
  if (held === undefined || view.stories[story] === undefined) return [];
  const all = new Finder(wdoc, { scope: b.scope, block, n: held.named });
  if (b.source.k === "p" && b.body.k === "text") all.pieces(b.source.para.pieces, b.source.para, false);
  else if (b.source.k === "sdt") all.sdt(b.source.sdt);
  else if (b.source.k === "object") all.object(b.source.piece);
  return all.found;
}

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

const known = new WeakMap<DocView, readonly FormField[]>();

/** Every field of the document, in the order of its stories' blocks. */
export function formFields(view: DocView): readonly FormField[] {
  const had = known.get(view);
  if (had !== undefined) return had;
  const all = once(view.stories.flatMap((s, story) => (s.scope === "cmt" ? [] : s.blocks.flatMap((b, k) => fieldsOn(view, story, k, b)))));
  const seen = new Map<string, number>();
  const out = all.map(({ raw, ...f }): FormField => {
    const nth = (seen.get(raw) ?? 0) + 1;
    seen.set(raw, nth);
    return { key: nth === 1 && raw !== "" ? raw : `${raw}~${nth}`, ...f };
  });
  known.set(view, out);
  return out;
}
