// An item of the document made one of a list of the other kind, bullets made numbers and numbers made bullets, in each
// way a line asks for it beside the number or bullet typed after "- " (lists.ts): the number or bullet typed in the
// place of "- " too, a [List Number] or [List Bullet] the document has no such style for, the shown ⟨1.⟩ or ⟨•⟩ typed
// as the other, and a whole numbered list written "- " with its numbers left out. A number left out where that is not
// what it asks for keeps the item in its list, and is noted (label_left_out).
import type { FolderLine, FolderNote } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { linesGone, readOfFile, type BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import { mapped, type BlockLine } from "./line.ts";
import { beside, isItemLine, levelOf } from "./item-lines.ts";
import {
  followsOn,
  headingTagged,
  kindOfLabel,
  LIST_TAG,
  shownLabel,
  tagKind,
  turns,
  typedForm,
  withoutTypedLabel,
  type ListKind,
} from "./lists.ts";
import { isOwn, type Entry, type Seq, type Sink } from "./seq.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;

const wordsOf = (l: BlockLine): string => tokensMatchText(l.text).trim();
const headOf = (l: BlockLine): string => (l.text[0]?.t === "text" ? l.text[0].text : "");
/** A line's text with `lead` in place of the first `cut` characters of it. */
const led = (l: BlockLine, cut: number, lead: string): BlockLine["text"] => {
  const [first, ...rest] = l.text;
  return first?.t === "text"
    ? [{ ...first, text: `${lead}${first.text.slice(cut)}` }, ...rest]
    : [{ t: "text", text: lead, marks: [] }, ...l.text];
};

/** A line tagged with a list style the document lacks, as an item of that kind at that level; null for no such tag. */
function tagged(l: BlockLine, styles: ReadonlySet<string>): BlockLine | null {
  const tag = tagOf(l.meta);
  const kind = tagKind(tag);
  if (tag === null || kind === null || styles.has(tag.toLowerCase())) return null;
  if (l.marker?.m === "heading") return null;
  const typed = withoutTypedLabel(l.text);
  return {
    ...l,
    meta: l.meta.filter((x) => x !== tag),
    marker: l.marker ?? { m: "item", level: Number(LIST_TAG.exec(tag)?.[2] ?? 1) },
    label: null,
    text: typed?.kind === kind ? l.text : led(l, 0, kind === "number" ? "1. " : "• "),
  };
}

/** A number or bullet typed where a line's "- " stood, two spaces before it per level below the first. */
const BARE = /^((?: {2})*)(\* )?/u;
/** One letter and a dot, "J.", which is words but where the line above or below it goes on from it. */
const LONE = /^[A-Za-z]\.$/u;

/** The number or bullet an item's line shows typed in the place of its "- ", null for none; `*` is a bullet. */
function bareLabel(l: BlockLine): { readonly label: string; readonly indent: number } | null {
  if (l.marker !== null || l.label !== null || headingTagged(l)) return null;
  const m = BARE.exec(headOf(l));
  const indent = m?.[1]?.length ?? 0;
  if (m?.[2] !== undefined) return { label: "*", indent };
  const label = withoutTypedLabel(led(l, indent, ""))?.label;
  return label === undefined ? null : { label, indent };
}

/** The items of the document whose anchors no line has, by their words: those of lines typed again without them. */
function itemsGone(view: BaseView, now: Lines): Map<string, BlockLine> {
  return new Map(
    linesGone(view, now).flatMap((e) => (e.line.kind === "block" && e.line.marker?.m === "item" ? [[wordsOf(e.line), e.line] as const] : [])),
  );
}

/** The line of the document a line is: by its anchor, or by its words, less the label typed, among `gone`. */
function itemOf(view: BaseView, gone: ReadonlyMap<string, BlockLine>, l: BlockLine, cut: number) {
  if (l.anchor === "new") return gone.get(wordsOf({ ...l, text: led(l, cut, "") }));
  const line = view.entries.get(l.anchor)?.line;
  return line?.kind === "block" ? line : undefined;
}

/**
 * The agent's lines with each such number, bullet and list tag written after "- ", as the save reads an item's
 * (lists.ts), and a note of each tag read so. A lone "J." stays words unless a line beside it goes on from it.
 */
export function listForms(view: BaseView, now: Lines, notes: FolderNote[]): Lines {
  const names = view.base.gaps === undefined ? null : [...view.base.gaps.keys()].map((n) => n.toLowerCase());
  const styles = names === null ? null : new Set(names);
  const gone = itemsGone(view, now);
  return new Map(
    [...now].map(([path, lines]) => {
      const forms = formsBy(view, path, lines, [names?.join("\n")], () => formsIn(view, lines, styles, gone));
      notes.push(...forms.notes);
      return [path, forms.lines];
    }),
  );
}

interface Forms {
  readonly lines: readonly FolderLine[];
  readonly notes: readonly FolderNote[];
}
const formsBy = readOfFile<Forms>();

/** A file's lines so. `styles`: the names of the document's; null where its folder tells none. */
function formsIn(view: BaseView, lines: readonly FolderLine[], styles: ReadonlySet<string> | null, gone: ReadonlyMap<string, BlockLine>): Forms {
  const notes: FolderNote[] = [];
  const bare = lines.map((l) => (l.kind === "block" ? bareLabel(l) : null));
  const goesOn = (k: number, label: string): boolean =>
    followsOn(bare[k - 1]?.label ?? null, label) ||
    (bare[k + 1] ? followsOn(label, bare[k + 1]?.label ?? "") : false);
  const read = mapped(lines, (l, k): FolderLine => {
    if (l.kind !== "block") return l;
    const read = styles === null ? null : tagged(l, styles);
    if (read !== null) {
      notes.push({ note: "list_tag_read", at: l.at });
      return read;
    }
    const was = l.anchor === "new" ? undefined : view.entries.get(l.anchor)?.line;
    const own = was?.kind === "block" && was.marker?.m === "item" ? was.marker : null;
    // A line with its ⟨•⟩ and without its "- " is the item it was, at its level.
    if (l.marker === null && l.label !== null && own !== null) return { ...l, marker: own };
    const b = bare[k] ?? null;
    if (b === null || (LONE.test(b.label) && !goesOn(k, b.label))) return l;
    const item = itemOf(view, gone, l, b.indent + b.label.length + 1);
    if (item?.marker?.m !== "item" || headOf(item).startsWith(b.label)) return l;
    const text = b.label === "*" ? led(l, b.indent + 1, "•") : led(l, b.indent, "");
    return { ...l, marker: { m: "item", level: b.indent / 2 + 1 }, text };
  });
  return { lines: read, notes };
}

/** The kind of list the line of a document's item asks for by how it writes its label; null where it asks none. */
function askedKind(e: Entry): ListKind | null {
  if (e.bullet === true) return "bullet";
  if (e.typed !== undefined) return "number";
  return e.line.kind === "block" ? kindOfLabel(e.line.label) : null;
}

function turn(e: Entry, kind: ListKind): void {
  const label = e.line.kind === "block" ? e.line.label : null;
  if (e.line.kind === "block") e.line = { ...e.line, label: null };
  e.reform = true;
  e.kind = kind;
  if (kind === "bullet") e.bullet = true;
  if (kind === "number" && label !== null) {
    e.shown = true;
    e.typed = label;
    e.numbers = typedForm(label);
  }
}

/** Whether a numbered item's line leaves its number out, and says nothing else of it. */
const leftOut = (e: Entry): boolean =>
  e.line.kind === "block" &&
  e.line.label === null &&
  askedKind(e) === null &&
  kindOfLabel(shownLabel(e)) === "number";

const asWas = (e: Entry): boolean =>
  e.line.kind === "block" &&
  e.base?.line.kind === "block" &&
  wordsOf(e.line) === wordsOf(e.base.line) &&
  levelOf(e) === (e.base.line.marker?.m === "item" ? e.base.line.marker.level : 0);

/** The items of `level` in the run of item lines from `from`, deeper ones passed over, up to a shallower one. */
function siblings(seq: Seq, from: number, level: number): Entry[] {
  const out: Entry[] = [];
  for (let k = from; inRun(seq, k, level); k = beside(seq.entries, k, 1))
    if (levelOf(seq.entries[k]) === level) out.push(seq.entries[k] as Entry);
  return out;
}
const inRun = (seq: Seq, k: number, level: number): boolean =>
  isItemLine(seq.entries[k]) && levelOf(seq.entries[k]) >= level;

/** The first of the items that stand so with the item at `k`. */
function firstSibling(seq: Seq, at: number): number {
  const level = levelOf(seq.entries[at]);
  let first = at;
  for (let k = at; inRun(seq, k, level); k = beside(seq.entries, k, -1)) if (levelOf(seq.entries[k]) === level) first = k;
  return first;
}

/** Whether a line stands for an item the document numbers, in its place or moved. */
function numbered(e: Entry): boolean {
  const b = (e.base ?? e.from)?.block;
  return b !== undefined && "list" in b && kindOfLabel(b.list?.label ?? null) === "number";
}

/**
 * Numbered items written "- " with their numbers left out. All the items of a list so, in their order and one at least
 * with its words as they were, asks for bullets, as "- " writes them; else a number left out is the list's to compute,
 * and a line that says nothing more is noted.
 */
function readLeftOut(items: readonly Entry[], out: Sink): void {
  const own = items.filter(numbered);
  const left = own.filter((e) => e.base !== null && !e.refused && leftOut(e));
  const bullets = own.filter((e) => e.reform === true && e.kind === "bullet");
  if (left.length + bullets.length === own.length && (bullets.length > 0 || left.some(asWas)))
    for (const e of left) turn(e, "bullet");
  else
    for (const e of left)
      if (asWas(e)) out.notes.push({ note: "label_left_out", at: e.line.at });
}

/**
 * Each item of the document whose line asks for a list of the other kind leaves its own (Entry.reform), once each line
 * typed again without its anchor is the item it was (repair.ts).
 */
export function readKinds(seq: Seq, out: Sink): void {
  // Items that all read as they did ask for nothing.
  const asked = new Set(seq.entries.flatMap((e, k) => (!isOwn(e) && isItemLine(e) ? [firstSibling(seq, k)] : [])));
  for (const k of [...asked].sort((a, b) => a - b)) {
    const items = siblings(seq, k, levelOf(seq.entries[k]));
    for (const x of items) {
      if (x.base === null || x.refused || x.reform === true || x.outline !== undefined) continue;
      const kind = askedKind(x);
      if (kind !== null && turns(x, kind)) turn(x, kind);
    }
    readLeftOut(items, out);
  }
}

