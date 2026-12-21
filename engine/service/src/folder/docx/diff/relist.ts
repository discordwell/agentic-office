// An item of the document made one of a list of the other kind, bullets made numbers and numbers made bullets, in each
// way a line asks for it beside the number or bullet typed after "- " (lists.ts): the number or bullet typed in the
// place of "- " too, a [List Number] or [List Bullet] the document has no such style for, the shown ⟨1.⟩ or ⟨•⟩ typed
// as the other, and a whole numbered list written "- " with its numbers left out. A number left out where that is not
// what it asks for keeps the item in its list, and is noted (label_left_out).
import type { FolderLine, FolderNote } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import type { BlockLine } from "./line.ts";
import { isItemLine, levelOf } from "./like.ts";
import {
  followsOn,
  headingTagged,
  kindOfLabel,
  shownLabel,
  turns,
  typedForm,
  withoutTypedLabel,
  type ListKind,
} from "./lists.ts";
import type { Entry, Seq, Sink } from "./seq.ts";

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

/** A list style's name as Word has them, List Bullet and List Number 2: the kind and the level it numbers. */
const LIST_TAG = /^list (bullet|number)(?: ([2-5]))?$/iu;

/** A line tagged with a list style the document lacks, as an item of that kind at that level; null for no such tag. */
function tagged(l: BlockLine, styles: ReadonlySet<string>): BlockLine | null {
  const tag = tagOf(l.meta);
  const m = tag === null ? null : LIST_TAG.exec(tag);
  if (tag === null || m === null || styles.has(tag.toLowerCase())) return null;
  if (l.marker?.m === "heading") return null;
  const kind: ListKind = m[1]?.toLowerCase() === "number" ? "number" : "bullet";
  const typed = withoutTypedLabel(l.text);
  return {
    ...l,
    meta: l.meta.filter((x) => x !== tag),
    marker: l.marker ?? { m: "item", level: Number(m[2] ?? 1) },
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
  const held = new Set([...now.values()].flat().map((l) => (l.kind === "attach" ? null : l.anchor)));
  return new Map(
    [...view.entries.values()].flatMap((e) =>
      e.line.kind === "block" && e.line.marker?.m === "item" && !held.has(e.anchor)
        ? [[wordsOf(e.line), e.line] as const]
        : [],
    ),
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
  const names = view.base.gaps === undefined ? null : [...view.base.gaps.keys()];
  const styles = new Set(names?.map((n) => n.toLowerCase()));
  const gone = itemsGone(view, now);
  const out = new Map<string, readonly FolderLine[]>();
  for (const [path, lines] of now) {
    const bare = lines.map((l) => (l.kind === "block" ? bareLabel(l) : null));
    const goesOn = (k: number, label: string): boolean =>
      followsOn(bare[k - 1]?.label ?? null, label) ||
      (bare[k + 1] ? followsOn(label, bare[k + 1]?.label ?? "") : false);
    out.set(
      path,
      lines.map((l, k): FolderLine => {
        if (l.kind !== "block") return l;
        const read = names === null ? null : tagged(l, styles);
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
      }),
    );
  }
  return out;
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
  for (let k = from; isItemLine(seq.entries[k]) && levelOf(seq.entries[k]) >= level; k++)
    if (levelOf(seq.entries[k]) === level) out.push(seq.entries[k] as Entry);
  return out;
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
  const seen = new Set<Entry>();
  for (const [k, e] of seq.entries.entries()) {
    if (!isItemLine(e) || seen.has(e)) continue;
    const items = siblings(seq, k, levelOf(e));
    for (const x of items) {
      seen.add(x);
      if (x.base === null || x.refused || x.reform === true || x.outline !== undefined) continue;
      const kind = askedKind(x);
      if (kind !== null && turns(x, kind)) turn(x, kind);
    }
    readLeftOut(items, out);
  }
}

