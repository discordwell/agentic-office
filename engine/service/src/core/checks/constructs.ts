// The checks' construct half. Links, controls and custom XML entries are not revisions, so rejecting a turn's changes
// does not undo them: as comments.ts compares threads, these compare each block's links and controls, and each custom
// XML part's entries, between base and draft, and every difference must be one the turn's live ops declared. Those a
// decision brings or takes with a pending change are in the base with the turn's decisions applied. The
// package half states a note id used twice and a new part that nothing registers.
import type {
  ChangeCard,
  CheckContext,
  CheckStatement,
  ConstructCounts,
  DocState,
} from "@agentic-office/contracts";
import type { AnchorId, PartName } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundDoc, type BoundStory } from "../anchors/bind.ts";
import { matchedNotes } from "../anchors/note-names.ts";
import { boxChecked, boxesIn } from "../constructs/check.ts";
import { wrappersIn } from "../constructs/edges.ts";
import { listsIn } from "../constructs/older.ts";
import { keptByRun, keptWith } from "../kept.ts";
import {
  CONTENT_TYPES_PART,
  contentTypeOf,
  packagePart,
  packageParts,
  relationshipsOf,
} from "../opc/index.ts";
import { parseContentTypes } from "../opc/content-types.ts";
import { boxLinks, shownText } from "../projection/box-words.ts";
import { present } from "../projection/present.ts";
import { removes } from "../revisions/read/shape.ts";
import { viewOf } from "../projection/view.ts";
import { slotsOf } from "../constructs/slots.ts";
import { picturesChanged } from "./pictures.ts";
import {
  ASIDE_NS,
  attr,
  child,
  CUSTOM_XML_PROPS_REL,
  CUSTOM_XML_PROPS_TYPE,
  customXmlParts,
  entriesOf,
  firstRead,
  nameElements,
  NOTE_PARTS,
  placesOf,
  readDocument,
  related,
  type Named,
  type Piece,
  type WDoc,
} from "../wml/index.ts";
import { mainDocumentPart } from "../opc/index.ts";

/** A text block's links and controls, and a text box's links. */
interface Wrappers {
  /** "link <target>" and "control <tag> <id>", sorted: one typed in another's place has its tag, and an id of its own. */
  readonly facts: string;
  /** Each link's target and words, in order, and the block's text. */
  readonly links: readonly { readonly target: string; readonly words: string }[];
  readonly text: string;
}
const NO_WRAPPERS: Wrappers = { facts: "", links: [], text: "" };
const factsOf = (w: Wrappers | undefined): string[] =>
  (w?.facts ?? "").split("\u0000").filter((s) => s !== "");

const factsBy = keptWith<ReadonlyMap<AnchorId, Wrappers>>();
const wrappersBy = keptByRun<readonly (readonly [AnchorId, Wrappers])[]>();
const wrappersOf = keptWith<Wrappers | null>();
/** A note's number, which other notes change. */
const NUMBERED = /⟦(?:fn|en) /u;

function wrapperFacts(state: DocState): ReadonlyMap<AnchorId, Wrappers> | null {
  try {
    const bound = bindAnchors(viewOf(state.doc), state.anchors);
    return factsBy(bound, [], () => wrappersBound(bound));
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return null;
    throw error;
  }
}

function wrappersBound(bound: BoundDoc): ReadonlyMap<AnchorId, Wrappers> {
  const { wdoc } = bound.view;
  const notes = [...wdoc.noteNumbers].join();
  return new Map(
    bound.stories.flatMap((s) => {
      const n = wdoc.stories.find((x) => x.part === s.story.part)?.named;
      return [...wrappersBy(s.story.blocks, [s.anchors], [notes], (from, to) => wrappersFrom(wdoc, n, s, from, to))].flat();
    }),
  );
}

function wrappersFrom(wdoc: WDoc, n: Named | undefined, s: BoundStory, from: number, to: number): (readonly [AnchorId, Wrappers])[] {
  const out: (readonly [AnchorId, Wrappers])[] = [];
  s.story.blocks.slice(from, to).forEach((b, i) => {
    const anchor = s.anchors[from + i];
    if (anchor === undefined) return;
    const boxed = boxLinks(b.body);
    if (boxed.length > 0) {
      const facts = boxed.map((l) => `link ${l.target}`).sort();
      out.push([anchor, { facts: facts.join("\u0000"), links: boxed, text: shownText(b.body) }]);
    }
    if (b.source.k !== "p") return;
    const { pieces } = b.source.para;
    const read = (): Wrappers | null => wrappersAmong(pieces, n, wdoc);
    const numbered = b.body.k === "text" && NUMBERED.test(b.body.text);
    const own = numbered ? read() : wrappersOf(firstRead(pieces), [], read);
    if (own !== null) out.push([anchor, own]);
  });
  return out;
}

/** The links and controls of a paragraph; null for none. */
function wrappersAmong(pieces: readonly Piece[], n: Named | undefined, wdoc: WDoc): Wrappers | null {
  const idOf = (pr: number): string => {
    const id = n === undefined || pr < 0 ? -1 : child(n, pr, "w:id");
    return n === undefined || id < 0 ? "" : (attr(n, id, "w", "val") ?? "");
  };
  const wrappers = wrappersIn(pieces);
  const facts = [
    ...wrappers.map((p) => (p.k === "link" ? `link ${p.target}` : `control ${p.props.tag ?? ""} ${idOf(p.props.pr)}`)),
    ...boxesIn(pieces).map((x, k) => `control box ${k + 1} ${boxChecked(x) ? "on" : "off"}`),
    ...listsIn(pieces).map((x, k) => `control list ${k + 1} ${x.chosen}`),
  ].sort();
  if (facts.length === 0) return null;
  const shown = (of: readonly Piece[]): string => present(of, wdoc).text;
  const links = wrappers.flatMap((p) => (p.k === "link" ? [{ target: p.target, words: shown(p.children) }] : []));
  return { facts: facts.join("\u0000"), links, text: shown(pieces) };
}

/** Each custom XML part's entries by namespace; null for a part of another shape, keyed by its text. */
function entryFacts(state: DocState): Map<string, Map<string, string> | string> {
  const out = new Map<string, Map<string, string> | string>();
  for (const p of customXmlParts(state.doc)) {
    const entries = entriesOf(p);
    out.set(
      p.namespace,
      entries === null ? p.tokens.source : new Map(entries.map((e) => [e.key, e.value])),
    );
  }
  return out;
}

const hits = (text: string, words: string): number => text.split(words).length - 1;

/**
 * Whether a block lost links alone, each with its words: the text a save declared for it holds those words fewer
 * times, so the delete declared the link's going too.
 */
function wentWithWords(was: Wrappers, now: Wrappers, declared: string | null | undefined): boolean {
  if (declared === null || declared === undefined) return false;
  const left = now.links.map((l) => l.target);
  const gone = was.links.filter((l) => {
    const at = left.indexOf(l.target);
    if (at >= 0) left.splice(at, 1);
    return at < 0;
  });
  return (
    left.length === 0 &&
    gone.every((l) => l.words === "" || hits(declared, l.words) < hits(was.text, l.words))
  );
}

function wrapperStatements(base: DocState, draft: DocState, ctx: CheckContext): CheckStatement[] {
  const b = wrapperFacts(base);
  const d = wrapperFacts(draft);
  if (b === null || d === null) return [];
  const declared = ctx.constructs ?? [];
  // A block the receipts say was deleted takes its links and controls with it: the delete declared that change.
  const deleted = new Set(ctx.declared.filter((x) => x.text === null).map((x) => x.anchor));
  // A line that leaves its every ⟦control …⟧ out deletes them, and its declared text, holding none, declared that.
  const texts = new Map(ctx.declared.map((x) => [x.anchor, x.text]));
  const leftOut = (anchor: AnchorId, now: string): boolean =>
    now === "" && !(texts.get(anchor) ?? "⟦control ").includes("⟦control ");
  const out: CheckStatement[] = [];
  const changed = new Set<AnchorId>();
  /** Where a link stands as it did in words that changed: one whose word was written anew with those beside it is put round it again. */
  const again = new Set<AnchorId>();
  for (const anchor of new Set([...b.keys(), ...d.keys()])) {
    const [from, to] = [b.get(anchor) ?? NO_WRAPPERS, d.get(anchor) ?? NO_WRAPPERS];
    if (from === to) continue;
    const [was, now] = [from.facts, to.facts];
    // A link may take in more words, or fewer, and lead where it did.
    if (JSON.stringify(from.links) !== JSON.stringify(to.links)) changed.add(anchor);
    else if (to.links.length > 0 && from.text !== to.text) again.add(anchor);
    if (was === now) continue;
    changed.add(anchor);
    if (deleted.has(anchor)) continue;
    for (const what of ["link", "control"] as const) {
      const of = (facts: string): string =>
        facts
          .split("\u0000")
          .filter((x) => x.startsWith(what))
          .join();
      if (what === "control" && leftOut(anchor, of(now))) continue;
      if (what === "link" && wentWithWords(from, to, texts.get(anchor))) continue;
      if (of(was) !== of(now) && !declared.some((c) => c.kind === what && c.on === anchor))
        out.push({ kind: "honesty.construct_undeclared", anchor, what });
    }
  }
  for (const anchor of picturesChanged(base, draft)) {
    changed.add(anchor);
    if (!declared.some((c) => c.kind === "control" && c.on === anchor))
      out.push({ kind: "honesty.construct_undeclared", anchor, what: "control" });
  }
  for (const c of declared)
    if ((c.kind === "link" || c.kind === "control") && c.on !== null && !changed.has(c.on) && !(c.kind === "link" && again.has(c.on)))
      out.push({ kind: "honesty.construct_missing", anchor: c.on, what: c.kind, key: c.key });
  return out;
}

function entryStatements(base: DocState, draft: DocState, ctx: CheckContext): CheckStatement[] {
  const b = entryFacts(base);
  const d = entryFacts(draft);
  const declared = new Set(
    (ctx.constructs ?? []).filter((c) => c.kind === "entry").map((c) => c.key),
  );
  const out: CheckStatement[] = [];
  const seen = new Set<string>();
  // The entry of a change set aside goes with its comment, which the check of the comments holds to a declared change.
  let kept: Set<string> | null = null;
  const held = (): Set<string> =>
    (kept ??= new Set(
      [...readDocument(draft.doc).comments.values()].flatMap((c) => c.aside?.key ?? []),
    ));
  for (const ns of new Set([...b.keys(), ...d.keys()])) {
    const was = b.get(ns) ?? new Map<string, string>();
    const now = d.get(ns) ?? new Map<string, string>();
    if (typeof was === "string" || typeof now === "string") {
      // A field tied to the part's data was given a value.
      if (was !== now && declared.has(`${ns} `)) seen.add(`${ns} `);
      else if (was !== now) out.push({ kind: "honesty.entry_undeclared", namespace: ns, key: "" });
      continue;
    }
    for (const key of new Set([...was.keys(), ...now.keys()])) {
      if (was.get(key) === now.get(key)) continue;
      seen.add(`${ns} ${key}`);
      if (ns === ASIDE_NS && !now.has(key) && !held().has(key.toUpperCase())) continue;
      if (!declared.has(`${ns} ${key}`))
        out.push({ kind: "honesty.entry_undeclared", namespace: ns, key });
    }
  }
  for (const key of declared)
    if (!seen.has(key) && !key.endsWith(" "))
      out.push({ kind: "honesty.construct_missing", anchor: null, what: "entry", key });
  return out;
}

/** Honesty's statements about links, controls and entries. `decided`: the base with the turn's review decisions applied. */
export function constructStatements(
  base: DocState,
  decided: DocState,
  draft: DocState,
  ctx: CheckContext,
): CheckStatement[] {
  return [...wrapperStatements(decided, draft, ctx), ...entryStatements(base, draft, ctx)];
}

/** The ids of a file's footnotes or endnotes, a separator's among them, in order. */
function noteIds(state: DocState, kind: "fn" | "en"): string[] {
  const k = NOTE_PARTS[kind];
  const part = related(relationshipsOf(state.doc, mainDocumentPart(state.doc)), k.rel);
  const tokens = part === null ? undefined : packagePart(state.doc, part)?.xml?.tokens;
  if (tokens === undefined) return [];
  const n = nameElements(tokens);
  return placesOf(n, `w:${k.note}`).map((i) => attr(n, i, "w", "id") ?? "");
}

/** A note id that more notes of one part share than did: another program's file may hold two of one id. */
function duplicateNoteIds(base: DocState, draft: DocState): CheckStatement[] {
  return (["fn", "en"] as const).flatMap((note) => {
    const had = Map.groupBy(noteIds(base, note), (id) => id);
    return [...Map.groupBy(noteIds(draft, note), (id) => id)].flatMap(([id, all]): CheckStatement[] =>
      all.length > Math.max(1, had.get(id)?.length ?? 0) ? [{ kind: "package.duplicate_note_id", note, id }] : [],
    );
  });
}

/** The content type a part needs by the relationship that reaches it, for the parts the core writes. */
const NEEDS: ReadonlyMap<string, string> = new Map([
  [NOTE_PARTS.fn.relType, NOTE_PARTS.fn.contentType],
  [NOTE_PARTS.en.relType, NOTE_PARTS.en.contentType],
  [CUSTOM_XML_PROPS_REL, CUSTOM_XML_PROPS_TYPE],
]);

/**
 * A part the draft adds that no relationship reaches, or whose content type is missing or, for a part the core writes,
 * not the one its relationship needs: a notes part typed only by the Default for .xml is no notes part to Word.
 */
function unregisteredParts(base: DocState, draft: DocState): CheckStatement[] {
  const out: CheckStatement[] = [];
  const had = new Set(packageParts(base.doc).map((p) => p.name));
  const tokens = packagePart(draft.doc, CONTENT_TYPES_PART)?.xml?.tokens;
  const parsed = tokens === undefined ? null : parseContentTypes(tokens);
  const types = parsed?.ok === true ? parsed.types : null;
  const reached = new Map<PartName, string>();
  // The package's own relationships reach parts too, as its core properties.
  for (const source of [null, ...packageParts(draft.doc).map((p) => p.name)])
    for (const r of relationshipsOf(draft.doc, source))
      if (r.part !== null) reached.set(r.part, r.type);
  const fresh = packageParts(draft.doc).filter(
    (p) => !had.has(p.name) && !p.name.endsWith(".rels") && p.name !== CONTENT_TYPES_PART,
  );
  for (const p of fresh) {
    const rel = reached.get(p.name);
    if (rel === undefined)
      out.push({ kind: "package.part_unregistered", part: p.name, missing: "relationship" });
    const type = types === null ? null : contentTypeOf(types, p.name);
    const need = rel === undefined ? undefined : NEEDS.get(rel);
    if (type === null || (need !== undefined && type !== need))
      out.push({ kind: "package.part_unregistered", part: p.name, missing: "content_type" });
  }
  return out;
}

/** A note id used twice, and a new part nothing registers. */
export function constructPackageStatements(base: DocState, draft: DocState): CheckStatement[] {
  return [...duplicateNoteIds(base, draft), ...unregisteredParts(base, draft)];
}

/** How many of the draft's notes the base has no note for (anchors/note-names.ts matchedNotes). */
function newNotes(base: DocState, draft: DocState): number {
  try {
    const was = bindAnchors(viewOf(base.doc), base.anchors);
    const now = bindAnchors(viewOf(draft.doc), draft.anchors);
    return [...matchedNotes(was, now).values()].filter((k) => k === null).length;
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return 0;
    throw error;
  }
}

/** Each fill slot's content, by block, name and order: a control's words, whether a merge field or a tag shows. */
function slotFacts(state: DocState): ReadonlyMap<string, string> {
  try {
    const bound = bindAnchors(viewOf(state.doc), state.anchors);
    return slotsBy(bound, [], () => slotsBound(bound));
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return new Map();
    throw error;
  }
}
const slotsBy = keptWith<ReadonlyMap<string, string>>();

function slotsBound(bound: BoundDoc): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  const wdoc = bound.view.wdoc;
  const seen = new Map<string, number>();
  for (const slot of slotsOf(bound)) {
    const base = `${slot.anchor}|${slot.by}|${slot.name}`;
    const k = seen.get(base) ?? 0;
    seen.set(base, k + 1);
    // A merge field a fill deleted in tracked mode is still a slot, in its w:del runs: it shows nothing.
    // A {{name}} tag that doc.fill's replace_text filled is gone from its block: its key has no content in the draft.
    const content =
      slot.by === "tag"
        ? "tag"
        : slot.by === "merge_field"
          ? removes(slot.field.revs)
            ? ""
            : "merge field"
          : slot.where === "inline"
            ? present(slot.control.children, wdoc).text
            : slot.sdt.blocks
                .map((b) => (b.k === "p" ? present(b.pieces, wdoc).text : ""))
                .join("\n");
    out.set(`${base}|${k}`, content);
  }
  return out;
}

/** What the card counts: new notes, links and controls that differ by block, filled slots, changed entries. */
/** Each block where a link or a content control arrived, changed or left: the writes Word cannot track. */
export function wrappersWritten(
  base: DocState,
  draft: DocState,
): ChangeCard["notTracked"][number][] {
  const b = wrapperFacts(base) ?? new Map<AnchorId, Wrappers>();
  const d = wrapperFacts(draft) ?? new Map<AnchorId, Wrappers>();
  const out: ChangeCard["notTracked"][number][] = [];
  for (const anchor of new Set([...b.keys(), ...d.keys()])) {
    if (b.get(anchor) === d.get(anchor)) continue;
    const [x, y] = [b, d].map((m) => factsOf(m.get(anchor))) as [string[], string[]];
    const moved = [...x.filter((s) => !y.includes(s)), ...y.filter((s) => !x.includes(s))];
    for (const what of ["link", "control"] as const)
      if (moved.some((s) => s.startsWith(what))) out.push({ anchor, what });
  }
  return out;
}

export function constructCounts(base: DocState, draft: DocState): ConstructCounts {
  const bs = slotFacts(base);
  const ds = slotFacts(draft);
  const fills = [...bs].filter(([key, text]) => ds.get(key) !== text).length;
  const notes = newNotes(base, draft);
  const b = wrapperFacts(base) ?? new Map<AnchorId, Wrappers>();
  const d = wrapperFacts(draft) ?? new Map<AnchorId, Wrappers>();
  let links = 0;
  let controls = 0;
  for (const anchor of new Set([...b.keys(), ...d.keys()])) {
    if (b.get(anchor) === d.get(anchor)) continue;
    const [x, y] = [b, d].map((m) => factsOf(m.get(anchor))) as [string[], string[]];
    const gone = x.filter((s) => !y.includes(s));
    const fresh = y.filter((s) => !x.includes(s));
    const count = (what: string): number =>
      Math.max(
        gone.filter((s) => s.startsWith(what)).length,
        fresh.filter((s) => s.startsWith(what)).length,
      );
    links += count("link");
    controls += count("control");
  }
  const be = entryFacts(base);
  const de = entryFacts(draft);
  let entries = 0;
  for (const ns of new Set([...be.keys(), ...de.keys()])) {
    if (ns === ASIDE_NS) continue;
    const x = be.get(ns) ?? new Map<string, string>();
    const y = de.get(ns) ?? new Map<string, string>();
    if (typeof x === "string" || typeof y === "string") continue;
    for (const key of new Set([...x.keys(), ...y.keys()])) if (x.get(key) !== y.get(key)) entries++;
  }
  return { notes, links, controls, fills, entries };
}
