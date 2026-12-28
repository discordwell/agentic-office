// The construct writes a proposal's live ops declare, as the checks take them: a link or a control on the block an
// op names, a link on a new block that holds one or a paragraph moved with one, an entry by its namespace and key, a file property or a bookmark
// by its name. Fills and notes are tracked, so they are not declared here, but the entry an older drop-down has chosen.
import type {
  DeclaredConstruct,
  DocState,
  OpEffect,
  ProposalEntry,
  ReceiptNote,
  RenumberedNote,
} from "@agentic-office/contracts";
import { ledElsewhere, newField } from "@agentic-office/contracts/marks";
import type { AnchorId, FillPlace, OpId, SetField, StoryScope } from "@agentic-office/types";
import { bindAnchors, matchedNotes } from "../../core/anchors/index.ts";
import { byAnchor, shownStories } from "../../core/checks/index.ts";
import { chartBlocks, chartNamed } from "../../core/constructs/chart.ts";
import { boxesIn } from "../../core/constructs/check.ts";
import { wrappersIn } from "../../core/constructs/edges.ts";
import { bookmarkNames } from "../../core/constructs/bookmarks.ts";
import { fillablesIn } from "../../core/constructs/fill-place.ts";
import { listsIn } from "../../core/constructs/older.ts";
import { refMark } from "../../core/constructs/reference.ts";
import { formFields, tiedField, type FormField } from "../../core/fields/find.ts";
import { anchorsOf, fieldNamed } from "../../core/fields/resolve.ts";
import { isMovedWhole } from "../../core/ops/table-blocks.ts";
import { FILE_PROPERTIES, packagePart, packageParts, samePart } from "../../core/opc/index.ts";
import { boxLinks } from "../../core/projection/box-words.ts";
import { viewOf } from "../../core/projection/view.ts";
import { customXmlParts } from "../../core/wml/index.ts";

export function declaredConstructs(
  entries: readonly ProposalEntry[],
  created: ReadonlyMap<OpId, readonly AnchorId[]>,
  state: DocState,
): DeclaredConstruct[] {
  // A new block that a later op deleted took its link with it, so nothing is declared on it.
  let held: ReadonlySet<AnchorId> | null = null;
  const live = { has: (anchor: AnchorId): boolean => (held ??= new Set(state.anchors.entries.map((a) => a.anchor))).has(anchor) };
  // A link taken off a paragraph moved here is on neither side: the paragraph's own links are what it holds now.
  const movedHere = new Set(
    entries.flatMap(({ op, source }) =>
      source.op === "insert_blocks"
        ? source.blocks.flatMap((b, k) =>
            b.moved === true && !isMovedWhole(b) ? (created.get(op)?.[k] ?? []) : [],
          )
        : [],
    ),
  );
  return entries.flatMap((e): DeclaredConstruct[] => {
    if (e.state !== "live") return [];
    const op = e.source;
    if (op.op === "set_link" && op.target === null && movedHere.has(op.anchor)) return [];
    if (
      op.op === "set_link" ||
      (op.op === "set_box" && op.words.some((w) => ledElsewhere(w.was, w.text)))
    )
      return [{ kind: "link", on: op.anchor, key: "" }];
    if (op.op === "set_control" || op.op === "set_check" || op.op === "set_alt" || op.op === "set_picture")
      return [{ kind: "control", on: op.anchor, key: "" }];
    if (op.op === "set_chart") {
      const part = chartNamed(state, op);
      return (part === null ? [] : chartBlocks(state, part)).map((on) => ({ kind: "control", on, key: "" }));
    }
    if (op.op === "fill_place") {
      const tied = tiedAt(state, op);
      if (tied !== undefined) return fieldStates(state, tied);
      if (choosesEntry(state, op)) return [{ kind: "control", on: op.anchor, key: "" }];
    }
    if (op.op === "review_revisions") return dataOf(state, formFields(state.doc));
    if (op.op === "set_field") return fieldStates(state, fieldNamed(state.doc, bindAnchors(viewOf(state.doc), state.anchors), op));
    if (op.op === "add_bookmark") return [{ kind: "bookmark", on: op.anchor, key: op.name }];
    if (op.op === "set_ref") return refMarks(state);
    if (op.op === "set_custom_xml")
      return [{ kind: "entry", on: null, key: `${op.namespace} ${op.key}` }];
    // Languages taken off styles and runs (unmark) are a change of the language too.
    if (op.op === "set_properties")
      return [...FILE_PROPERTIES, "language" as const, "editing" as const].flatMap((key) =>
        op[key] === undefined && (key !== "language" || op.unmark === undefined)
          ? []
          : [{ kind: "property" as const, on: null, key }],
      );
    // A header or footer a section took as its own copies the links and controls of the blocks it copies.
    if (op.op === "set_section")
      return copiedConstructs(
        state,
        (created.get(e.op) ?? []).filter((a) => live.has(a)),
      );
    if (op.op === "replace_text" && makesForm(op.fields))
      return formsOn(state, [op.anchor, ...(created.get(e.op) ?? [])]);
    if (op.op === "insert_blocks" || op.op === "insert_note") {
      // made[k] is block k only because an op with links writes one paragraph per block: the core refuses links on
      // a table, row or cell block and a table beside a paragraph (blocksProblem), and a note of cells (textBlocks).
      const made = created.get(e.op) ?? [];
      const forms = op.blocks.some((b) => makesForm(b.fields)) ? formsOn(state, made) : [];
      const own = op.blocks.flatMap((b, k): DeclaredConstruct[] => {
        const on = made[k];
        // One that went as it stands is the same block with the same links and controls; its copy, where the move is
        // tracked, has them on blocks of its own, and one made here brings its own.
        if (isMovedWhole(b)) return b.like !== undefined && made.includes(b.like) ? [] : copiedConstructs(state, made.filter((a) => live.has(a)));
        if (on !== undefined && live.has(on) && b.moved === true)
          return copiedConstructs(state, [on]);
        return on === undefined || !live.has(on) || (b.links ?? []).length === 0
          ? []
          : [{ kind: "link", on, key: "" }];
      });
      return [...own, ...forms];
    }
    return [];
  });
}

/** Each bookmark a reference made at the place it leads to, which its name tells (refMark). */
function refMarks(state: DocState): DeclaredConstruct[] {
  const names = new Set(bookmarkNames(viewOf(state.doc).wdoc));
  return state.anchors.entries.flatMap(({ anchor }): DeclaredConstruct[] => {
    const key = refMark(anchor);
    return names.has(key) ? [{ kind: "bookmark", on: anchor, key }] : [];
  });
}

/** Whether a text's tokens (NewBlock.fields) make a control: a new form field, or a copy of one the file has. */
const makesForm = (fields: readonly string[] | undefined): boolean =>
  (fields ?? []).some((t) => newField(t) !== null || /^⟦(?:control|field FORM)/u.test(t));

/** A control declared on each block that holds one the op's text made. */
const formsOn = (state: DocState, on: readonly AnchorId[]): DeclaredConstruct[] =>
  copiedConstructs(state, on).filter((d) => d.kind === "control");

/** The field a fill names by its place, where it is tied to data. */
function tiedAt(state: DocState, op: FillPlace): FormField | undefined {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const at = bound.at.get(op.anchor);
  const b = at === undefined ? undefined : bound.stories[at.story]?.story.blocks[at.block];
  const piece = b?.source.k === "p" ? fillablesIn(b.source.para.pieces)[op.place - 1] : undefined;
  return b === undefined || piece === undefined ? undefined : tiedField(state.doc, b.scope, piece.at);
}

/** Whether the fill chose an entry of an older drop-down, which no revision records (write-older.ts). */
function choosesEntry(state: DocState, op: FillPlace): boolean {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const at = bound.at.get(op.anchor);
  const b = at === undefined ? undefined : bound.stories[at.story]?.story.blocks[at.block];
  const field = b?.source.k === "p" ? fillablesIn(b.source.para.pieces)[op.place - 1] : undefined;
  return field?.k === "field" && field.form?.k === "list";
}

/** The parts that hold the data these fields are tied to, which their values change and no revision records. */
function dataOf(state: DocState, fields: readonly FormField[]): DeclaredConstruct[] {
  const parts = new Set(fields.flatMap((f) => f.tie?.part ?? []));
  return parts.size === 0 ? [] : customXmlParts(state.doc).flatMap((p) => (parts.has(p.part) ? [{ kind: "entry" as const, on: null, key: `${p.namespace} ` }] : []));
}

/**
 * What a field's value changes that no revision records: a box ticked or an older list's entry chosen, at each paragraph
 * that shows one, and the data it is tied to.
 */
function fieldStates(state: DocState, field: FormField | undefined): DeclaredConstruct[] {
  if (field === undefined) return [];
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const same = field.tie === null ? [field] : formFields(state.doc).filter((f) => f.tie?.key === field.tie?.key);
  const states = same.filter(({ kind, sites: [site] }) => kind === "tick" || (site?.is.k === "field" && site.is.form?.k === "list"));
  return [...dataOf(state, [field]), ...states.flatMap((f) => anchorsOf(bound, f)).flatMap((on): DeclaredConstruct[] => {
    const at = bound.at.get(on);
    const b = at === undefined ? undefined : bound.stories[at.story]?.story.blocks[at.block];
    return b?.source.k === "p" ? [{ kind: "control", on, key: "" }] : [];
  })];
}

/** A link and a control declared on each of `made` that holds one: the blocks of a copied story. */
function copiedConstructs(state: DocState, made: readonly AnchorId[]): DeclaredConstruct[] {
  if (made.length === 0) return [];
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  return made.flatMap((on): DeclaredConstruct[] => {
    const at = bound.at.get(on);
    const b = at === undefined ? undefined : bound.stories[at.story]?.story.blocks[at.block];
    if (b !== undefined && boxLinks(b.body).length > 0) return [{ kind: "link", on, key: "" }];
    if (b?.source.k !== "p") return [];
    const pieces = b.source.para.pieces;
    const kinds = wrappersIn(pieces).map((p) => (p.k === "link" ? "link" : "control"));
    if (boxesIn(pieces).length > 0 || listsIn(pieces).length > 0) kinds.push("control");
    return [...new Set(kinds)].map((kind) => ({ kind, on, key: "" }));
  });
}

/** True when some part's content differs between the two states, or one holds a part the other lacks. */
export function partsDiffer(a: DocState, b: DocState): boolean {
  const names = new Set([...packageParts(a.doc), ...packageParts(b.doc)].map((p) => p.name));
  for (const name of names) {
    const x = packagePart(a.doc, name);
    const y = packagePart(b.doc, name);
    if (x === undefined || y === undefined) return true;
    const tx = x.xml?.text;
    const ty = y.xml?.text;
    if (tx !== undefined || ty !== undefined) {
      if (tx !== ty) return true;
      continue;
    }
    if (!samePart(a.doc, b.doc, name)) return true;
  }
  return false;
}

/** The blocks a batch's construct writes are on, with their scope and text now: declared even when no text changed. */
export function constructBlocks(
  effect: OpEffect,
  after: DocState,
): {
  readonly anchor: AnchorId;
  readonly op: OpId;
  readonly scope: StoryScope;
  readonly text: string;
}[] {
  const now = byAnchor(shownStories(after) ?? []);
  return effect.constructs.flatMap((c) => {
    const block = c.on === null ? undefined : now.get(c.on);
    return c.on === null || block === undefined
      ? []
      : [{ anchor: c.on, op: c.op, scope: block.scope, text: block.text }];
  });
}

/**
 * The notes whose number a write changed, each by its number before and after, as the receipt names them. A note is
 * the one it was before the write by core/anchors/note-names.ts, not by its id, which a new note moves.
 */
export function renumberedNotes(before: DocState, after: DocState): ReceiptNote[] {
  const b = bindAnchors(viewOf(before.doc), before.anchors);
  const a = bindAnchors(viewOf(after.doc), after.anchors);
  const matched = matchedNotes(b, a);
  const notes = [...a.view.wdoc.noteNumbers].flatMap(([key, now]): RenumberedNote[] => {
    const was = matched.get(key);
    const old = was === null || was === undefined ? undefined : b.view.wdoc.noteNumbers.get(was);
    return old === undefined || old === now
      ? []
      : [{ kind: key.startsWith("fn:") ? "fn" : "en", was: old, now }];
  });
  return notes.length === 0 ? [] : [{ note: "notes_renumbered", notes }];
}
