// The scope check: nothing changed outside the blocks and parts the receipts name. A change left untracked in tracked
// mode is the honesty check's to catch (honesty.reject_differs). Scope reads the compare engine, so a change of
// formatting alone, which the text of a block does not show, is a change too. Comments are not revisions: a comment
// write is a declared change on the block it names, and the comments story is judged by honesty.
import type {
  CheckContext,
  CheckResult,
  CheckStatement,
  DocState,
} from "@agentic-office/contracts";
import type { AnchorId, PartName } from "@agentic-office/types";
import { boundOf, listedSets, movable } from "../comments/threads.ts";
import { compareDocs } from "../compare/compare.ts";
import { packageParts, partBytes, type PackagePart } from "../opc/index.ts";
import { sameBytes } from "../opc/same-part.ts";
import {
  byAnchor,
  differences,
  flattenControls,
  keyedStories,
  shownStories,
  type Difference,
} from "./blocks.ts";
import { withDecisions } from "./honesty.ts";

const result = (check: CheckResult["check"], statements: CheckStatement[]): CheckResult => ({
  check,
  state: statements.length === 0 ? "pass" : "fail",
  statements,
});

type Parts = ReadonlyMap<string, PackagePart>;
const partsOf = (state: DocState): Parts => new Map(packageParts(state.doc).map((p) => [p.name, p]));

function contentOf(state: DocState, parts: Parts, name: string): string | Uint8Array | undefined {
  const xml = parts.get(name)?.xml ?? null;
  if (xml !== null) return xml.text;
  const bytes = partBytes(state.doc, name);
  return bytes?.ok === true ? bytes.bytes : undefined;
}

const sameContent = (a: string | Uint8Array | undefined, b: string | Uint8Array | undefined): boolean =>
  a instanceof Uint8Array && b instanceof Uint8Array ? sameBytes(a, b) : a === b;

function rewrittenParts(
  base: DocState,
  draft: DocState,
  declared: readonly PartName[],
): PartName[] {
  const [was, now] = [partsOf(base), partsOf(draft)];
  const names = new Set([...packageParts(base.doc), ...packageParts(draft.doc)].map((p) => p.name));
  const out: PartName[] = [];
  for (const name of names) {
    // A part no write touched is the same object in both.
    if (declared.includes(name) || was.get(name) === now.get(name)) continue;
    if (!sameContent(contentOf(base, was, name), contentOf(draft, now, name))) out.push(name);
  }
  return out;
}

const inText = (x: Difference): boolean => (x.after ?? x.before)?.scope !== "cmt";

/**
 * Blocks whose listed comments differ between the drafts, but for those a deleted block's or a paragraph deleted whole
 * had, which a tracked deletion or its decision lists elsewhere (threads.ts movable).
 */
function commentsMoved(
  base: DocState,
  draft: DocState,
  deleted: ReadonlySet<AnchorId>,
): AnchorId[] {
  const b = boundOf(base);
  const d = boundOf(draft);
  if (b === null || d === null) return [];
  const loose = movable(b, deleted);
  const was = listedSets(b, (id) => !loose.has(id));
  const now = listedSets(d, (id) => !loose.has(id));
  return [...new Set([...was.keys(), ...now.keys()])].filter((a) => was.get(a) !== now.get(a));
}

/**
 * Every block whose content or formatting differs between base and draft, by the compare engine, with the anchor
 * each version gives it. When the compare refuses a revision shape somewhere in the document, the check falls back
 * to comparing each block's text by anchor, so such a document is still checked. The comments story is left out:
 * commentsMoved and honesty judge it.
 */
function changedAnchors(base: DocState, draft: DocState): AnchorId[] | null {
  const out = compareDocs(base, draft);
  if (!out.ok) {
    if (out.refusal.code !== "unsafe_revision_shape") return null;
    const b = shownStories(base);
    const d = shownStories(draft);
    return b === null || d === null
      ? null
      : differences(byAnchor(b), byAnchor(d))
          .filter(inText)
          .map((x) => x.anchor);
  }
  // A block the compare reads as leaving one place and reaching another with its anchor and text the same only moved
  // in its alignment: a table moved whole past it, which the receipts name, or a line moved that reads much as it does.
  // No operation moves any other block.
  const pairs = out.list.changes.filter((c) => c.before?.anchor !== c.after?.anchor);
  const left = new Map(pairs.flatMap((c) => (c.before?.anchor ? [[c.before.anchor, c.before.text]] : [])));
  const moved = new Set(
    pairs.flatMap((c) => {
      const a = c.after?.anchor ?? null;
      return a !== null && left.get(a) === c.after?.text ? [a] : [];
    }),
  );
  // So does a table, whose rows and cells no change lists; its paragraphs are compared above.
  const tables = out.list.unwritable.filter((u) => u.kind === "table_structure");
  const gone = new Set(tables.flatMap((u) => (u.after === null ? [u.before] : [])));
  for (const u of tables)
    if (u.before === null && u.after !== null && gone.has(u.after) && !left.has(u.after))
      moved.add(u.after);
  const anchors = [
    ...out.list.changes
      .filter((c) => c.scope !== "cmt")
      .flatMap((c) => [c.before?.anchor ?? null, c.after?.anchor ?? null]),
    ...out.list.unwritable.filter((u) => u.scope !== "cmt").flatMap((u) => [u.before, u.after]),
  ].filter((a) => a === null || !moved.has(a));
  return renumberedOnly(base, draft, [
    ...new Set(anchors.filter((a): a is AnchorId => a !== null)),
  ]);
}

/** The anchors less those whose text differs only in note numbers: a new note renumbers the notes after it. */
function renumberedOnly(base: DocState, draft: DocState, anchors: AnchorId[]): AnchorId[] {
  const raw = [shownStories(base), shownStories(draft)];
  const keyed = keyedStories(base, draft);
  if (raw.includes(null) || keyed === null) return anchors;
  const [rb, rd] = raw.map((x) => byAnchor(x ?? []));
  const [kb, kd] = keyed.map((x) => byAnchor(x));
  return anchors.filter((a) => {
    const same = kb?.get(a)?.text === kd?.get(a)?.text && rb?.get(a)?.text !== rd?.get(a)?.text;
    const renumbered =
      same && flattenControls(rb?.get(a)?.text ?? "") !== flattenControls(rd?.get(a)?.text ?? "");
    return !renumbered;
  });
}
export function checkScope(base: DocState, draft: DocState, ctx: CheckContext): CheckResult {
  // A declared review decision is no unreceipted change, a rejected format change included: compare with the base as
  // the decisions left it.
  const changed = changedAnchors(withDecisions(base, ctx), draft);
  if (changed === null) return { check: "scope", state: "silent", statements: [] };
  const named = new Set(ctx.declared.map((x) => x.anchor));
  const commented = new Set(ctx.comments.map((c) => c.on));
  const deleted = new Set(ctx.declared.filter((x) => x.text === null).map((x) => x.anchor));
  const moved = commentsMoved(base, draft, deleted).filter(
    (a) => !named.has(a) && !commented.has(a),
  );
  const statements: CheckStatement[] = changed
    .filter((anchor) => !named.has(anchor))
    .map((anchor) => ({ kind: "scope.unreceipted_change", anchor }));
  for (const anchor of moved) statements.push({ kind: "scope.unreceipted_change", anchor });
  for (const part of rewrittenParts(base, draft, ctx.parts))
    statements.push({ kind: "scope.part_rewritten", part });
  return result("scope", statements);
}
