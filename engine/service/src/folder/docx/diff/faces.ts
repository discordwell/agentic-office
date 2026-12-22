// Hand-set faces as a save reads them: a line's own face words in its [ ], over which each span's words lay, give
// each text the face it will show; its style's values come off, so a face the style gives is no face. A field that
// changed is set on its words, or taken off with null so their styles' shows.
import type { InlineToken, RunLook } from "@agentic-office/contracts";
import type { FolderLine, LineFaces } from "@agentic-office/contracts/folder";
import {
  FACED,
  faceKey,
  faceWord,
  isFaceWord,
  isParaLookWord,
  overLook,
  type FaceOf,
} from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { plainFace, spanOf } from "../render/faces.ts";
import { linkOps } from "./links.ts";
import { spanOps, type Kept } from "./marks.ts";
import { unitsOf, type Unit } from "./units.ts";

/** The face words of a line's [ ], read as one face. */
export function metaFace(meta: readonly string[]): RunLook {
  const out: { -readonly [K in keyof RunLook]: RunLook[K] } = {};
  for (const m of meta) faceWord(m, out);
  return out;
}

/**
 * A table line's face words, a reading of its cells' own face that a save never writes, changed or left out: the
 * rest of the line is written and the save notes where fonts are set.
 */
export const tableFaceChanged = (line: FolderLine, was: FolderLine): boolean =>
  line.kind === "fixed" &&
  was.kind === "fixed" &&
  (line.meta ?? []).filter(isFaceWord).join(" · ") !==
    (was.meta ?? []).filter(isFaceWord).join(" · ");

/** The like {anchor} a new line's [ ] may hold: the line it copies (diff/like.ts). */
export const LIKE: RegExp = /^like \{([0-9a-z]{6})\}$/u;

/**
 * A new block copies its like whole, its paragraph's own look and its mark's run look (NewBlock.copy), when its line
 * names it with [like {anchor}], is a moved line, whose block keeps its indent, tabs and spacing, or is an equation
 * alone copying one (`whole`), whose paragraph's look a new equation takes.
 */
export const copied = (
  like: AnchorId | null,
  moved: string | null,
  meta: readonly string[],
  whole = false,
): { readonly copy?: true } =>
  like !== null && (whole || moved !== null || meta.some((m) => LIKE.test(m)))
    ? { copy: true }
    : {};

/** A line's [ ] without its face words, its indent and tab words, and its like: a rendering's looks and a copy. */
export const withoutFaces = (meta: readonly string[]): string[] =>
  meta.filter((m) => !isFaceWord(m) && !LIKE.test(m) && !isParaLookWord(m));

/** An atom whose runs take a face (FACED) with the face it will show, as a text has it; another as it is. */
function facedAtom(
  t: Extract<InlineToken, { t: "atom" }>,
  own: RunLook,
  style: RunLook,
): InlineToken {
  const { look: _drop, ...bare } = t;
  const look = FACED.has(t.atom) ? plainFace(overLook(own, t.look), style) : undefined;
  return look === undefined ? bare : { ...bare, look };
}

/** Each text, tab and field with the face it will show: `own` under its span's words, its style's taken off. */
export function shownFaces(
  tokens: readonly InlineToken[],
  own: RunLook,
  style: RunLook,
): InlineToken[] {
  return tokens.map((t): InlineToken => {
    if (t.t === "link") return { ...t, children: shownFaces(t.children, own, style) };
    if (t.t === "atom") return facedAtom(t, own, style);
    if (t.t !== "text" && t.t !== "tab") return t;
    const look = plainFace(overLook(own, t.look), style, t.t === "text" ? t.text : undefined);
    const faced = look === undefined ? {} : { look };
    return t.t === "tab"
      ? { t: "tab", ...faced, ...(t.marks === undefined ? {} : { marks: t.marks }) }
      : { t: "text", text: t.text, marks: t.marks, ...faced };
  });
}

/**
 * The formats a new line's block takes once made, by "@j": each stretch of its words whose face, its own face words
 * under its spans', is not plain. A line that names no face keeps the one its insert copies from the line it is like.
 * A face the block already has is the core's no_change, which a save leaves out. `words`: what its copy gives the words
 * and what they take in its place (mark-look.ts likeWords).
 */
export const newFaceOps = (
  meta: readonly string[],
  tokens: readonly InlineToken[],
  j: number,
  words: { readonly from: RunLook; readonly to: RunLook } = { from: {}, to: {} },
): DocOp[] => facesOn(`@${j}` as AnchorId, meta, tokens, words.to, words.from);

/** Whether a unit of a line shows a face: a text, a tab, and a field, whose runs take that of the words around it. */
const takesFace = (u: Unit): boolean =>
  u.kind === "text" || u.kind === "tab" || (u.kind === "atom" && FACED.has(u.atom ?? "control"));

/**
 * The formats of newFaceOps on a block a save makes, by its pending anchor: a new cell paragraph's too. `has`: the face
 * its insert writes its words in, a new table's line's (table-line.ts), which only a span over it changes; `from`, where
 * the insert writes them in another than they are to have.
 */
export function facesOn(
  anchor: AnchorId,
  meta: readonly string[],
  tokens: readonly InlineToken[],
  has: RunLook = {},
  from: RunLook = has,
): DocOp[] {
  const units = unitsOf(shownFaces(tokens, overLook(has, metaFace(meta)), {}));
  const look = plainFace(from, {});
  if (units.every((u) => faceKey(u.look) === faceKey(look) && u.link === null)) return [];
  const kept: Kept[] = units.flatMap((u, i) => {
    if (!takesFace(u)) return [];
    const { look: _drop, ...plain } = u;
    const base = { ...plain, link: null, ...(look === undefined ? {} : { look }) };
    return [{ at: i, slot: i, base, now: u, fresh: true as const }];
  });
  const links = linkOps(
    anchor,
    units,
    units.map(() => null),
  );
  return [...spanOps(anchor, units, kept, LINKED).ops, ...links];
}
const FORMATS: ReadonlySet<DocOp["op"]> = new Set(["format_runs"]);
const LINKED: ReadonlySet<DocOp["op"]> = new Set(["format_runs", "set_link"]);

/**
 * The format_runs that put a line's marks and faces back after its runs' own properties are cleared: each
 * stretch of its words with one set of marks and one face, as the line shows them, in one operation, so no two
 * formats of one batch meet on a run.
 */
export function restoredOps(
  anchor: AnchorId,
  meta: readonly string[],
  tokens: readonly InlineToken[],
): DocOp[] {
  const units = unitsOf(shownFaces(tokens, metaFace(meta), {}));
  const kept: Kept[] = units.flatMap((u, i) => {
    if (!takesFace(u)) return [];
    const { look: _drop, ...plain } = u;
    return [{ at: i, slot: i, base: { ...plain, marks: [] }, now: u }];
  });
  return [...spanOps(anchor, units, kept, FORMATS).ops];
}

/** How texts whose faces were made shown print again in a line with this own face. */
export function printFace(own: RunLook, style: RunLook): FaceOf {
  return spanOf({ style, own: plainFace(own, style) ?? {} } satisfies LineFaces);
}
