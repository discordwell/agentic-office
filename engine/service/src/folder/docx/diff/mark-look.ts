// The look of a paragraph's mark, as a line's [ ] gives it. The mark gives a paragraph with no words its height, and
// draws the number before a line's words, so a look put on a whole line or taken off it goes to its mark too, as Word
// does with a paragraph selected whole.
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { RunLook } from "@agentic-office/contracts";
import type { LineFaces } from "@agentic-office/contracts/folder";
import { faceKey, numberSize, SCRIPTS } from "@agentic-office/contracts/marks";
import { plainFace, setBy } from "../render/faces.ts";
import { alikeIn, namesFont, parted } from "../render/line-fonts.ts";
import { faceChange, type FaceFields } from "./face-change.ts";
import { metaFace } from "./faces.ts";
import type { BlockLine } from "./line.ts";

/** Whether a line has no words: its paragraph is empty. */
export const wordless = (l: BlockLine): boolean =>
  l.text.every((t) => t.t === "text" && t.text.trim() === "");

const PLAIN: LineFaces = { style: {}, own: {} };

/** The font, size and colour a line's [ ] asks its number to be drawn in: its words', its size the one it names. */
function numberFace(meta: readonly string[], style: RunLook): RunLook {
  const { highlight: _marker, lang: _tongue, ...face } = metaFace(meta);
  const size = meta.map(numberSize).find((n) => n !== null);
  return plainFace({ ...face, ...(size === undefined ? {} : { size }) }, style) ?? {};
}

/** `change` less what the mark has already, and less a look given to a mark that draws no number and states none. */
function askedOf(change: FaceFields, mark: RunLook, draws: boolean): FaceFields {
  const held = (field: string): boolean =>
    field === "font" || field === "fonts" ? namesFont(mark) : mark[field as keyof RunLook] !== undefined;
  return Object.fromEntries(
    Object.entries(change).filter(([field, v]) => (v === null ? held(field) : draws || held(field))),
  );
}

const onMark = (anchor: AnchorId, fields: FaceFields, clear = false): DocOp[] =>
  Object.keys(fields).length === 0 && !clear
    ? []
    : [{ op: "format_runs", anchor, mark: true, ...(clear ? { clear } : {}), ...fields }];

/**
 * The operation that gives the mark of line `now` the look its [ ] names: for a line with no words the font and size,
 * a colour or a highlight showing nothing there; for one with words what was put on the whole line or taken off it.
 * `cleared`: the save clears the words' own properties, and so the mark's. [] for none.
 */
export function markOps(
  a: AnchorId,
  was: BlockLine,
  now: BlockLine,
  faces: LineFaces = PLAIN,
  cleared = false,
): DocOp[] {
  const { style, mark } = faces;
  if (wordless(now)) {
    const face = (l: BlockLine): RunLook | undefined => plainFace(setBy(metaFace(l.meta)), style);
    // A line that loses its words has their face in its [ ], which says nothing of its mark's.
    return onMark(a, faceChange(wordless(was) ? face(was) : undefined, face(now)) ?? {});
  }
  const draws = now.marker?.m === "item" || (now.label ?? was.label) !== null;
  const asked = numberFace(now.meta, style);
  const clear = cleared && mark !== undefined;
  const change = faceChange(clear ? {} : numberFace(was.meta, style), asked) ?? {};
  return onMark(a, askedOf(change, mark ?? {}, draws), clear);
}

type Said = "fonts" | "size" | "color";
const same = (a: RunLook, b: RunLook, k: Said): boolean =>
  k === "fonts"
    ? alikeIn(a, b, SCRIPTS)
    : String(a[k] ?? "").toLowerCase() === String(b[k] ?? "").toLowerCase();
const says = (f: RunLook, k: Said): boolean => (k === "fonts" ? namesFont(f) : f[k] !== undefined);
/** The typefaces, size and colour of `f` for which `keep` holds. */
const pick = (f: RunLook, keep: (k: Said) => boolean): RunLook => ({
  ...(keep("fonts") ? parted(f).fonts : {}),
  ...(f.size !== undefined && keep("size") ? { size: f.size } : {}),
  ...(f.color !== undefined && keep("color") ? { color: f.color } : {}),
});

/**
 * The operation that gives the mark of a new item line the look its [ ] names, where the line it copies has another: its
 * number then stands in its words' look. In its like's look it keeps the mark it copies, so it stands as its like does.
 * That of a new line with no words takes the font and size its [ ] names.
 */
export function newMarkOps(a: AnchorId, now: BlockLine, like: LineFaces = PLAIN): DocOp[] {
  if (wordless(now)) return onMark(a, faceChange(undefined, plainFace(setBy(metaFace(now.meta)), {})) ?? {});
  const asked = numberFace(now.meta, like.style);
  const copied: RunLook = { ...like.own, ...(like.number === undefined ? {} : { size: like.number }) };
  const other = pick(asked, (k) => !same(asked, copied, k));
  return onMark(a, faceChange(pick(like.mark ?? {}, (k) => says(other, k)), other) ?? {});
}

/**
 * A new line's words are written in the look of the mark of the line it copies (core/revisions/write/blocks.ts). Where
 * that line's words have another font, size or colour: `from`, the mark's, and `to`, the words', which the new words
 * take instead.
 */
export function likeWords(like: LineFaces = PLAIN): { readonly from: RunLook; readonly to: RunLook } {
  const mark = plainFace(like.mark, like.style) ?? {};
  const from = pick(mark, (k) => !same(mark, like.own, k));
  return { from, to: pick(like.own, (k) => says(from, k)) };
}
