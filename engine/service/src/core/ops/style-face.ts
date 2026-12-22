// A paragraph style's face as a format gives it (SetParagraph with toStyle): the run properties to write and the note's
// words for it, the paragraphs that have the style and those whose runs set their own face; and the refusals of a face
// asked of a paragraph alone, and of a change to a style the file does not define.
import type { RefusalReason } from "@agentic-office/contracts";
import { SCRIPTS, scriptsTold, type Script } from "@agentic-office/contracts/marks";
import type { SetParagraph } from "@agentic-office/types";
import {
  effectiveProps,
  facesDrawn,
  fontsSaid,
  paragraphStyleId,
  paragraphStyleName,
  statesFont,
  withFaces,
  type RunProps,
  type StyleSheet,
} from "../styles/index.ts";
import type { RunFace } from "../styles/style-run.ts";
import type { WBlock } from "../wml/index.ts";

/** A face is a style's: a paragraph's own font is run formatting, which a run format sets. */
export const faceWithoutStyle = (index: number, field: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].${field}`,
      problem: `${field} without toStyle`,
      expected: "toStyle: true, so the paragraph's style takes the face",
      didYouMean: null,
    },
  ],
});

/** A change to a style that lines name and the styles part lacks: such a style has no look to change. */
export const styleNotDefined = (
  sheet: StyleSheet,
  id: string,
  index: number,
): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].toStyle`,
      problem: `these lines name the style "${id}", which the file does not define, so it has no look to change`,
      expected: `lines of a style the file defines: put [${paragraphStyleName(sheet, null)}] at the head of each and change that style's line`,
      didYouMean: null,
    },
  ],
});

/** The paragraphs of style `id` among `blocks`, in cells too; one with no style has the default style. */
export function countOf(blocks: readonly WBlock[], id: string, sheet: StyleSheet): number {
  let n = 0;
  for (const b of blocks)
    if (b.k === "p") n += paragraphStyleId(sheet, b.styleId) === id ? 1 : 0;
    else if (b.k === "sdt") n += countOf(b.blocks, id, sheet);
    else for (const r of b.rows) for (const c of r.cells) n += countOf(c.blocks, id, sheet);
  return n;
}

/** The face fields an op names: font, size, colour, bold, italic, and the style's own languages. */
export const FACE = ["font", "fonts", "size", "color", "bold", "italic", "language"] as const;

/**
 * "Calibri 11 pt": a face as a note says it, its typeface that of each of `scripts`, with the colour, bold and italic
 * the op names.
 */
function faceText(p: RunProps, op: SetParagraph, scripts: readonly Script[]): string {
  const color =
    p.color === undefined || p.color === "auto" || p.color === "000000" ? "black" : p.color;
  const sized = p.sz === undefined ? "" : `${Number(p.sz) / 2} pt`;
  const more = op.color !== undefined || op.bold !== undefined || op.italic !== undefined;
  const font = fontsSaid(facesDrawn(p), scripts);
  const face = font === null && sized === "" ? [`no font or size${more ? "," : ""}`] : [font ?? "", sized];
  return [
    ...([op.font, op.fonts, op.size].every((x) => x === undefined) ? [] : face),
    op.color === undefined ? "" : `colour ${color}`,
    op.bold === undefined ? "" : p.b === true ? "bold" : "not bold",
    op.italic === undefined ? "" : p.i === true ? "italic" : "not italic",
  ]
    .filter((x) => x !== "")
    .join(" ");
}

/**
 * The face the op gives style `id`, when it differs from the face the style has: the run properties to write, in the
 * file's half-points, and the note's words before and after; null when the op names no face or the style has it.
 * `used`: the scripts the document's words are written in, whose typefaces the note tells.
 */
export function styleFace(
  sheet: StyleSheet,
  id: string,
  op: SetParagraph,
  used: readonly Script[],
): {
  readonly run: RunFace;
  readonly said: { readonly before: string; readonly after: string };
} | null {
  if (FACE.every((f) => f === "language" || op[f] === undefined)) return null;
  const now = effectiveProps(sheet, id, null, {});
  const half = op.size === undefined ? undefined : String(Math.round(op.size * 2));
  const next: RunProps = {
    ...withFaces(now, op),
    ...(half === undefined ? {} : { sz: half }),
    ...(op.color === undefined ? {} : { color: op.color }),
    ...(op.bold === undefined ? {} : { b: op.bold }),
    ...(op.italic === undefined ? {} : { i: op.italic }),
  };
  const scripts = SCRIPTS.filter((s) => used.includes(s) || op.fonts?.[s] !== undefined);
  const before = faceText(now, op, scripts);
  const after = faceText(next, op, scripts);
  if (before === after) return null;
  const run: RunFace = {
    ...(op.font === undefined ? {} : { font: op.font }),
    ...(op.fonts === undefined ? {} : { fonts: op.fonts }),
    ...(half === undefined ? {} : { size: half }),
    ...(op.color === undefined ? {} : { color: op.color }),
    ...(op.bold === undefined ? {} : { bold: op.bold }),
    ...(op.italic === undefined ? {} : { italic: op.italic }),
  };
  return { run, said: { before, after } };
}

/** The paragraphs of style `id` whose runs set their own font or size, which a new face of the style leaves as is. */
export function ownFace(blocks: readonly WBlock[], id: string, sheet: StyleSheet): number {
  let n = 0;
  for (const b of blocks)
    if (b.k === "p") {
      const own = b.pieces.some(
        (x) =>
          x.k === "text" &&
          x.text.trim() !== "" &&
          (x.direct.sz !== undefined || scriptsTold(x.text, x.direct).some((s) => statesFont(x.direct, s))),
      );
      n += paragraphStyleId(sheet, b.styleId) === id && own ? 1 : 0;
    } else if (b.k === "sdt") n += ownFace(b.blocks, id, sheet);
    else for (const r of b.rows) for (const c of r.cells) n += ownFace(c.blocks, id, sheet);
  return n;
}
