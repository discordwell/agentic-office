// An image in an empty picture place of a slide's layout, asked by that place's line ended with a file: `picture:
// pier.png` on a new slide, `{a1b2c3} picture · x … h 2.00: pier.png` on one that stands. The image fills the place,
// cropped to it and in its shape and border, as PowerPoint fills one.
import { plainOf, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { isMeasured } from "./facts.ts";
import { altOf, NO_ALT } from "./new-picture.ts";
import { pieceKey, pieceToken } from "./new-piece.ts";

/** Whether a layout's place of this name holds a picture: `picture`, `left picture`, `picture 2`. */
export const isPicturePlace = (name: string): boolean => /(?:^| )picture(?: \d+)?$/u.test(name);

/** Whether the line of an empty picture place now ends with a file. */
export const fillsPlace = (base: PieceNode, now: PieceNode): boolean =>
  isPicturePlace(base.label) && (base.text ?? "") === "" && base.alt === null && (now.text ?? "").trim() !== "";

/** The places no words and no image go in, and what each is for. */
const FOR: ReadonlyMap<string, string> = new Map([
  ["diagram", "a SmartArt diagram"],
  ["media", "a video or a sound"],
  ["clip art", "clip art"],
]);

/** Why words on the line of a place for a diagram, a video or a sound are not written; null for any other place. */
export function takesNoWords(p: PieceNode): string | null {
  const kind = [...FOR].find(([name]) => new RegExp(`(?:^| )${name}(?: \\d+)?$`, "u").test(p.label))?.[1];
  const words = (p.text ?? "") !== "" || p.paras.length > 0;
  return kind === undefined || !words
    ? null
    : `the ${p.label} place is for ${kind}, which holds no words and which a save does not make: leave this line out, and write the words as a \`text box\` or \`pieces · row\` line with a box of its own, \`x … y … w … h …\``;
}

/** The change that puts the image a place's line names in it; null where the line cannot be written, which is named. */
export function pictureInPlace(
  at: At,
  to: { readonly anchor: string; readonly slide: string; readonly after: string | null },
  p: PieceNode,
  problems: Problem[],
): Change | null {
  const image = (p.text ?? "").trim();
  const name = p.label.split(" · ")[0] ?? "";
  // An image fills its place as it is, so `crop to fill` says no more.
  const extra = p.facts.find((f) => !isMeasured(f) && !/^(?:alt\b|crop to fill$)/u.test(f));
  const alt = plainOf(altOf(p)).trim();
  if (extra !== undefined || alt === "") {
    problems.push({ at, why: extra === undefined ? NO_ALT : `${q(extra)} is no fact the line of a picture's place takes: it takes the image file, \`${name}: photo.png\`, and \`alt:\` under it` });
    return null;
  }
  return change(at, `${image} in the ${name} place`, "deck.picture", { slide: to.anchor, image, alt }, [to.anchor], to.slide, to.after);
}

/** The same on a new slide, whose place has an anchor once the slide is added. */
export function pictureOnNew(file: string, slide: string, p: PieceNode, problems: Problem[]): { readonly fills: NonNullable<Change["fills"]>; readonly changes: readonly Change[] } {
  const key = pieceKey(file, p.line);
  const lines = [p.line, ...(p.alt === null ? [] : [p.alt.line])];
  const made = pictureInPlace({ file, line: p.line, lines }, { anchor: pieceToken(key), slide, after: key }, p, problems);
  return made === null ? { fills: [], changes: [] } : { fills: [{ name: p.label, key }], changes: [made] };
}
