// A new picture on a slide, from an image file its line names by its name or its path (named-file.ts): in the box its
// line gives, or in the place it names, `picture: pier.jpg` or `right: picture pier.jpg` (core/deck-write/picture-add.ts).
import { plainOf, type PieceNode } from "@agentic-office/service/ao/deck";
import type { BlockCtx } from "./blocks.ts";
import { centredSaid } from "./centred.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { newCrop } from "./diff-crop.ts";
import { isMeasured, kindOf } from "./facts.ts";
import { fileInName, newName } from "./new-image.ts";
import { newLink, pieceKey } from "./new-piece.ts";
import { clausesOf } from "./stray.ts";

/** What a picture's line says it shows, `picture · alt "The quay" · x …`, where no line under it does. */
const altOn = (p: PieceNode): string | null =>
  clausesOf(p).map((x) => /^alt(?: text)?:? "(.*)"$/u.exec(x)?.[1]).find((x) => x !== undefined) ?? null;

/** What a new picture's lines say it shows. */
export const altOf = (p: PieceNode): string => p.alt?.text ?? altOn(p) ?? "";

export const NO_ALT = "a new picture says what it shows, for people who cannot see it: write `alt: ` and a description on the line under it, two spaces in, as `  alt: The orchard in May, seen from the gate`";

/** A new picture from an image file: `picture: <file>`, its box after its name or none, with its `alt:` under it. */
export function pictureChange(
  c: BlockCtx,
  at: At & { readonly lines: readonly number[] },
  p: PieceNode,
  box: Record<string, number> | null,
  problems: Problem[],
): Change[] {
  const image = (p.text ?? "").trim() || (fileInName(p) ?? "");
  const name = newName(p);
  if (image === "") {
    problems.push({
      at,
      why: "a new picture gives the image file, by its path from the deck's folder: `picture: photo.png` in the slide's own place for one, or `picture · x 1.00 y 2.00 w 3.00 h 2.00: photo.png` in a box, then `alt:` under it",
    });
    return [];
  }
  const other = p.facts.find((f) => !isMeasured(f) && !["link", "crop"].includes(kindOf(f) ?? "") && !/^alt\b/u.test(f));
  if (other !== undefined) {
    problems.push({
      at,
      why: `${q(other)} is no fact a new picture's line takes: it takes its box, \`crop to fill\` or \`crop left 10% right 5%\`, \`link https://…\` and, after a colon, the image file by its path from the deck's folder`,
    });
    return [];
  }
  const cut = newCrop(p);
  if ("why" in cut) {
    problems.push({ at, why: cut.why });
    return [];
  }
  const alt = plainOf(altOf(p)).trim();
  if (alt === "") {
    problems.push({ at, why: NO_ALT });
    return [];
  }
  // A line with no box says which place it goes in; `picture` alone, the slide's first that takes one.
  const place = p.label.split(" · ")[0] ?? "";
  const into = box !== null || place === "picture" ? {} : { into: place };
  const add = change(
    at,
    `a picture added from ${image}${centredSaid(p.box)}`,
    "deck.picture",
    { slide: c.slide, image, ...(name === null ? {} : { name }), alt, ...(box === null ? {} : { at: box }), ...into, ...cut },
    [c.slide],
    c.slide,
    c.after,
  );
  const key = pieceKey(c.file, p.line);
  const link = newLink({ ...c, line: p.line, key }, at, p);
  return [{ ...add, makes: key }, ...link];
}
