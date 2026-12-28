// The pictures that lie beside a new deck, in its folder and the folders right in it, which ao new names in one line
// with their sizes, the largest first, and the layouts that take one: a deck is made with the photos at hand on its cover
// and its slides only where its maker knows of them. A folder with none gets no line.
import { closeSync, openSync, readdirSync, readSync, type Dirent } from "node:fs";
import { dirname, join } from "node:path";
import { pixelSize, type DeckModel } from "@agentic-office/service/core/pml";
import { q } from "@agentic-office/deck/change";

const PICTURE = /\.(?:png|jpe?g|gif)$/iu;
/** What is no picture for a slide: hidden, ao's own folders of a file, a program's packages. */
const NOT_HERE = /^\.|\.ao$|\.pages$|^node_modules$/u;
/** As many as one line names, and as many as are looked at. */
const [NAMED, LOOKED] = [8, 200];
/** A picture says its size in its first bytes, past the small one a camera puts there. */
const HEAD = 262_144;
/** The least width and height, in pixels, of a picture that fills half a slide without being blurred to the eye. */
const LARGE = 700;

interface Here {
  readonly name: string;
  readonly w: number;
  readonly h: number;
}

function entries(dir: string): Dirent[] {
  try {
    return readdirSync(dir, { withFileTypes: true }).filter((e) => !NOT_HERE.test(e.name));
  } catch {
    return [];
  }
}

function sizeOf(path: string): { readonly w: number; readonly h: number } | null {
  try {
    const at = openSync(path, "r");
    try {
      const head = new Uint8Array(HEAD);
      return pixelSize(head.subarray(0, readSync(at, head, 0, HEAD, 0)));
    } finally {
      closeSync(at);
    }
  } catch {
    return null;
  }
}

/** The pictures beside `file`, the largest first, each by its path from the file's folder. */
function picturesBeside(file: string): Here[] {
  const dir = dirname(file);
  const own = entries(dir);
  const names = [
    ...own.filter((e) => e.isFile()).map((e) => e.name),
    ...own.filter((e) => e.isDirectory()).flatMap((d) => entries(join(dir, d.name)).filter((e) => e.isFile()).map((e) => `${d.name}/${e.name}`)),
  ].filter((name) => PICTURE.test(name));
  return names
    .slice(0, LOOKED)
    .flatMap((name) => {
      const px = sizeOf(join(dir, name));
      return px === null ? [] : [{ name, ...px }];
    })
    .sort((a, b) => b.w * b.h - a.w * a.h || a.name.localeCompare(b.name));
}

/** The layouts of the deck that have a place for a picture, by name. */
const takeOne = (deck: DeckModel | null): string[] =>
  (deck?.masters ?? []).flatMap((m) => m.layouts).filter((l) => l.placeholders.some((p) => p.type === "pic")).map((l) => l.name);

/** The one line for the pictures beside a new deck; none where there are none. `deck`: the new one, for its layouts. */
export function picturesHere(file: string, deck: DeckModel | null): string[] {
  const all = picturesBeside(file);
  const first = all[0];
  if (first === undefined) return [];
  const listed = all.slice(0, NAMED).map((p) => `${p.name} (${p.w} × ${p.h})`).join(", ");
  const more = all.length > NAMED ? ` and ${all.length - NAMED} more` : "";
  const layouts = takeOne(deck);
  const large = Math.min(first.w, first.h) >= LARGE;
  const cover = large && layouts.includes("Photo Cover") ? "; \"Photo Cover\" on slide 1's head line opens the deck with one" : "";
  const own = layouts.length === 0 ? "" : `${layouts.map(q).join(" and ")} take${layouts.length === 1 ? "s" : ""} one by \`picture: ${first.name}\`${cover}. `;
  const where = `${own}Any place for content takes one by \`content: picture ${first.name}\`, each with \`alt:\` under it`;
  return [`Pictures here, in pixels: ${listed}${more}. ${where}.`];
}
