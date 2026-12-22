// A picture typed in deck.md or theme.md, which hold none: it asks for a picture on every slide, so the save names the
// very lines to write in master.md, with the box and the image file the typed line has.
import { exampleIn, MASTER_MD } from "./master-text.ts";

export interface PictureTyped {
  /** The typed line's number, and its `alt:` line's with it. */
  readonly line: number;
  readonly lines: readonly number[];
  readonly why: string;
}

const FILE = /(?:[:·"`]\s*|^\s*|\s)([^\s:·"`]+\.(?:png|jpe?g|gif|svg))\b/iu;
const PICTURE = /^\s*(?:[-•*]\s+)?(?:picture|image|logo)\b/iu;
const BOX = /\bx -?[\d.]+ y -?[\d.]+ w [\d.]+ h [\d.]+/u;
const ALT = /^\s*alt:\s*(\S.*)$/u;

const isPicture = (l: string): boolean =>
  !l.includes("slides/") && (PICTURE.test(l) || (FILE.test(l) && !/^[a-z ]+:/iu.test(l)));

/** The first changed line that is a picture; `master`: master.md as the folder laid it out, whose example it fills. */
export function pictureTyped(
  lines: readonly string[],
  changed: (l: string) => boolean,
  master: string,
): PictureTyped | null {
  const i = lines.findIndex((l) => changed(l) && isPicture(l));
  const typed = lines[i];
  if (typed === undefined) return null;
  const [form = "", box = ""] = [exampleIn(master), BOX.exec(exampleIn(master))?.[0]];
  const file = FILE.exec(typed)?.[1];
  const line = form
    .replace(box, BOX.exec(typed)?.[0] ?? box)
    .replace(/: \S+$/u, (was) => (file === undefined ? was : `: ${file}`));
  const alt = ALT.exec(lines[i + 1] ?? "")?.[1];
  const under = alt === undefined ? "its `alt:` under it" : `\`  alt: ${alt.trim()}\` under it`;
  return {
    line: i + 1,
    lines: alt === undefined ? [i + 1] : [i + 1, i + 2],
    why: `a picture on every slide is a line of ${MASTER_MD}, above its first \`##\`: write \`${line}\` there, with ${under}; one for a single slide goes in that slide's file`,
  };
}
