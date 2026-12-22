// An arrow whose line names the pieces it joins by their words alone, `arrow from Check in right to Load: Yes`, given
// as the folder writes it, each name in quotes: where the words part in one place only, or in one place only into names
// that fit one piece of the slide each. A side alone, `arrow from right to left`, names no piece: such a line lost its
// anchors, and is left to be read as the arrow it stands for (typed-again.ts).
import { allPieces, parseSlide, type PieceNode } from "@agentic-office/service/ao/deck";
import { worded } from "./new-arrow.ts";

const LINE = /^(\{[a-z0-9]+\} )?(arrow|double arrow|line) from (?=.+ to )(.+?)(?= · |: |:?$)(.*)$/u;
const READ = /^(?:\{[a-z0-9]+\}|"[^"]*")(?: (?:top|bottom|left|right|\s)+)?$/u;
/** An end that lost its anchor and kept its side. */
const SIDE = /^(?:(?:top|bottom)(?: (?:left|right))?|left|right)$/iu;
const SIDED = /^(.+?) ((?:top|bottom)(?: (?:left|right))?|left|right)$/iu;

type Known = Parameters<typeof parseSlide>[1];

/** An end as the folder writes it, and whether one piece alone fits its name. */
function endOf(typed: string, pieces: readonly PieceNode[]): { readonly end: string; readonly fits: boolean } {
  if (READ.test(typed)) return { end: typed, fits: true };
  if (allPieces(pieces).some((p) => p.anchor === typed)) return { end: `{${typed}}`, fits: true };
  const fits = (words: string): boolean => typeof worded(pieces, words) !== "string";
  const [, bare = "", side = ""] = SIDED.exec(typed) ?? [];
  if (SIDE.test(typed) && !fits(typed)) return { end: typed, fits: false };
  return !fits(typed) && bare !== "" && fits(bare)
    ? { end: `"${bare}" ${side.toLowerCase()}`, fits: true }
    : { end: `"${typed}"`, fits: fits(typed) };
}

/** A slide file's text with the names of its arrows' ends in quotes. */
export function arrowsNamed(text: string, known: Known): string {
  let pieces: readonly PieceNode[] | null = null;
  return text
    .split("\n")
    .map((l) => {
      const [, anchor = "", kind = "", ends = "", rest = ""] = LINE.exec(l) ?? [];
      // A colon or a dot inside quotes ends no name: such a line has its names in quotes already.
      if (ends === "" || ends.split("\"").length % 2 === 0) return l;
      const parts = ends.split(" to ");
      const on = (pieces ??= parseSlide(text, known).pieces);
      const ways = parts.slice(1).map((_, k) => [parts.slice(0, k + 1), parts.slice(k + 1)].map((x) => endOf(x.join(" to ").trim(), on)));
      const fit = ways.length === 1 ? ways : ways.filter((w) => w.every((e) => e.fits));
      const [one] = fit;
      return fit.length !== 1 || one === undefined ? l : `${anchor}${kind} from ${one.map((e) => e.end).join(" to ")}${rest}`;
    })
    .join("\n");
}
