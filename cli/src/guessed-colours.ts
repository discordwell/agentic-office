// What a look says of the pictures whose colours LibreOffice guesses at: those in print colours (CMYK) with no colour
// profile in them to say which colours their inks are. Each program guesses in its own way, so the drawing is no word
// on how a reader sees them. Pictures that carry a profile are drawn by it (render/screen-colours.ts) and get no word.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Paths } from "@agentic-office/host/state";
import { DEFAULT_LIMITS, openPackage, packageParts, relationshipsOf } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { printedPart, printWords } from "@agentic-office/service/render";
import { and } from "@agentic-office/service/ao";
import { firstNamed } from "./said-once.ts";

const GUESS = "the colours drawn here are LibreOffice's guess, and another program can show others";
const BARE = printWords({ profile: false });

const bareIn = (doc: OpenDocument, part: string): boolean => printedPart(doc, part)?.profile === false;

/** The slides, of those numbered `among`, that draw such a picture, on them or on the layout or master under them. */
function slidesWith(doc: OpenDocument, among: readonly number[]): number[] {
  const read = readDeck(doc);
  if (!read.ok) return [];
  return among.filter((n) => {
    const s = read.model.slides[n - 1];
    return (
      s !== undefined &&
      [s.part, s.layout, s.master].some((part) =>
        relationshipsOf(doc, part).some((r) => r.part !== null && bareIn(doc, r.part)),
      )
    );
  });
}

/** The line, once a session for a file or a slide. `slides`: the numbers of a deck's slides that were drawn. */
export function guessedSaid(p: Paths, bytes: Uint8Array, env: NodeJS.ProcessEnv, slides?: readonly number[]): string[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) return [];
  const { doc } = opened;
  const count = packageParts(doc).filter(({ name }) => bareIn(doc, name)).length;
  if (count === 0) return [];
  if (slides === undefined)
    return firstNamed(p, "guessed-colours", ["file"], env).map(() =>
      count === 1
        ? `1 picture, named on its line, is in ${BARE}: ${GUESS}.`
        : `${count} pictures, named on their lines, are in ${BARE}: ${GUESS}.`,
    );
  const fresh = firstNamed(p, "guessed-colours", slidesWith(doc, slides).map(String), env);
  if (fresh.length === 0) return [];
  return [`${fresh.length === 1 ? "slide" : "slides"} ${and(fresh)}: a picture there is in ${BARE}: ${GUESS}.`];
}
