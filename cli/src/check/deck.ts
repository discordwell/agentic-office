// A deck as it is now against the deck as it was: what the engine's check finds in the two files, what its slides show
// that they did not (deck-laid.ts), and what the change left untrue in words.
import { pairedPlaces, untrueIn } from "@agentic-office/service/ao";
import { asFinding, cut, deckAlone, deckChange, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { DeckUnreadable } from "../deck/engine.ts";
import { deckPlacesOf } from "../deck/left-untrue.ts";
import { today } from "../left-untrue.ts";
import { deckLaid, type DeckLaid } from "./deck-laid.ts";
import { deckSaid, type Named } from "./deck-said.ts";
import { unopened } from "./say.ts";

/** The deck, or why it does not read. */
function readOf(bytes: Uint8Array): DeckRead | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return opened.refusal.detail;
  const read = readDeck(opened.doc);
  return read.ok ? { doc: opened.doc, deck: read.model } : read.refusal.detail;
}

/** Slides as a person counts them, for the folder's files that a text names by their lines. */
const bySlide = (text: string): string => text.replace(/slides\/0*(\d+)-\w+\.md(?: lines? \d+)?/gu, "slide $1").replace(/deck\.md(?: lines? \d+)?/gu, "the deck");

const leftUntrue = ({ was, now }: DeckLaid): Finding[] => {
  if (was === null) return [];
  const before = deckPlacesOf(was);
  return untrueIn({ before, after: pairedPlaces(before, deckPlacesOf(now)) }, () => [], today())
    .map(asFinding)
    .map((f) => ({ ...f, at: bySlide(f.at), seen: bySlide(f.seen), fix: bySlide(f.fix) }));
};

/** Each piece by its anchor as a person would point to it: its kind, and its words where it has any. */
function namedIn({ files }: DeckLaid["now"]): Named {
  const lines = Object.values(files).flatMap((text) => text.split("\n"));
  return (anchor) => {
    const line = lines.find((l) => l.trimStart().startsWith(`{${anchor}} `)) ?? "";
    const [, kind = "piece", words = ""] = /^\s*\{\w+\} ([^·:"]+?)(?: "[^"]*")?(?: ·[^:]*)?(?:: (.*))?$/u.exec(line) ?? [];
    const plain = words.replace(/\{\w+\}|[|•*]|⟦[^⟧]*⟧/gu, "").trim();
    return `the ${/^arrow\b/u.test(kind) ? "arrow" : kind}${plain === "" ? "" : ` "${cut(plain)}"`}`;
  };
}

/** `old`: the deck as it was, null where none is known. */
export async function deckFound(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv): Promise<Finding[]> {
  const now = readOf(bytes);
  if (typeof now === "string") return [unopened("PowerPoint", now)];
  const read = old === null ? null : readOf(old);
  const was = typeof read === "string" ? null : read;
  const own = was === null ? deckAlone(now) : deckChange(was, now);
  try {
    const laid = await deckLaid(was === null ? null : old, bytes, env);
    return [...own, ...laid.faults.map((f) => deckSaid(f, namedIn(laid.now))), ...leftUntrue(laid)];
  } catch (error) {
    if (error instanceof DeckUnreadable) return [...own, unopened("PowerPoint", error.message)];
    throw error;
  }
}
