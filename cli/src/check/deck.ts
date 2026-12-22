// A deck as it is now against the deck as it was: what the engine's check finds in the two files, what its slides show
// that they did not (deck-laid.ts), and what the change left untrue in words.
import { pairedPlaces, untrueIn } from "@agentic-office/service/ao";
import { untrueFindings, cut, deckAlone, deckChange, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { isAnother } from "../deck/another-deck.ts";
import { deckSaid } from "../deck/deck-said.ts";
import { DeckUnreadable } from "../deck/engine.ts";
import { deckPlacesOf } from "../deck/left-untrue.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { deckCharts } from "./deck-charts.ts";
import { deckLaid, type DeckLaid } from "./deck-laid.ts";
import { hanging } from "./deck-hanging.ts";
import { narrowLayouts } from "./deck-narrow-layouts.ts";
import { outOfSections } from "./deck-out-of-sections.ts";
import { deckSaid as faultSaid, type Named } from "./deck-said.ts";
import { smallWords } from "./deck-small-words.ts";
import { standIns } from "./deck-stand-ins.ts";
import { tableHeads } from "./deck-table-heads.ts";
import { tableTurns } from "./deck-table-turns.ts";
import { twoMarks } from "./deck-two-marks.ts";
import { unseenWords } from "./deck-unseen.ts";
import { wordsBeside } from "./deck-words-beside.ts";
import { wordsCrossed } from "./deck-words-crossed.ts";
import { foundBy, once, type DeckLook, type Finder, type Part } from "./parts.ts";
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
  return untrueFindings(untrueIn({ before, after: pairedPlaces(before, deckPlacesOf(now)) }, () => [], today())).map((f) => ({ ...f, at: bySlide(f.at), seen: bySlide(f.seen), fix: bySlide(f.fix) }));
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

/** What a change left unlike the old deck's own; of a deck written over a copy of one about something else, nothing is. */
const OF_THE_OLD = /^(?:gone|look lost|unlike|unlike others|unjoined) /u;

function ownNow(old: Uint8Array, bytes: Uint8Array, found: readonly Finding[]): Finding[] {
  const own = found.filter((f) => !OF_THE_OLD.test(f.key));
  if (own.length === found.length) return own;
  const [was, now] = [deckSaid(old), deckSaid(bytes)];
  return was !== null && now !== null && isAnother(was, now) ? own : [...found];
}

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<DeckLook>[] = [unseenWords, wordsCrossed, wordsBeside, narrowLayouts, twoMarks, hanging, deckCharts, smallWords, tableHeads, tableTurns, standIns, outOfSections];

/** The parts of a deck's check. `old`: the deck as it was, null where none is known. */
export function deckParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false): Part[] {
  const now = readOf(bytes);
  if (typeof now === "string") return [() => [unopened("PowerPoint", now)], () => [], () => [], () => []];
  const read = old === null ? null : readOf(old);
  const was = typeof read === "string" ? null : read;
  const laid = once(async () => {
    try {
      return await deckLaid(was === null ? null : old, bytes, env);
    } catch (error) {
      if (error instanceof DeckUnreadable) return error;
      throw error;
    }
  });
  return [
    () => (was === null || old === null ? deckAlone(now) : ownNow(old, bytes, deckChange(was, now, joined))),
    () =>
      foundBy(FINDERS, {
        ...{ was, now, bytes: { was: old, now: bytes }, env, limit },
        laid: async () => {
          const shown = await laid();
          return shown instanceof DeckUnreadable ? null : shown;
        },
      }),
    async () => {
      const shown = await laid();
      return shown instanceof DeckUnreadable ? [unopened("PowerPoint", shown.message)] : shown.faults.map((f) => faultSaid(f, namedIn(shown.now)));
    },
    async () => {
      const shown = await laid();
      return shown instanceof DeckUnreadable ? [] : leftUntrue(shown);
    },
  ];
}
