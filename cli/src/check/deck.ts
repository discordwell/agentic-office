// A deck as it is now against the deck as it was: what the engine's check finds in the two files, what its slides show
// that they did not (deck-laid.ts), and what the change left untrue in words.
import { toFillIn, type FileNames } from "@agentic-office/service/ao";
import { cut, deckAlone, deckChange, unreadXml, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { isAnother } from "../deck/another-deck.ts";
import { deckSaid } from "../deck/deck-said.ts";
import { DeckUnreadable } from "@agentic-office/deck/turn";
import { deckUntrue } from "@agentic-office/deck/found/untrue";
import { plainLine } from "../deck/plain-line.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { DECK_RULES, type Finder, once, readDeckOf, type StillFault, unread } from "@agentic-office/service/ao/found";
import { givenLike } from "./copy-of.ts";
import { isEmptyPlace, leftToFill } from "./deck-empty-places.ts";
import { deckLaid, type DeckLaid } from "./deck-laid.ts";
import { tableFoot } from "./deck-low-rows.ts";
import { besideDrawing } from "./deck-narrow-clone.ts";
import { deckSaid as faultSaid, type Named } from "./deck-said.ts";
import { LAID_RULES } from "@agentic-office/deck/found/rules";
import { slidesOf } from "@agentic-office/deck/found/drawn-slide";
import { bytesOf } from "./kinds.ts";
import { foundBy } from "./found-by.ts";
import type { DeckLook, Part } from "./parts.ts";

/** Each piece by its anchor as a person would point to it: its kind, and its words where it has any. */
function namedIn({ files }: DeckLaid["now"]): Named {
  const lines = Object.values(files).flatMap((text) => text.split("\n"));
  return (anchor) => {
    const line = lines.find((l) => l.trimStart().startsWith(`{${anchor}} `)) ?? "";
    const [, kind = "piece", name = "", words = ""] = /^\s*\{\w+\} ([^·:"]+?)(?: "([^"]*)")?(?: ·[^:]*)?(?:: (.*))?$/u.exec(line) ?? [];
    const plain = plainLine(words) || name;
    return `the ${/^arrow\b/u.test(kind) ? "arrow" : kind}${plain === "" ? "" : ` "${cut(plain)}"`}`;
  };
}

/** What a change left unlike the old deck's own; of a deck written over a copy of one about something else, nothing is. */
const OF_THE_OLD = /^(?:gone|look lost|whole look|unlike|unlike others|unjoined) /u;

function ownNow(old: Uint8Array, bytes: Uint8Array, found: readonly Finding[]): Finding[] {
  const own = found.filter((f) => !OF_THE_OLD.test(f.key));
  // A deck PowerPoint stops at may have two slides of one id, which ao's own reading takes none of.
  if (own.length === found.length || found.some((f) => f.rank === 0)) return [...found];
  const [was, now] = [deckSaid(old), deckSaid(bytes)];
  return was !== null && now !== null && isAnother(was, now) ? own : [...found];
}

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<DeckLook>[] = [...DECK_RULES, ...LAID_RULES];

/** The faults a laid-out deck shows, less the places that it leaves empty as the deck it was, or one that was given, does. */
function shownFaults(shown: DeckLaid, was: DeckRead | null, toFill: boolean, env: NodeJS.ProcessEnv): Finding[] {
  const given = givenLike("pptx", env).map((path) => () => {
    const read = readDeckOf(bytesOf(path));
    return typeof read === "string" ? null : read;
  });
  const isMeant = toFill ? isEmptyPlace : leftToFill(shown, [() => was, ...given]);
  const { drawn: { now }, now: { slides } } = shown;
  const isPoster = now !== null && slides.length === 1 && (now.deck.size.cy > now.deck.size.cx || now.deck.size.cx > HALL);
  const slideAt = now === null ? () => null : slidesOf(now, slides.map((s) => s.anchor));
  const slideOf = (f: StillFault) => slideAt(slides.find((s) => s.number === Number(/^slide (\d+)/u.exec(f.at)?.[1] ?? 0))?.anchor ?? "");
  return shown.faults.filter((f) => !isMeant(f)).flatMap((f) => {
    const said = besideDrawing(faultSaid(f, namedIn(shown.now)), f, slideOf(f), now?.deck);
    const fix = tableFoot(f, slideOf(f), said.fix);
    return fix === null ? [] : [{ ...said, fix: isPoster ? onOneSlide(fix) : fix }];
  });
}

const TO_ANOTHER = /(m)ove (?:its last (?:\d+ )?paragraphs?|part of (?:its words|them)) to another slide/iu;
/** A single slide on its end, or wider than this, 20 in, is a poster, which has no other slide to move words to. */
const HALL = 18_288_000;
const onOneSlide = (fix: string): string => fix.replace(TO_ANOTHER, (_, m: string) => `${m}ake room for them by moving what stands beside or under them`);

/** The parts of a deck's check. `old`: the deck as it was, null where none is known. */
export function deckParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false, names?: FileNames): Part[] {
  const opened = readDeckOf(bytes);
  const now = typeof opened === "string" ? opened : (unreadXml(opened.doc) ?? opened);
  if (typeof now === "string") return [() => [unread("PowerPoint", now)], () => [], () => [], () => []];
  const read = old === null ? null : readDeckOf(old);
  const was = typeof read === "string" ? null : read;
  const toFill = names !== undefined && toFillIn(names.now);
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
        ...{ was, now, bytes: { was: old, now: bytes }, env, limit, toFill },
        laid: async () => {
          const shown = await laid();
          return shown instanceof DeckUnreadable ? null : shown;
        },
      }),
    async () => {
      const shown = await laid();
      return shown instanceof DeckUnreadable ? [unread("PowerPoint", shown.message)] : shownFaults(shown, was, toFill, env);
    },
    async () => {
      const shown = await laid();
      return shown instanceof DeckUnreadable ? [] : deckUntrue({ laid: shown, read: { was, now }, today: today(), names });
    },
  ];
}
