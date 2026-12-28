// A Word file as it is now against the file as it was: what the engine's check finds in the two files, and what their
// pages show drawn.
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import type { FileNames } from "@agentic-office/service/ao";
import { barePages, bothTicked, boundBehind, closedGaps, daysTurnedIn, fromWeb, halfTurned, headAgain, leftNumbers, letterForPounds, numbersApart, oddItems, partedFrom, putTwice, typedBullets, unevenRows, untitled, wordAlone, wordChange, wordUntrue, wordUntrueAlone } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import { type Finder, notSummed, offTotalsInWord, once, unopenedWord, WORD_RULES } from "@agentic-office/service/ao/found";
import { foundBy, isWhole, type Part, type WordLook } from "./parts.ts";
import type { Limit } from "../limit.ts";
import { calledClean } from "./word-called-clean.ts";
import { cutRowFindings } from "./word-cut-rows.ts";
import { wordPages } from "./word-laid.ts";

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<WordLook>[] = [...WORD_RULES, cutRowFindings];

/** The parts of a Word file's check. `old`: the file as it was, null where none is known. */
export function wordParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false, names?: FileNames): Part[] {
  const now = openPackage(bytes, DEFAULT_LIMITS);
  if (!now.ok) return [() => [unopenedWord(now.refusal)], () => [], () => [], () => []];
  const pages = once(() => wordPages(old, bytes, env, limit));
  const was = old === null ? null : openPackage(old, DEFAULT_LIMITS);
  const before = was?.ok === true ? was.doc : null;
  const others: Part = () => {
    // The program that draws them takes seconds, in which the finders look.
    if (isWhole(env)) void pages().catch(() => undefined);
    return foundBy(FINDERS, { was: before, now: now.doc, bytes: { was: old, now: bytes }, env, limit });
  };
  if (before === null) return [() => wordAlone(now.doc), others, () => wordUntrueAlone(now.doc, today(), names), pages];
  return [() => [...calledClean(bytes, names), ...wordChange(before, now.doc, joined, names)], others, () => wordUntrue(before, now.doc, today(), names).filter(notSummed(offTotalsInWord({ was: before, now: now.doc }))), pages];
}
