// A document joined from several is held against each of them: what any one of them lost in it is said under that one's
// name, or none where it is the document itself that others were put into, and of all else only what none of them bears
// out, as a fault that stood in one of them is no news.
import { crossedInJoin, type Finding } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { AS_IT_CAME } from "./copy-of.ts";

/** A document as it was, and what an answer calls it. */
export interface Old {
  readonly bytes: Uint8Array;
  readonly name: string;
  readonly said: string;
  /** Whether all that differs from it is known to be the work of ao's saves here. */
  readonly own?: true;
  /** Whether it is another document, which this one was made from. */
  readonly source?: true;
}

/** Findings against a document that this one was made from: a small part of it holds less, records no cut and may look
 *  otherwise, as it was meant to; and whether a new document records what is changed in it from now on is its own affair. */
export function againstSource(found: readonly Finding[]): readonly Finding[] {
  const isPart = found.some((f) => f.key === "most words gone");
  return found.filter(({ key, gone }) => !(isPart && /^(?:most words gone$|unrecorded |whole look )/u.test(key)) && gone?.every((t) => t.kind === "change tracking") !== true);
}

const isGone = (f: Finding): boolean => f.key.startsWith("gone ");

/** Where a finding stands that is the whole document. */
const WHOLE = /^the (?:file|text|workbook|deck)$/u;

const under = (name: string) => (f: Finding): Finding => ({ ...f, key: `${f.key} in ${name}`, at: WHOLE.test(f.at) ? name : `${name}, ${f.at}` });

/** What the checks of one document against `olds`, those it was joined from, find together: `each`, in their order; null where one came to no end. */
export function together(olds: readonly Old[], each: readonly (readonly Finding[] | null)[]): Finding[] | null {
  const found = each.flatMap((f) => (f === null ? [] : [f]));
  if (found.length < each.length) return null;
  const [first = [], ...rest] = found;
  const others = rest.map((fs) => new Set(fs.map((f) => f.key)));
  return [
    ...olds.flatMap(({ said }, k) => (found[k] ?? []).filter(isGone).map(said === AS_IT_CAME ? (f) => f : under(said))),
    ...first.filter((f) => !isGone(f) && others.every((keys) => keys.has(f.key))),
  ];
}

/** What of the Word files `olds` stands in the one they were joined into as another's. */
export function crossedOf(olds: readonly Old[], bytes: Uint8Array): readonly Finding[] {
  const opened = [bytes, ...olds.map((o) => o.bytes)].map((b) => openPackage(b, DEFAULT_LIMITS));
  const [now, ...docs] = opened.flatMap((o) => (o.ok ? [o.doc] : []));
  if (now === undefined || docs.length < olds.length) return [];
  return crossedInJoin(docs.map((doc, k) => ({ doc, name: olds[k]?.said === AS_IT_CAME ? "this file" : (olds[k]?.said ?? "") })), now);
}

/** What was found but for a list that goes on counting, where one crossed over: it goes on by the number it is named by. */
export function lessCrossed(found: readonly Finding[], crossed: readonly Finding[]): readonly Finding[] {
  return crossed.some((f) => f.key.startsWith("crossed lists ")) ? found.filter((f) => !f.key.startsWith("counting on ")) : found;
}
