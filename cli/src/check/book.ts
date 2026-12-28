// A workbook as it is now against the workbook as it was: what the engine's check finds in the two files, the faults a
// save looks for in what it wrote, looked for in what changed, and what the change left untrue in words.
import { unreadXml, type BookRead } from "@agentic-office/service/ao/check";
import { resolve } from "node:path";
import { xmlSize } from "@agentic-office/service/core";
import type { StaleWorked } from "@agentic-office/service/core/calc";
import { BOOK_RULES, bookParts as partsOf, numberedAs, once, readBook, unread, workedOut as worksOut } from "@agentic-office/service/ao/found";
import { aoPorts, type Ports } from "../ports.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { otherKind } from "./book-name-kind.ts";
import { givenHere, ownCopies } from "./copy-of.ts";
import { givenBooks } from "./given.ts";
import { givenLists } from "./given-lists.ts";
import { foundBy } from "./found-by.ts";
import type { BookLook, Names, Part } from "./parts.ts";

/** The share of the call's time left that each evaluation of a workbook may take. */
const SHARE = 3;
/** The most bytes of a workbook's XML that the finders look at in a second or so. */
const BESIDE = 1_500_000;

export const workedOut = async (now: BookRead, was: BookRead | null, env: NodeJS.ProcessEnv, limit: Limit, ports: Ports = aoPorts(env, null, limit)): Promise<StaleWorked> => {
  try {
    return await worksOut(now, was, ports.of("xlsx").calculator, Math.floor(limit.left() / SHARE));
  } finally {
    await ports.close();
  }
};

/** Whether this session made the file: it keeps copies of those that were there, and none of this one. */
function isMadeHere(file: string | null, env: NodeJS.ProcessEnv): boolean {
  if (file === null || ownCopies(env) === null) return false;
  const given = givenHere(env);
  return !given.has(file) && !given.has(resolve(file));
}

/** The parts of a workbook's check. `old`: the workbook as it was, null where none is known. */
export function bookParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false, names?: Names): Part[] {
  const opened = readBook(bytes);
  const own = typeof opened === "string" ? opened : (unreadXml(opened.doc) ?? opened);
  if (typeof own === "string") return [() => [unread("Excel", own)], () => [], () => [], () => [], () => []];
  const read = old === null ? null : readBook(old);
  const was = typeof read === "string" ? null : read;
  const now = was === null ? own : numberedAs(was, own);
  const ports = once(() => aoPorts(env, null, limit));
  const worked = once(() => workedOut(now, was, env, limit, ports()));
  const { parts: [gone, wrong, ...rest], isAsked } = partsOf<BookLook>({ now, was, bytes: { was: old, now: bytes }, joined, names, today: today(), worked, rules: BOOK_RULES, beside: { lists: once(() => givenLists(names?.file ?? null, env)), books: once(() => givenBooks(env)), isNew: () => isMadeHere(names?.file ?? null, env) }, look: (own) => ({ ...own, env, limit }), run: foundBy });
  return [
    async () => {
      if (!joined && isAsked()) ports().startCalc();
      return [...otherKind(was, now, names), ...((await gone()) ?? [])];
    },
    () => {
      // The finders look while the engine works. Of a large workbook they would take the time that it is given.
      if (!joined && isAsked() && [bytes, old].every((b) => b === null || (xmlSize(b) ?? 0) <= BESIDE)) void worked().catch(() => undefined);
      return wrong();
    },
    ...rest,
  ];
}
