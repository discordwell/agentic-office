// A workbook as it is now against the workbook as it was: what the engine's check finds in the two files, the faults a
// save looks for in what it wrote, looked for in what changed, and what the change left untrue in words.
import { faintFindings, unreadXml, type BookRead } from "@agentic-office/service/ao/check";
import { xmlSize } from "@agentic-office/service/core";
import type { StaleWorked } from "@agentic-office/service/core/calc";
import { BOOK_RULES, bookParts as partsOf, type Finder, numberedAs, once, readBook, sinceCopied, unread, workedOut as worksOut } from "@agentic-office/service/ao/found";
import { aoPorts, type Ports } from "../ports.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { lostInReading } from "./book-lost-in-reading.ts";
import { longNumbers } from "./book-long-numbers.ts";
import { otherKind } from "./book-name-kind.ts";
import { typedTotals } from "./book-typed-totals.ts";
import { givenBooks } from "./given.ts";
import { foundBy, type BookLook, type Names, type Part } from "./parts.ts";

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

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<BookLook>[] = [...BOOK_RULES, lostInReading, typedTotals, longNumbers];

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
  const { parts: [gone, wrong, ...rest], isAsked } = partsOf<BookLook>({ now, was, bytes: { was: old, now: bytes }, joined, names, today: today(), worked, rules: FINDERS, look: (own) => ({ ...own, env, limit }), run: foundBy });
  return [
    async () => {
      if (!joined && isAsked()) ports().startCalc();
      return [...otherKind(was, now, names), ...((await gone()) ?? []), ...(await sinceCopied(was, now, async (from) => faintFindings(from?.model ?? null, now.model, () => givenBooks(env))))];
    },
    () => {
      // The finders look while the engine works. Of a large workbook they would take the time that it is given.
      if (!joined && isAsked() && [bytes, old].every((b) => b === null || (xmlSize(b) ?? 0) <= BESIDE)) void worked().catch(() => undefined);
      return wrong();
    },
    ...rest,
  ];
}
