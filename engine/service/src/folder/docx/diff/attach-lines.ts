// A ↳ line read for what it names, whatever form the agent turned it to or whose words name its author (attach.ts).

/** A ↳ line as it was before the agent turned it: "accept …" and "reject …" read as "pending …", "resolved" as "comment". */
export const identity = (raw: string): string =>
  raw
    .replace(/^(accept|reject) /u, "pending ")
    .replace(/^your (accept|reject) /u, "your pending ")
    .replace(/^resolved #/u, "comment #");

/**
 * A pending change's ↳ line with no word of whose it is: "your pending deletion" and "pending deletion by Ann Lee" are
 * one change seen by two authors, as a folder opened without --author and saved with it sees it.
 */
export const authorless = (raw: string): string =>
  identity(raw)
    .replace(/^your pending /u, "pending ")
    .replace(/^pending ([^,:]+?) by [^,]*, /u, "pending $1, ");

/** The agent left a base ↳ line as it was, or as a pending line that names the change's author another way. */
export const untouched = (now: string, base: string): boolean =>
  now === base || (/^(your )?pending /u.test(now) && authorless(now) === authorless(base));
