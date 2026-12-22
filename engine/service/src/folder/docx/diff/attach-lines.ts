// A ↳ line read for what it names, whatever form the agent turned it to or whose words name its author (attach.ts).

/**
 * A ↳ line as it was before the agent turned it: "accept …", "reject …" and "comment …" (a change made its author's
 * comment) read as "pending …"; "resolved #", and "pending #" or "accept #" (a comment made a change), as "comment #".
 */
export const identity = (raw: string): string =>
  raw
    .replace(/^(resolved|pending|accept) #/u, "comment #")
    .replace(/^(accept|reject)(?=:? )/u, "pending")
    .replace(/^comment (?!#|on ")/u, "pending ")
    .replace(/^your (accept|reject)(?=:? )/u, "your pending");

/**
 * A pending change's ↳ line with no word of whose it is: "your pending deletion" and "pending deletion by Ann Lee" are
 * one change seen by two authors, as a folder opened without --author and saved with it sees it. The author runs to
 * the line's date, so a name with a comma in it, as Word's "Lee, Ann", is one name.
 */
export const authorless = (raw: string): string =>
  identity(raw)
    .replace(/^your pending(?=:? )/u, "pending")
    .replace(/^pending: all (\d+) changes by .+$/u, "pending: all $1 changes")
    .replace(/^pending ([^,:]+?) by .+?, (\d{4}-\d\d-\d\d|no date)(?=:|$)/u, "pending $1, $2");

/**
 * The agent left a base ↳ line as it was, or as a pending line that names the change's author another way; a comment
 * line turned to "pending #" is not left as it was.
 */
export const untouched = (now: string, base: string): boolean =>
  now === base || (/^(your )?pending:? (?!#)/u.test(now) && authorless(now) === authorless(base));
