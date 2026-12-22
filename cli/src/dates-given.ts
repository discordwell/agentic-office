// The texts that give the dates a Word save may write, as dates-said.ts reads them: the folder the save read, less
// ao's guide and the day each ↳ line stamps on a change of the session's own, which is the session's clock; each
// comment's and pending change's date, which Word shows beside it, but one the session's author made since the file
// was first read, whose date is that clock's; and what the other files of the command's Claude Code session
// give (sessions.ts): a Word file's words and comments' dates read from the file, open or closed, and another file's
// folder while it is open. ao keeps no record of a file the session did not open, save or undo.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { wordGiven } from "@agentic-office/service/ao";
import { pathsOf } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { sessionFiles, sessionId } from "./sessions.ts";

/**
 * "↳ your pending insertion, 2027-01-20": the stamp of a change of the session's own, as pendingLine writes it, its
 * decision word turned or not.
 */
const OWN_STAMP = /(↳ your (?:pending|accept|reject) [^,:\n]+), (?:\d{4}-\d{2}-\d{2}|no date)/gu;
/** A folder file's text without those stamps, which are the session's clock and no words of the agent's or the file's. */
export const unstamped = (text: string): string => text.replace(OWN_STAMP, "$1");
/** ao's guide, whose example dates no file gives. */
const GUIDE = "README.md";

/** What another file of the session gives; nothing where ao cannot read it. */
function besideGiven(file: string, self: string): string[] {
  try {
    if (/\.docx$/iu.test(file))
      return existsSync(file) ? wordGiven(new Uint8Array(readFileSync(file)), self) : [];
    const folder = pathsOf(file).folder;
    return filesUnder(folder)
      .filter((path) => path.endsWith(".md") && path !== GUIDE)
      .map((path) => readFileSync(join(folder, path), "utf8"));
  } catch {
    return [];
  }
}

/**
 * `file`: the Word file saved, absolute; `was`: its bytes before the save; `seed`: as the session first laid it out
 * (null once ao no longer keeps it), so a date an earlier save took out is still the file's, and a pending change of
 * the author the session writes as that the file held before it gives its date; `base`: its folder as the save read
 * it; `self`: the author the session writes as.
 */
export function givenTexts(
  file: string,
  was: Uint8Array | null,
  seed: Uint8Array | null,
  base: ReadonlyMap<string, string>,
  self: string,
  env: NodeJS.ProcessEnv,
): string[] {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  const beside = id === null ? [] : sessionFiles(id, env).filter((f) => f !== file);
  return [
    ...[...base].flatMap(([path, text]) => (path === GUIDE ? [] : [unstamped(text)])),
    ...(was === null ? [] : wordGiven(was, self)),
    ...(seed === null ? [] : wordGiven(seed, null)),
    ...beside.flatMap((f) => besideGiven(f, self)),
  ];
}
