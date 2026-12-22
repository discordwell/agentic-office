// The dates each closed file of a session gives, kept beside the session's record in ao's folder: a date the agent
// brings from the request is in none of them, so each save that writes one would unpack them all again. A file that
// changed since is read again; a record that does not read or cannot be written costs that reading and nothing else.
import { statSync } from "node:fs";
import { z } from "zod";
import { readJson, writeJson } from "@agentic-office/host/state";
import { dateTexts } from "./dates-said.ts";
import { besideRecord } from "./sessions.ts";

const KeptSchema = z.record(z.string(), z.strictObject({ stamp: z.string(), dates: z.array(z.string()) }));
type Kept = z.infer<typeof KeptSchema>;

/** The files' dates as the session `id` has read them. */
export interface KeptDates {
  /** The dates of `file`'s texts as the author `self` is given them, which `read` reads where they are not known. */
  readonly of: (file: string, self: string | null, read: () => readonly string[]) => readonly string[];
  /** Writes what was read anew. */
  readonly keep: () => void;
}

function known(path: () => string): Kept {
  try {
    return readJson(path(), KeptSchema) ?? {};
  } catch {
    return {};
  }
}

export function keptDates(id: string, env: NodeJS.ProcessEnv): KeptDates {
  // None of ao's folders can be written: found out at each use, and passed by.
  const path = (): string => besideRecord(id, "dates.json", env);
  const kept = known(path);
  let anew = false;
  return {
    of: (file, self, read) => {
      const { size, mtimeMs } = statSync(file);
      const stamp = `${size} ${mtimeMs} ${self ?? ""}`;
      const had = kept[file];
      if (had?.stamp === stamp) return had.dates;
      const dates = dateTexts(read());
      kept[file] = { stamp, dates };
      anew = true;
      return dates;
    },
    keep: () => {
      if (!anew) return;
      try {
        writeJson(path(), kept);
      } catch {
        // The next save reads them again.
      }
    },
  };
}
