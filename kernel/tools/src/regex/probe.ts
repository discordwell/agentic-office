// The regex runner's worker module: the search's own loop with the search's flags, over every text.
import { serveWorker } from "../worker-host/index.ts";

export interface Probe {
  readonly pattern: string;
  readonly texts: readonly string[];
}

/** true: the pattern finished every text. false: it is not a valid pattern, which the search refuses itself. */
export function handle(input: Probe): boolean {
  let re: RegExp;
  try {
    re = new RegExp(input.pattern, "gu");
  } catch {
    return false;
  }
  for (const text of input.texts) {
    re.lastIndex = 0;
    for (let m = re.exec(text); m !== null; m = re.exec(text)) if (m[0] === "") re.lastIndex += 1;
  }
  return true;
}

await serveWorker({ handle });
