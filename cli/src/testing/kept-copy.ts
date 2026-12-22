// A copy of a document as it was when a session's request came, where the plugin's second form keeps it (check/copy-of.ts).
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";

const SESSION = "orchard";

/** What a command's environment holds once `bytes` are kept as `file` was, in the file's own folder. */
export function keptCopy(file: string, bytes: Uint8Array): NodeJS.ProcessEnv {
  const data = join(dirname(file), "data");
  const copies = join(data, "copies", SESSION);
  const at = join(copies, "was", file);
  mkdirSync(dirname(at), { recursive: true });
  writeFileSync(join(copies, "at"), "");
  writeFileSync(at, bytes);
  return { AO_DATA: data, CLAUDE_CODE_SESSION_ID: SESSION };
}
