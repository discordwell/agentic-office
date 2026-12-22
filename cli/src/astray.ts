// A file written where a Word file's text stands in the folder that the folder does not have, which no save reads: the
// body.md an agent writes again once the text is in body/, or a new file of its own there. A save that passes over one
// says so, with the files that hold the text, or the words in it are lost with the folder.
import { inFolderOrder } from "@agentic-office/service/folder";
import { pathsOf, readLayout } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { isBody, listed } from "./layout.ts";

/** A save's answer, not done while such a file stands in the folder, with a line that names it under its first. */
export function withAstray<S extends { readonly exit: number; readonly text: string }>(file: string, s: S): S {
  const p = pathsOf(file);
  const laid = readLayout(p)?.paths ?? [];
  if (s.exit === 2 || laid.length === 0) return s;
  const astray = filesUnder(p.folder)
    .filter((f) => isBody(f) && f.endsWith(".md") && !laid.includes(f))
    .sort(inFolderOrder);
  if (astray.length === 0) return s;
  const line = `Not read: ${listed(astray)}, as the folder has the text in ${listed(laid)}; what you wrote there is not in ${p.name}. Write it in the files that hold the text, delete ${listed(astray)}, and save again.`;
  return { ...s, exit: Math.max(s.exit, 1), text: s.text.replace(/$/mu, () => `\n${line}`) };
}
