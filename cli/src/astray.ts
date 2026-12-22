// A file of an agent's own in a folder that no save reads: in a Word file's the body.md it writes again once the text is
// in body/, or a comments.md; in a deck's a notes.md. A save that passes over one says so, with where its words go, or
// they are lost with the folder. A new file in body/ is read (own-files.ts).
import { inFolderOrder } from "@agentic-office/service/folder";
import { pathsOf, readLayout } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { isBody, listed } from "./layout.ts";
import { isScratch } from "./working.ts";

type Answer = { readonly exit: number; readonly text: string };

/** A save's answer, not done while such a file stands in the folder, with a line that names each under its first. */
export function withAstray<S extends Answer>(file: string, s: S): S {
  const p = pathsOf(file);
  const laid = readLayout(p)?.paths ?? [];
  if (laid.length === 0) return s;
  const astray = ownIn(file, (f) => !isBody(f) || laid.includes(f));
  const old = `Not read: ${listed(astray)}, as the folder has the text in ${listed(laid)}; what you wrote there is not in ${p.name}. Write it in the files that hold the text, delete ${listed(astray)}, and save again.`;
  const told = astray.length === 0 ? s : saidUnder(s, [old]);
  return withStrays(file, told, (f) => isBody(f) || OURS.has(f), goes);
}

/**
 * The same for a file of any folder that is none of its own, which `known` tells; `goes` says where the words of one
 * by its name go.
 */
export function withStrays<S extends Answer>(
  file: string,
  s: S,
  known: (path: string) => boolean,
  where: (path: string) => string,
): S {
  const { name } = pathsOf(file);
  const line = (f: string): string =>
    `Not read: ${f}, no file of this folder; what you wrote there is not in ${name}. ${where(f)}, then delete ${f} and save again; a file of your own goes beside the folder.`;
  return saidUnder(s, ownIn(file, known).map(line));
}

/** The .md files in a folder that `known` does not name, its scratch apart. */
const ownIn = (file: string, known: (path: string) => boolean): string[] =>
  filesUnder(pathsOf(file).folder)
    .filter((f) => f.endsWith(".md") && !isScratch(f) && !known(f))
    .sort(inFolderOrder);

const saidUnder = <S extends Answer>(s: S, lines: readonly string[]): S =>
  lines.length === 0 || s.exit === 2
    ? s
    : { ...s, exit: Math.max(s.exit, 1), text: s.text.replace(/$/mu, () => `\n${lines.join("\n")}`) };

/** A Word folder's files beside its text. */
const OURS: ReadonlySet<string> = new Set(["README.md", "styles.md", "notes.md", "header-footer.md"]);

/** Where the words of a file a Word folder does not have go, by its name. */
function goes(file: string): string {
  if (/comment/iu.test(file)) return 'Write a comment under the line it is on, `↳ comment on "the words": your comment`';
  if (/header|footer/iu.test(file)) return "Write a header or footer in header-footer.md";
  if (/note/iu.test(file)) return "Write a note in notes.md, `[^1]: its words`, with [^1] after the words it is on";
  return "Write the document's words in its text";
}
