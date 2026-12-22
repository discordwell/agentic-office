// ao find by the file's kind: a deck (deck/find.ts) or a Word file (doc-find.ts).
import { basename } from "node:path";
import { brought } from "@agentic-office/host/door";
import { pathsOf } from "@agentic-office/host/state";
import { deckFind } from "./deck/find.ts";
import { docFind } from "./doc-find.ts";
import { shutFile } from "./shut-file.ts";
import type { Said } from "./verbs.ts";

export async function findWords(file: string, words: string): Promise<Said> {
  await brought([pathsOf(file).file]);
  const shut = shutFile(file);
  if (shut !== null) return { exit: 2, text: `ao find: ${basename(file)} ${shut}.` };
  if (/\.pptx$/iu.test(file)) return deckFind(file, words);
  if (/\.docx$/iu.test(file)) return docFind(file, words);
  return {
    exit: 2,
    text: `ao find: it searches a Word file (.docx) or a deck (.pptx), and ${file} is neither`,
  };
}
