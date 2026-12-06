// ao new on a deck: a new deck from the starter the typed tools' doc.create makes (one empty title slide on a master
// of nine layouts, 16:9), laid out as open lays out any deck. A deck in another deck's look is not built: --like
// takes a Word file.
import { existsSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { pptxStarter } from "@agentic-office/service/core";
import type { Said } from "../verbs.ts";
import { deckOpen } from "./verbs.ts";

export async function deckNew(
  file: string,
  like: string | null,
  author: string | null,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  if (like !== null)
    return {
      exit: 2,
      text: "ao: --like takes a Word file; a new deck starts from ao's own starter",
    };
  if (existsSync(file))
    return { exit: 2, text: `ao: ${file} is there: new makes a file that is not` };
  writeFileSync(file, pptxStarter(), { flag: "wx" });
  const opened = await deckOpen(file, author, false, env);
  return {
    exit: opened.exit,
    text: `Made ${basename(file)}, a new deck of one empty title slide on a master of nine layouts.\n${opened.text}`,
  };
}
