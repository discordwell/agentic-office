// A new line's own look in a receipt: where its [ ] asked for one, the look words of the line the save left, for the
// look its style's lines share, which the line began with, is not the one it ends with.
import type { FolderChange } from "@agentic-office/contracts/folder";
import { isFaceWord, isLangWord, isParaLookWord } from "@agentic-office/contracts/marks";
import { spacingWord } from "../docx/diff/styles.ts";
import { readContent } from "../docx/parse/index.ts";

type Inserted = Extract<FolderChange, { c: "inserted" }>;

/** Whether the save set a look on the whole of new block `i`, more than its language. */
function setsLook(c: Inserted, i: number): boolean {
  return (c.formats ?? []).some(
    (o) =>
      ("anchor" in o ? o.anchor : null) === `@${i}` &&
      (o.op === "set_paragraph" ||
        (o.op === "format_runs" &&
          (o.expect === undefined || o.expect === c.blocks[i]?.text) &&
          [o.font, o.fonts, o.size, o.color].some((v) => v !== undefined))),
  );
}

const isLook = (w: string): boolean =>
  (isParaLookWord(w) || isFaceWord(w) || spacingWord(w, {})) && !isLangWord(w);

/**
 * The look words in the [ ] of `line`, block `i` of an insert as the folder shows it after the save, less its style and
 * its language; null where the line asked for no look or the folder shows it on no line of its own.
 */
export function ownLook(c: Inserted, i: number, line: string | null): readonly string[] | null {
  if (line === null || !setsLook(c, i)) return null;
  const { content } = readContent(line, true);
  return content?.k === "block" ? content.meta.filter(isLook) : null;
}
