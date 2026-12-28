// A new table takes the look of the deck's tables, their table style with it, whatever style its line names: a save
// whose line names another says which the table has. A line copied from the folder names the deck's own, and is quiet.
import { matchText } from "@agentic-office/contracts/marks";
import { allPieces, parseSlide, type PieceNode } from "@agentic-office/service/ao/deck";
import type { Noted } from "@agentic-office/deck/change";
import { knownOf, type DeckBase, type Layout } from "@agentic-office/deck/folder";
import { STYLE } from "@agentic-office/deck/new-table";
import { formLine } from "@agentic-office/deck/placeholder-form";

const tablesOf = (text: string, base: DeckBase): PieceNode[] =>
  allPieces(parseSlide(text, knownOf(base), base.layouts).pieces).filter((p) => p.rows.length > 0);

const styleOf = (p: PieceNode): string | undefined =>
  [...p.facts, ...(formLine(p)?.facts ?? [])].find((f) => STYLE.test(f));

/** A table's words, cell by cell: what a typed table and the one made of it share. */
const wordsOf = (p: PieceNode): string => JSON.stringify(p.rows.map((r) => r.cells.map((c) => matchText(c.text))));

/** The new tables whose lines name a table style they were not given. */
export function stylesNoted(base: DeckBase, mine: ReadonlyMap<string, string>, disk: Layout): Noted[] {
  const held = new Set(base.pieces);
  const isNew = (p: PieceNode): boolean => p.anchor === null || !held.has(p.anchor);
  const asked = [...mine].flatMap(([file, text]) =>
    file.startsWith("slides/") && text.includes("table style")
      ? tablesOf(text, base).flatMap((p) => {
          const style = isNew(p) ? styleOf(p) : undefined;
          return style === undefined ? [] : [{ file, line: p.line, style, words: wordsOf(p) }];
        })
      : [],
  );
  if (asked.length === 0) return [];
  const made = disk.base.slides.flatMap((s) => tablesOf(disk.files.get(s.file)?.text ?? "", disk.base).filter(isNew));
  return asked.flatMap(({ file, line, style, words }) => {
    const like = made.filter((p) => wordsOf(p) === words).map(styleOf);
    if (like.length === 0 || like.includes(style)) return [];
    const has = like[0] === undefined ? "" : `, \`${like[0]}\``;
    return [
      {
        at: { file, line },
        note: `\`${style}\`: a new table takes the look of the deck's tables${has}; its cells take colours of their own by row, as \`cell fills row 1 accent1\` and \`cell text row 1 RRGGBB\``,
      },
    ];
  });
}
