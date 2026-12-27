// A sentence of a form that went with its prompt: the cell said "I declare that the hall was locked on [date]:", and a
// script that filled the form in put the day in place of the whole of it. The form then holds a bare day where a person
// signs under what was declared.
import { rowsNow, sheetsNow, colsNow, type Finding } from "@agentic-office/service/ao/check";
import { promptsIn } from "@agentic-office/service/ao/stale";
import { shownText } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellsOn } from "./book-places.ts";
import { once, type BookLook } from "./parts.ts";

/** Words beside a prompt from which on they say something of their own; fewer are its label. */
const SENTENCE = 6;
/** The share of those words from which on a cell says the sentence, in the same words or in others; and a cell elsewhere, which may say another. */
const SAID = { here: 0.3, elsewhere: 0.6 };
/** What stands in place of a prompt is no longer than this many words. */
const VALUE = 6;
/** What tells a person how to fill the cell in goes with its prompt. */
const HINT = /\b(?:insert|enter|type|fill|write|add|select|choose|complete|e\.g|example|please|delete|replace)\b|\?/iu;

const wordsOf = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
const typed = (c: CellModel): string => (c.formula === null && c.input.kind === "text" ? c.input.s : "");

const sayIn = (c: CellModel): string => c.formula?.stored ?? typed(c);

/** The words beside a cell's prompts, null where they are a label or tell a person what to write. */
function sentenceOf(text: string): readonly string[] | null {
  const prompts = promptsIn(text);
  const own = prompts.reduce((t, p) => t.replace(p, " "), text);
  const words = wordsOf(own);
  return prompts.length === 0 || words.length < SENTENCE || HINT.test(own) ? null : words;
}

/** The share of `words` that a text holds. */
const shareIn = (words: readonly string[], text: string): number => {
  const has = new Set(wordsOf(text));
  return words.filter((w) => has.has(w)).length / words.length;
};

/** Where an old row or column stands now, for one whose words are gone: between the two beside it that are still there, null where something was put in or taken out there. */
function placeNow(n: number, now: ReadonlyMap<number, number>): number | null {
  const own = now.get(n);
  if (own !== undefined) return own;
  const old = [...now.keys()];
  const near = [Math.max(...old.filter((k) => k < n)), Math.min(...old.filter((k) => k > n))];
  const shifts = new Set(near.flatMap((k) => { const to = now.get(k); return to === undefined ? [] : [to - k]; }));
  const [shift = 0] = shifts;
  return shifts.size > 1 ? null : n + shift;
}

const textsOf = (model: WorkbookModel): string[] => model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r)).map(sayIn));

function lostOn(old: SheetModel, sheet: SheetModel, model: WorkbookModel, written: () => readonly string[]): { readonly cell: CellModel; readonly text: string }[] {
  const asked = old.cells.rowNumbers().flatMap((r) => old.cells.row(r)).flatMap((c) => {
    const words = sentenceOf(typed(c));
    return words === null ? [] : [{ at: c.at, text: typed(c), words }];
  });
  if (asked.length === 0) return [];
  const rows = rowsNow(old, sheet);
  const cols = colsNow(old, sheet, rows);
  return asked.flatMap(({ at, text, words }) => {
    const [row, col] = [placeNow(at.row, rows.now), placeNow(at.col, cols.now)];
    const cell = row === null || col === null ? undefined : sheet.cells.get(row, col);
    if (cell === undefined || shareIn(words, sayIn(cell)) > SAID.here || written().some((t) => shareIn(words, t) > SAID.elsewhere)) return [];
    const said = wordsOf(shownText(cell, model).shown).length;
    return said === 0 || said > VALUE ? [] : [{ cell, text }];
  });
}

export function lostSentences({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  // One that stood there before is a sentence of its own, however like it reads.
  const written = once(() => { const stood = new Set(textsOf(was.model)); return textsOf(now.model).filter((t) => !stood.has(t)); });
  // A list's entry with a name in brackets, "Tar, 5 l [Black Swan]", stands in another row once the list was sorted anew.
  const stands = once(() => new Set(textsOf(now.model)));
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    lostOn(old, sheet, now.model, written).filter(({ text }) => !stands().has(text)).map(
      ({ cell, text }): Finding => ({
        key: `sentence ${text}`,
        at: cellsOn(sheet.name, [cell.at]),
        seen: `it said "${text}" and says only "${shownText(cell, now.model).shown}" now`,
        fix: "Put the sentence back with that in place of its prompt, unless the request asks for the sentence to go",
        rank: 1,
      }),
    ),
  );
}
