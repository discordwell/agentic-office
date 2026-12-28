import { matchText } from "@agentic-office/contracts/marks";
import { giveWay } from "@agentic-office/contracts/turns";
import { factsOf, openedFile } from "./file.ts";
import type { Laid, Layout } from "./layout.ts";
import { chartsOn } from "./objects/charts.ts";
import { picturesOn } from "./objects/pictures.ts";
import { styleOn } from "./objects/styles.ts";
import { linesOf } from "./session.ts";
import type { ReadOptions, Refused, WordLine, WordReading } from "./types.ts";

/** Lines of the caller's own: what is held of the file stays as it is, whatever is done with them. */
function given(layout: Layout, shown: readonly Laid[]): WordLine[] {
  const [pictures, charts, styles] = [picturesOn(layout), chartsOn(layout), styleOn(layout)];
  return shown.map((l) => {
    const { line, para, part, partName, at, text, numberNow, pending, comments, fields } = l;
    return {
      line,
      para,
      part,
      partName,
      at,
      text,
      ...(numberNow === undefined ? {} : { numberNow }),
      style: styles.get(l) ?? null,
      pending: [...Map.groupBy(pending, (p) => p.id).values()].flatMap((all) => {
        // What one decision decides on a line is one change of it, as the mark and the words of a new note.
        const [first] = all;
        return first === undefined ? [] : [{ ...first, text: all.map((p) => p.text).join("") }];
      }),
      comments: comments.map((c) => ({ ...c, answers: c.answers.map((a) => ({ ...a })) })),
      fields: fields.map((f) => (f.choices === undefined ? { ...f } : { ...f, choices: [...f.choices] })),
      pictures: (pictures.get(l) ?? []).map((p) => ({ ...p.picture })),
      charts: (charts.get(l) ?? []).map((c) => structuredClone(c.chart)),
    };
  });
}

/** A Word file's lines, in the order its folder has them, and its facts. */
export async function readWord(file: Uint8Array, { part, find }: ReadOptions = {}): Promise<WordReading | Refused> {
  const opened = await openedFile(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const layout = await linesOf(opened.file);
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean =>
    sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const lines = layout.lines.filter((l) => (part === undefined || l.part === part) && holds(l.text));
  await giveWay();
  const shown = given(layout, lines);
  await giveWay();
  return { ok: true, format: "word", lines: shown, facts: factsOf(layout) };
}
