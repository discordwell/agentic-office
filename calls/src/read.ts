import { matchText } from "@agentic-office/contracts/marks";
import { giveWay, inTurns } from "@agentic-office/contracts/turns";
import { wordLineAt } from "./check/word.ts";
import { factsOf, openedFile } from "./file.ts";
import { hintsIn, withHints } from "./hints.ts";
import type { Laid, Layout } from "./layout.ts";
import { chartsOn } from "./objects/charts.ts";
import { picturesOn } from "./objects/pictures.ts";
import { styleOn } from "./objects/styles.ts";
import { linesOf } from "./session.ts";
import { struckSteps, type Struck } from "./struck.ts";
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

/** The lines with those that wait to go, each at its place. `shown`: what is given of `lines`. */
function withStruck({ lines: all }: Layout, lines: readonly Laid[], shown: readonly WordLine[], { standing, lines: waiting }: Struck, isAsked: (l: Laid) => boolean): WordLine[] {
  const own = new Map(lines.map((l, k) => [l, shown[k]] as const));
  const behind = Map.groupBy(waiting, (s) => s.after);
  return [null, ...all].flatMap((l) => {
    const line = l === null ? undefined : own.get(l);
    const some = (behind.get(l) ?? []).filter((s) => isAsked(s.line));
    const gone = given(standing, some.map((s) => s.line)).map((x, k): WordLine => ({ ...x, line: some[k]?.name ?? x.line, struck: true, pending: (some[k]?.pending ?? []).map((p) => ({ ...p })) }));
    return line === undefined ? gone : [line, ...gone];
  });
}

/** A Word file's lines, in the order its folder has them, and its facts. */
export async function readWord(file: Uint8Array, { part, find, struck }: ReadOptions = {}): Promise<WordReading | Refused> {
  const opened = await openedFile(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const layout = await linesOf(opened.file);
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean =>
    sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const isAsked = (l: Laid): boolean => (part === undefined || l.part === part) && holds(l.text);
  const lines = layout.lines.filter(isAsked);
  await giveWay();
  const lineAt = wordLineAt(layout.doc, layout.lines);
  const shown = withHints(given(layout, lines), hintsIn(layout.doc), (h) => lineAt(h.part, h.at));
  await giveWay();
  const waiting = struck === true ? await inTurns(struckSteps(layout)) : null;
  return { ok: true, format: "word", lines: waiting === null ? shown : withStruck(layout, lines, shown, waiting, isAsked), facts: factsOf(layout) };
}
