import { matchText } from "@agentic-office/contracts/marks";
import { factsOf, openedFile } from "./file.ts";
import { layoutOf, type Laid, type Layout } from "./layout.ts";
import { chartsOn } from "./objects/charts.ts";
import { picturesOn } from "./objects/pictures.ts";
import { openSession, READING } from "./session.ts";
import type { Line, Reading, ReadOptions, Refused } from "./types.ts";

function linesOf(layout: Layout, shown: readonly Laid[]): Line[] {
  const [pictures, charts] = [picturesOn(layout), chartsOn(layout)];
  return shown.map((l) => {
    const { line, para, part, text, pending } = l;
    return { line, para, part, text, pending, pictures: (pictures.get(l) ?? []).map((p) => p.picture), charts: (charts.get(l) ?? []).map((c) => c.chart) };
  });
}

/** A Word file's lines, in the order its folder has them, and its facts. */
export async function read(file: Uint8Array, { part, find }: ReadOptions = {}): Promise<Reading | Refused> {
  const opened = openedFile(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const s = await openSession(file, READING);
  const layout = layoutOf(s, opened.doc, await s.anchors());
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean =>
    sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const lines = layout.lines.filter((l) => (part === undefined || l.part === part) && holds(l.text));
  return { ok: true, lines: linesOf(layout, lines), facts: factsOf(layout) };
}
