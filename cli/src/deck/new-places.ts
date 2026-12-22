// A new slide's lines read as its layout's one open place for words though they name another, `text:` where the layout
// has a content placeholder alone, or none, a list typed at the left edge under the title: the engine's parser reads
// them so (ao/deck new-lines.ts), and the receipt says where their words went. A chart's values that read two ways, and
// were read by its categories (ao/deck chart-lists.ts), are said too.
import { allPieces, parseSlide } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

export function placesRead(base: DeckBase, files: ReadonlyMap<string, string>): Noted[] {
  return [...files].flatMap(([file, text]) => {
    if (!file.startsWith("slides/") || text === base.files[file]) return [];
    const { head, readAs } = parseSlide(text, knownOf(base), base.layouts);
    const layout = `the layout "${head?.layout ?? ""}"`;
    return readAs.map(({ line, typed, place }) => ({
      at: { file, line },
      note:
        typed === null
          ? `the lines typed at the left edge under the title are read as \`${place}:\`, the one open place for words of ${layout}`
          : `\`${typed}:\` is read as \`${place}:\`, the one open place for words of ${layout}`,
    }));
  });
}

export function chartsRead(base: DeckBase, files: ReadonlyMap<string, string>): Noted[] {
  return [...files].flatMap(([file, text]) => {
    if (!file.startsWith("slides/") || text === base.files[file]) return [];
    return allPieces(parseSlide(text, knownOf(base), base.layouts).pieces).flatMap((p) =>
      (p.chart?.series ?? []).flatMap((s) =>
        s.readAs === undefined ? [] : [{ at: { file, line: s.line }, note: `series "${s.name}": ${s.readAs}` }],
      ),
    );
  });
}
