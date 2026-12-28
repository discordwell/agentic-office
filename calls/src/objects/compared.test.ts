// What `change` tells of pictures, charts, pages, page heads and styles is what `compare` finds in the two files.
import { expect, test } from "vitest";
import type { Edit, WordChange } from "../index.ts";
import { changed, compared, linesOf, named } from "../testing/calls.ts";
import { charted } from "../testing/charts.ts";
import { png } from "../testing/pictures.ts";
import { HEADING, para, run, word } from "../testing/word.ts";

/** A change without what only `change` can say: which edit asked for it. */
const plain = (changes: readonly WordChange[]): unknown[] => changes.map(({ edit: _e, followed: _f, what: _w, ...c }) => c);

const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>';
const RULES = word(
  para(run("Harbour rules"), { props: HEADING }) + para(run("Boats pay by length.")) + para("", { props: `<w:sectPr>${PAGE}</w:sectPr>` }) + para(run("The gate is shut at dusk.")) + para(run("End.")),
);

test("change and compare tell the same of what stands beside the words", async () => {
  const boats = await named(RULES, "Boats");
  const shows = (await changed(RULES, [{ after: boats, picture: { file: png(200, 100), alt: "The quay" } }])).file;
  const drawn = (await linesOf(shows)).flatMap((l) => l.pictures.map((p) => p.id))[0] ?? "";
  const chart = charted([{ title: "Boats", categories: ["Spring", "Summer"], series: [{ name: "North", values: [1, 2] }] }]);
  const chartId = (await linesOf(chart)).flatMap((l) => l.charts.map((c) => c.id))[0] ?? "";
  const cases: readonly (readonly [Uint8Array, readonly Edit[]])[] = [
    [RULES, [{ after: boats, picture: { file: png(200, 100), alt: "The quay" } }]],
    [shows, [{ picture: drawn, width: 80 }]],
    [chart, [{ chart: chartId, series: [{ name: "North", values: [1, 5] }] }]],
    [RULES, [{ head: "header", pages: "first", text: "Cover" }, { head: "footer", text: "⟦field PAGE⟧" }]],
    [RULES, [{ section: 1, page: { columns: 2 } }, { section: 2, page: { paper: "A5", start: "continuous" } }]],
    [RULES, [{ before: await named(RULES, "End."), section: { orientation: "landscape" } }]],
    [RULES, [{ style: "Normal", look: { left: 18, fill: "EEEEEE" } }, { newStyle: "Side note", like: "Normal", look: { italic: true } }, { lines: [boats], style: "Side note" }]],
  ];
  for (const [file, edits] of cases)
    for (const tracked of [false, true]) {
      const r = await changed(file, edits, { tracked });
      expect(r.changes.length).toBeGreaterThan(0);
      expect(plain((await compared(file, r.file)).changes)).toEqual(plain(r.changes));
    }
});
