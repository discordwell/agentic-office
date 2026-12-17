// A save that writes some lines and refuses others leaves the table of contents in the folder as the saved file has
// it: ao rebuilds its entries after the save, and they come in around the refused lines, which stay as written. The
// next save then takes the fixed lines alone, and the folder closes.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, reopenedLines } from "./testing/files.ts";
import { entriesOf, para, PAGE_BREAK, toc, withTocStyles } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** An orchard report whose table of contents lists its three headings. */
const report = (): string =>
  withTocStyles(
    wordFile(
      "Orchard report.docx",
      [
        para("Orchard report", "Title"),
        para("Contents"),
        toc([
          [1, "Summary", "2"],
          [2, "What we ran", "2"],
          [1, "Next steps", "3"],
        ]),
        PAGE_BREAK,
        para("Summary", "Heading1"),
        para("Words of the summary."),
        para("What we ran", "Heading2"),
        para("More words."),
        para("Next steps", "Heading1"),
        para("Last words."),
      ].join(""),
    ),
  );

/** A line with a style and no words: an empty paragraph, which a save refuses. */
const EMPTY = "[Normal]";

it("a partial save that rebuilt the table of contents leaves its entries in the folder as the file has them", async () => {
  const file = report();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    inserted(
      "Last words.",
      "## Appendix",
      "First new words.",
      EMPTY,
      "Second new words.",
    )(lines.map((l) => l.replace("## What we ran", "## What we did"))),
  );
  const first = await runAo(["save", file], {});
  const folder = entriesOf(bodyLines(file));
  const kept = bodyLines(file).includes(EMPTY);
  const fresh = entriesOf(await reopenedLines(file));
  editBody(file, (lines) => lines.filter((l) => l !== EMPTY));
  const second = await runAo(["save", file], {});
  const closed = await runAo(["close", file], {});
  expect({
    refused: first.exit === 1 && first.text.includes("Not written"),
    rebuilt: fresh.some((e) => e.startsWith("What we did")),
    folder,
    kept,
    second: second.exit,
    closed: closed.exit,
  }).toEqual({ refused: true, rebuilt: true, folder: fresh, kept: true, second: 0, closed: 0 });
});
