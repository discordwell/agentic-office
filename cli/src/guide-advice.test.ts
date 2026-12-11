// What the Word and deck guides tell a model about the words it writes. Points for the user go in the reply,
// and in a comment only where comments are asked for or the file is still a draft for review, so a finished file goes
// out with none, tracked edits or not; a clash the file's own rule settles is written as it settles it and said, and
// only an open choice is left out and asked about, so the file never contradicts itself and no required field keeps
// its placeholder; a number and its unit the model writes are joined by a no-break space, so no
// line parts them, and the file's own stay as written; a card's words that do not fit stay on slides, as fewer words,
// two slides or a table, the notes holding what the presenter says; and a chart's categories and labels are the
// source's. In a workbook, what a reader must see to trust a figure is text on the sheet, since a cell's note does not
// print. Read from the guides of new files, as `ao new` lays them out.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function guide(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  return readFileSync(join(`${file}.ao`, "README.md"), "utf8");
}

describe("the Word guide", () => {
  it("sends points for the user to the reply, comments only where asked or under review, none in a final file even with tracked edits", async () => {
    const text = await guide("Memo.docx");
    expect({
      reply: /Points for the user go in your reply/u.test(text),
      draft: /comment in the file only if asked, with tracked edits or on a draft for review/u.test(
        text,
      ),
      final: /a final file keeps none of yours, tracked or not/u.test(text),
      unasked: /even unasked/u.test(text),
    }).toEqual({ reply: true, draft: true, final: true, unasked: false });
  });

  it("writes what the file's own rule settles in a clash and says why, leaves out and asks only an open choice, and leaves no required field on its placeholder", async () => {
    const text = await guide("Memo.docx");
    expect({
      settled:
        /the file's rule settles a clash with the request, write its answer and say why/u.test(
          text,
        ),
      open: /where the choice is open, leave that part out and ask/u.test(text),
      placeholder: /No required field keeps its placeholder/u.test(text),
    }).toEqual({ settled: true, open: true, placeholder: true });
  });

  it("changes an item's form where its ⟨1.⟩ stands, in the list line", async () => {
    const list = (await guide("Memo.docx")).split("\n").find((l) => l.startsWith("A list item"));
    expect(list).toMatch(/a\) in place of its ⟨1\.⟩, takes that form/u);
  });

  it("joins a number and unit the model writes with ⍽, not the file's own", async () => {
    expect(await guide("Memo.docx")).toMatch(
      /for a number and unit you write: 5⍽kg, 68⍽°F, not the file's own/u,
    );
  });
});

describe("the workbook guide", () => {
  it("puts what a reader must see to trust a figure on the sheet, which prints, and leaves detail to a cell's note", async () => {
    const text = await guide("Book.xlsx");
    expect({
      sheet: /what a reader must see to trust a figure as text on the sheet/u.test(text),
      detail: /detail as a note on the cell it governs/u.test(text),
    }).toEqual({ sheet: true, detail: true });
  });
});

describe("the deck guide", () => {
  it("joins a number and unit the model writes with ⍽, not the deck's own", async () => {
    expect(await guide("Deck.pptx")).toMatch(
      /for a number and unit you write: 5⍽kg, 68⍽°F, not the deck's own/u,
    );
  });

  it("keeps a card's words that do not fit on slides, and a chart's categories and labels to the source's", async () => {
    const text = await guide("Deck.pptx");
    expect({
      slides: /fewer words a card, two slides or a table/u.test(text),
      notes: /the notes hold what the presenter says/u.test(text),
      chart: /chart's categories and labels are the source's/u.test(text),
    }).toEqual({ slides: true, notes: true, chart: true });
  });
});
