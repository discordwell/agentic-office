// What the Word and deck guides tell a model about the words it writes. Points for the user go in the reply, and a
// file to sign, approve, send or print keeps no comment of the model's; a clash the file's own rule settles is written
// as it settles it and said, and what the file or notes point to is written as the model's reading and said, so the
// file never contradicts itself and goes out finished, with no placeholder or empty field but a signer's lines; a
// number and its unit the model writes are joined by a no-break space, so no
// line parts them, and the file's own stay as written; a hyphen no line end may split is a no-break hyphen; a card's words that do not fit stay on slides, as fewer words,
// two slides or a table, the notes holding what the presenter says; and a chart's categories and labels are the
// source's. In a workbook, what a reader must see to trust a figure is text on the sheet, since a cell's note does not
// print, a choice or a doubt goes in the reply, and references are written as the folder shows the cells. Read from the guides of new files, as `ao new`
// lays them out.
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
  it("sends points for the user to the reply, keeps none in a file that goes out, and comments only where asked or under review", async () => {
    const text = await guide("Memo.docx");
    expect({
      reply: /Points for the user go in your reply/u.test(text),
      out: /a file to sign, approve, send or print keeps no comment of yours/u.test(text),
      draft: /comment in the file only if asked or on a draft for review/u.test(text),
      atPlace: /gets a comment there too/u.test(text),
    }).toEqual({ reply: true, out: true, draft: true, atPlace: false });
  });

  it("writes what the file's own rule settles in a clash and what the file or notes point to as its reading, and leaves no placeholder or empty field in text that goes out but a signer's lines", async () => {
    const text = await guide("Memo.docx");
    expect({
      settled:
        /the file's rule settles a clash with the request, write its answer and say why/u.test(
          text,
        ),
      reading:
        /where the file or notes point to a value, rating or wording, write it and say it is your reading, from what/u.test(
          text,
        ),
      open: /leave that part out and ask/u.test(text),
      placeholder: /Text to print or send keeps no placeholder or empty field unasked/u.test(text),
      signer:
        /a signer's lines \(signature, printed name, date\) and fields the file says to leave blank stay blank/u.test(
          text,
        ),
    }).toEqual({ settled: true, reading: true, open: false, placeholder: true, signer: true });
  });

  it("changes an item's form where its ⟨1.⟩ stands, in the list line", async () => {
    const list = (await guide("Memo.docx")).split("\n").find((l) => l.startsWith("A list item"));
    expect(list).toMatch(/a\) in place of its ⟨1\.⟩, takes that form/u);
  });

  it("joins a number and unit with ⍽ where the file has no way of its own", async () => {
    expect(await guide("Memo.docx")).toMatch(
      /for a number and unit where the file has no way of its own: 5⍽kg/u,
    );
  });

  it("names the no-break hyphen for a hyphen no line end may split, with a name and a number in words", async () => {
    expect(await guide("Memo.docx")).toMatch(
      /\u2011 \(U\+2011\) for a hyphen no line end may split: Lee\u2011Orme, forty\u2011two/u,
    );
  });
});

describe("the workbook guide", () => {
  it("puts what a reader must see to trust a figure on the sheet, which prints, choices and doubts in the reply, and a note on a cell only where asked or under review", async () => {
    const text = await guide("Book.xlsx");
    expect({
      sheet: /what a reader must see to trust a figure as text on the sheet/u.test(text),
      reply: /A choice the request left open and a doubt about the data go in your reply/u.test(text),
      note: /a note on a cell only if asked or in a file for review/u.test(text),
    }).toEqual({ sheet: true, reply: true, note: true });
  });

  it("has references written as the folder shows the cells, and an inserted row by its new number", async () => {
    const text = await guide("Book.xlsx");
    expect({
      folder: /Write addresses and references as the folder shows the cells, below inserted rows too/u.test(text),
      inserted: /an inserted row or column by its new number or letter, right under its insert line/u.test(text),
    }).toEqual({ folder: true, inserted: true });
  });
});

describe("the deck guide", () => {
  it("joins a number and unit with ⍽ where the deck has no way of its own", async () => {
    expect(await guide("Deck.pptx")).toMatch(
      /for a number and unit where the deck has no way of its own: 5⍽kg/u,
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
