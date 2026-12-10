// What the Word and deck guides tell a model about the words it writes. Points for the user go in the reply,
// and in a comment only where comments are asked for or the file is still a draft for review, so a finished file goes
// out with none; a number and its unit are joined by a no-break space, so no line parts them; a card's words that do
// not fit stay on slides, as fewer words, two slides or a table, the notes holding what the presenter says; and a
// chart's categories and labels are the source's. Read from the guides of new files, as `ao new` lays them out.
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
  it("sends points for the user to the reply, comments only where asked or under review, none in a final file", async () => {
    const text = await guide("Memo.docx");
    expect({
      reply: /Points for the user go in your reply/u.test(text),
      draft:
        /comment in the file only if asked, if edits are tracked or on a draft for review/u.test(
          text,
        ),
      final: /none of yours in a final file/u.test(text),
      unasked: /even unasked/u.test(text),
    }).toEqual({ reply: true, draft: true, final: true, unasked: false });
  });

  it("joins a number and its unit with ⍽", async () => {
    expect(await guide("Memo.docx")).toMatch(/joining a number and its unit: 5⍽kg/u);
  });
});

describe("the deck guide", () => {
  it("joins a number and its unit with ⍽", async () => {
    expect(await guide("Deck.pptx")).toMatch(/joining a number and its unit: 5⍽kg/u);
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
