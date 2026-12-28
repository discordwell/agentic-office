// The words a save writes on a PDF's page are read back with a second reader too, which finds a letter by its font's own
// list: a letter blank there is named, with the way that puts it right, and kept as a fault of the work; and the pages
// a save changed are looked at whether or not it draws them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { NO_PDFJS, type SecondReader } from "@agentic-office/contracts";
import { aoHost } from "@agentic-office/host/host";
import { pathsOf } from "@agentic-office/host/state";
import { changePdfWords, type PdfWords } from "@agentic-office/service/session/pdf";
import type { VersionId } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { limitOf } from "./limit.ts";
import { blankInAny, unshownLeft, wordsShown } from "./pdf/unshown.ts";
import { aoPorts } from "./ports.ts";
import { cutFontPdf } from "./testing/cut-font-pdf.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordsMade } from "./testing/printed-words.ts";

afterEach(removeCopies);

const card = (): string =>
  written("Tandem card.pdf", drawnPdf([[words(72, 60, "Tandem hire", "B 20"), words(72, 100, "Half day: 18 pounds", "F 12")]]));

const lettersOf = async (bytes: Uint8Array): Promise<unknown> => {
  const ports = aoPorts({}, null, limitOf({}));
  try {
    return await ports.of("pdf").pdfjs?.letters(bytes, [0], 10_000);
  } finally {
    await ports.close();
  }
};

/** The card's day price made 19, with `second` as the second reader. */
async function changed(file: string, second: SecondReader): Promise<Extract<PdfWords, { k: "written" }>> {
  const ports = aoPorts({}, null, limitOf({}));
  try {
    const r = await changePdfWords(
      { bytes: new Uint8Array(readFileSync(file)), version: "v1" as VersionId },
      { changed: [{ page: 1, block: 1, was: "Half day: 18 pounds", now: "Half day: 19 pounds" }], fresh: [] },
      { engine: ports.of("pdf").pdfium, second, sidecar: aoHost().sidecar(file), entropy: { bytes: (n) => new Uint8Array(n) }, fonts: { face: () => null } },
    );
    if (r.k !== "written") throw new Error(JSON.stringify(r));
    return r;
  } finally {
    await ports.close();
  }
}

/** A reader that leaves each 9 blank, of a file whose bytes before the change are `was`. */
const noNine = (was: Uint8Array): SecondReader => ({
  ...NO_PDFJS,
  letters: (bytes) => {
    const now = !Buffer.from(bytes).equals(was);
    return Promise.resolve([{ text: `Tandem hire Half day: ${now ? "19" : "18"} pounds`, blank: now ? "9" : "" }]);
  },
});

describe("the second reader of a PDF's words", () => {
  it("gives a page's letters, and those whose font lists no shape for them", async () => {
    expect(await lettersOf(cutFontPdf(["目录"], 40))).toEqual([{ text: "Tandem yard目录", blank: "目录" }]);
    expect(await lettersOf(cutFontPdf(["目录"], 1))).toEqual([{ text: "Tandem yard目录", blank: "" }]);
  });

  it("names a new letter it leaves blank, with the way to put it right, and the fault stands until its page is written again", async () => {
    const file = card();
    const r = await changed(file, noNine(readFileSync(file)));
    expect(r.second).toEqual({ k: "read", missed: [{ index: 0, blank: "9", other: "" }] });
    const shown = await wordsShown(pathsOf(file), [1], r.second);
    expect(shown.lines).toEqual([
      expect.stringMatching(/^Page 1: the letter "9" of the new words is drawn here, but blank in PDF\.js, the reader in Firefox\. Take these words out of pages\/01\.md and save, then write them there again as new lines/u),
    ]);
    const stood = unshownLeft(shown, [], false);
    expect(stood).toMatchObject([{ at: "page 1", rank: 1, line: shown.lines[0] }]);
    expect(unshownLeft(null, stood, false)).toEqual(stood);
    expect(unshownLeft({ pages: [1], lines: [], faults: [] }, stood, false)).toEqual([]);
  });

  it("costs a save only the look when it does not answer", async () => {
    const file = card();
    const r = await changed(file, NO_PDFJS);
    expect(r.second.k).toBe("unread");
    expect((await wordsShown(pathsOf(file), [1], r.second)).lines).toEqual([
      expect.stringMatching(/^The new words were not read back with a second reader: .*Firefox or Preview is not known\.$/u),
    ]);
  });

  it("is not heard of where it shows the new words", async () => {
    const save = await wordsMade(card(), [["18 pounds", "19 pounds"]]);
    expect(save.exit).toBe(0);
    expect(save.text).not.toMatch(/PDF\.js|Firefox|second reader/u);
  });
});

describe("a look at a page", () => {
  const second: SecondReader = { ...NO_PDFJS, letters: (_, pages) => Promise.resolve(pages.map(() => ({ text: "Half day: 18 pounds", blank: "1 1" }))) };

  it("names the letters the second reader leaves blank, and those of a font whose list disagrees by their words alone", async () => {
    expect(await blankInAny(pathsOf(card()), [1], second)).toEqual([
      expect.stringMatching(/^Page 1: the letter "1" is drawn here, but blank in PDF\.js, the reader in Firefox\. Write these words there in a font that the file holds whole/u),
    ]);
    const cut = written("Tandem list.pdf", cutFontPdf(["目录"], 40));
    expect(await blankInAny(pathsOf(cut), [1], second)).toEqual([expect.stringMatching(/^Page 1: "目录" is drawn here/u)]);
  });

  it("says nothing when the second reader does not answer", async () => {
    expect(await blankInAny(pathsOf(card()), [1], NO_PDFJS)).toEqual([]);
  });
});

describe("words some readers leave blank on a page a save changed", () => {
  it("are named by a save that draws no page", async () => {
    const file = written("Tandem list.pdf", cutFontPdf(["目录"], 40));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const page = join(`${file}.ao`, "pages", "01.md");
    writeFileSync(page, readFileSync(page, "utf8").replace("Tandem yard", "Tandem hire"));
    const save = await runAo(["save", file, "--close"], {});
    expect(save.text).toContain('"yard" is "hire" now');
    expect(save.text.split('"目录" is drawn here, but is blank').length).toBe(2);
  });
});
