// ao look of some pages of a Word file names what is wrong on every page, drawn or not, each page by its number; and a
// look of a file set in a face that is not here says so, once a session, as its lines and pages then end elsewhere. A
// stand-in soffice draws the pages.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { facedPages } from "./testing/faced-pdf.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { run, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const CREELS = ["Creels are mended on the slip.", "Floats are painted red.", "Bait is salted overnight.", "Ropes are coiled by hand."];
const POTS = ["Pots are hauled before noon.", "Berried hens go back.", "Bands are kept in the locker.", "The tally hangs by the door."];
const set = (text: string, face: string, pr = ""): string =>
  `<w:p>${pr}<w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const shore = (): string =>
  wordFile(
    "Shore.docx",
    [
      ...CREELS.map((t) => `<w:p>${run(t)}</w:p>`),
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext w:val="0"/></w:pPr>${run("Hauling")}</w:p>`,
      ...POTS.map((t) => `<w:p>${run(t)}</w:p>`),
    ].join(""),
  );
const LEFT = [CREELS, ["Hauling"], POTS].flat();

describe("ao look of some pages", () => {
  it("names the fault of a page it did not draw, as a look of all of them does", async () => {
    const file = shore();
    const pages = [LEFT.slice(0, 2), LEFT.slice(2, 5), LEFT.slice(5)];
    const { env } = cannedSoffice([textPdf(pages)]);
    await runAo(["open", file], env);
    const note = (text: string): string[] => text.split("\n").filter((l) => l.startsWith("page 2: its last line is"));
    const some = await runAo(["look", file, "--pages", "1"], env);
    const all = await runAo(["look", file], env);
    expect(note(some.text)).toHaveLength(1);
    expect(note(some.text)).toEqual(note(all.text));
    expect(some.text).toContain("1 of the 3 pages drawn");
    expect(some.text.split("\n").filter((l) => /^page \d+ · /u.test(l))).toHaveLength(1);
  });
});

describe("ao look of a file in a face that is not here", () => {
  const TEXTS = [...CREELS, ...POTS];
  const NOT_HERE = '"Georgia" is not installed here, drawn with DejaVu Sans, so its lines and the file\'s pages may end elsewhere.';
  const faces = (text: string): string[] => text.split("\n").filter((l) => l.includes("not installed here"));

  it("says which, and what drew it, once a session", async () => {
    const file = wordFile("Shore.docx", TEXTS.map((t) => set(t, "Georgia")).join(""));
    const { env } = cannedSoffice([facedPages([TEXTS.map((t) => ["BAAAAA+DejaVuSans", t] as const)])]);
    await runAo(["open", file], env);
    expect(faces((await runAo(["look", file], env)).text)).toEqual([NOT_HERE]);
    expect(faces((await runAo(["look", file], env)).text)).toEqual([]);
    const other = await runAo(["look", file], { ...env, CLAUDE_CODE_SESSION_ID: "slip" });
    expect(faces(other.text)).toEqual([NOT_HERE]);
  });

  it("says nothing where the face, or one of its widths, drew the words", async () => {
    const file = wordFile("Shore.docx", TEXTS.map((t, k) => set(t, k % 2 === 0 ? "Calibri" : "Lobster Pot")).join(""));
    const drawn = TEXTS.map((t, k) => [k % 2 === 0 ? "BAAAAA+Carlito" : "CAAAAA+LobsterPot", t] as const);
    const { env } = cannedSoffice([facedPages([drawn])]);
    await runAo(["open", file], env);
    expect(faces((await runAo(["look", file], env)).text)).toEqual([]);
  });

  it("speaks of a heading's lines alone where the text is in a face that is here", async () => {
    const long = Array.from({ length: 4 }, () => CREELS.join(" "));
    const file = wordFile("Shore.docx", [set("Hauling", "Georgia"), ...long.map((t) => set(t, "Calibri"))].join(""));
    const { env } = cannedSoffice([facedPages([[["BAAAAA+DejaVuSans", "Hauling"], ...long.map((t) => ["CAAAAA+Carlito", t] as const)]])]);
    await runAo(["open", file], env);
    expect(faces((await runAo(["look", file], env)).text)).toEqual([
      '"Georgia" is not installed here, drawn with DejaVu Sans, so its lines may end elsewhere.',
    ]);
  });

  it("is told by the save that names a page of it too", async () => {
    const file = wordFile(
      "Shore.docx",
      [
        ...CREELS.map((t) => set(t, "Georgia")),
        set("Hauling", "Georgia", '<w:pPr><w:pStyle w:val="Heading1"/><w:keepNext w:val="0"/></w:pPr>'),
        ...POTS.map((t) => set(t, "Georgia")),
      ].join(""),
    );
    const drawn = (pages: string[][]) => facedPages(pages.map((p) => p.map((t) => ["BAAAAA+DejaVuSans", t] as const)));
    const NEW = "Gulls are kept off with nets.";
    const now = [[CREELS[0] ?? "", NEW, ...CREELS.slice(1), "Hauling"], POTS];
    const { env } = cannedSoffice([drawn(now), drawn([CREELS, ["Hauling", ...POTS]])]);
    await runAo(["open", file], { PATH: "" });
    editBody(file, inserted(CREELS[0] ?? "", NEW));
    expect((await runAo(["save", file], env)).text).toContain(
      'New on its pages since ao open, as LibreOffice lays the pages out ("Georgia" is not installed here, so Word ends its pages elsewhere):\n- page 1: its last line is the heading',
    );
  });
});
