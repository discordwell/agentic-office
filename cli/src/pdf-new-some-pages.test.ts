// ao new on a PDF with --from and which pages of a file: "form.pdf · pages 1-2, 5", or as page-order.md writes it, and
// each ask it cannot take answered with the line that works.
import { existsSync, readdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const sheets = (of: string, n: number): Uint8Array =>
  textPdf(Array.from({ length: n }, (_, i) => ({ lines: [`${of} sheet ${i + 1}`] })));

function files(): { form: string; terms: string; made: string } {
  const f = besides({ "form.pdf": sheets("Porch", 5), "terms.pdf": sheets("Terms", 2) });
  const form = f["form.pdf"] ?? "";
  return { form, terms: f["terms.pdf"] ?? "", made: join(dirname(form), "pack.pdf") };
}
/** The words of each page of the file, by its folder. */
const wordsOf = (file: string): string[] =>
  folderLines(file, "page-order.md")
    .filter((l) => l.startsWith("{"))
    .map((_, i) => /(?:Porch|Terms) sheet \d/u.exec(pageMd(file, i + 1))?.[0] ?? "");

it("takes some pages of a file by number, in the order asked, among whole files", async () => {
  const { form, terms, made } = files();
  const said = await runAo(["new", made, "--from", `${form} · pages 1-2, 5`, terms], {});
  expect(said.exit).toBe(0);
  expect(said.text.split("\n").slice(0, 2)).toEqual([
    "pack.pdf: 5 pages.",
    'Made of other files\' pages, in the order given: pages 1-3 are pages 1-2, 5 of the 5 pages of "form.pdf" and pages 4-5 are the 2 pages of "terms.pdf". Those files are as they were.',
  ]);
  expect(wordsOf(made)).toEqual(["Porch sheet 1", "Porch sheet 2", "Porch sheet 5", "Terms sheet 1", "Terms sheet 2"]);
  expect(folderLines(made, "page-order.md").filter((l) => l.startsWith("{"))[2]).toContain('from "form.pdf" page 5');
});

it.each([
  ["as page-order.md brings pages in", (f: string) => `pages 4-5 of "${f}"`, ["Porch sheet 4", "Porch sheet 5"]],
  ["one page, the file unquoted", (f: string) => `page 3 of ${f}`, ["Porch sheet 3"]],
  ["from a page to the last", (f: string) => `${f} · pages 4-`, ["Porch sheet 4", "Porch sheet 5"]],
  ["in words", (f: string) => `${f} · pages 4 to 5 and 1`, ["Porch sheet 4", "Porch sheet 5", "Porch sheet 1"]],
])("reads the pages asked %s", async (_, arg, pages) => {
  const { form, made } = files();
  const said = await runAo(["new", made, "--from", arg(form)], {});
  expect({ exit: said.exit, pages: wordsOf(made) }).toEqual({ exit: 0, pages });
});

it("turns the pages it takes where a turn is written after the file, and says so", async () => {
  const { form, made } = files();
  const said = await runAo(["new", made, "--from", `${form} · page 2 · turn right`], {});
  expect(said.exit).toBe(0);
  expect(said.text).toContain('page 1 is page 2 of the 5 pages of "form.pdf", turned a quarter turn right.');
  expect(folderLines(made, "page-order.md").find((l) => l.startsWith("{"))).toContain("· Letter landscape ·");
});

it("answers pages it cannot take with what to write, and makes nothing", async () => {
  const { form, terms, made } = files();
  const dir = dirname(form);
  const said = async (to: string, ...from: string[]): Promise<string> => {
    const r = await runAo(["new", join(dir, to), ...from], {});
    expect(r.exit).toBe(2);
    return r.text;
  };
  expect({
    past: await said("pack.pdf", "--from", `${form} · pages 4-9`, terms),
    unread: await said("pack.pdf", "--from", `${form} · pages one and two`),
    settings: await said("pack.pdf", "--from", `${form} · 3 slides a page`),
    flag: await said("pack.pdf", "--from", form, "--pages", "1-2"),
    word: await said("notes.docx", "--from", `${form} · pages 2-3`),
    there: readdirSync(dir).toSorted(),
  }).toEqual({
    past: "ao: form.pdf has 5 pages, so pages 4-9 are not in it: nothing was made.",
    unread: 'ao: "pages one and two" names no pages ao reads: nothing was made. Write them by number, as "form.pdf · pages 1-2, 5".',
    settings:
      'ao: print settings are for a Word file, workbook or deck, and form.pdf is not one: nothing was made. In place of "3 slides a page" a PDF takes its pages by number, "form.pdf · pages 1-2, 5", or a turn, "form.pdf · turn right".',
    flag: `ao: new takes the pages of a file after its name: ao new "${made}" --from "${form} · pages 1-2"`,
    word: `ao: a Word file is made of a whole PDF: first ao new "${dir}/form part.pdf" --from "${form} · pages 2-3", then --from "${dir}/form part.pdf"`,
    there: ["form.pdf", "terms.pdf"],
  });
  expect(existsSync(made)).toBe(false);
});

it("brings in several runs of a file's pages with one line of page-order.md", async () => {
  const { form, terms } = files();
  await runAo(["open", terms], {});
  const own = folderLines(terms, "page-order.md").filter((l) => l.startsWith("{"));
  writeFileSync(join(`${terms}.ao`, "page-order.md"), `${[own[0], 'pages 1-2, 5 of "form.pdf"', own[1]].join("\n")}\n`);
  const said = await runAo(["save", terms], {});
  expect(said.exit).toBe(0);
  expect(wordsOf(terms)).toEqual(["Terms sheet 1", "Porch sheet 1", "Porch sheet 2", "Porch sheet 5", "Terms sheet 2"]);
  expect(existsSync(form)).toBe(true);
});
