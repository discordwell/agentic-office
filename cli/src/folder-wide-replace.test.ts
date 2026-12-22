// A search and replace run over every file of a document's folder, ao's own hidden state with it, as a shell's one line
// does, is saved as the edit it is, in every format, and can be undone: the state holds no word the replace finds. A
// state damaged all the same is said, by the save and the close, which remove nothing; ao open --fresh lays out anew.
import { existsSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ao = (...args: string[]) => runAo(args, { PATH: "" });
const folder = (file: string): string => `${file}.ao`;

/** Every file under the folder, hidden ones too, with `from` as `to`, byte for byte, as sed -i leaves it. */
function replaced(file: string, from: string, to: string, end = ""): void {
  for (const e of readdirSync(folder(file), { recursive: true, withFileTypes: true })) {
    if (!e.isFile()) continue;
    const path = join(e.parentPath, e.name);
    const text = readFileSync(path, "latin1");
    if (!text.includes(from) && end === "") continue;
    rmSync(path);
    writeFileSync(path, text.replaceAll(from, to) + (/\n$/u.test(text) ? "" : end), "latin1");
  }
}

function book(): string {
  const s = new XSheet("Slips");
  s.line(1, 1, [{ v: "Slip" }, { v: "Let to" }]);
  s.line(2, 1, [{ v: "A1" }, { v: "Skelby Sailing 12" }]);
  return bookFile("Slips.xlsx", [s]);
}

async function deck(): Promise<string> {
  const file = written("Slips.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const dir = join(folder(file), "slides");
  const cover = join(dir, readdirSync(dir)[0] ?? "");
  const title = /^(\{\w+\} title[^\n]*: )\n  ⚑ [^\n]*$/mu;
  writeFileSync(cover, readFileSync(cover, "utf8").replace(title, "$1Skelby Sailing 12"));
  await ao("save", file, "--close");
  return file;
}

const form = (): string =>
  written(
    "Slips.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /DR << /Font << /Helv 6 0 R >> >> /DA (/Helv 11 Tf 0 g) >> >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [5 0 R] /Resources << /Font << /Helv 6 0 R >> >> >>",
      stream("", "BT /Helv 11 Tf 72 700 Td (Club) Tj 0 -300 Td (The board lets each slip by the month.) Tj ET"),
      "<< /FT /Tx /T (club) /TU (Club) /V (Skelby Sailing 12) /DA (/Helv 11 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [150 694 400 712] >>",
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]),
  );

const word = (): string =>
  wordFile("Slips.docx", '<w:p><w:r><w:t>Skelby Sailing 12</w:t></w:r></w:p><w:p><w:r><w:t>Slips are let.</w:t></w:r></w:p>');

/** The line of the folder that holds the made-up club, less what stands around its words. */
async function clubOf(file: string): Promise<string | undefined> {
  await ao("open", file, "--fresh");
  const files = readdirSync(folder(file), { recursive: true, withFileTypes: true }).filter(
    (e) => e.isFile() && e.name.endsWith(".md") && !e.parentPath.includes(".state"),
  );
  const words = files.map((e) => readFileSync(join(e.parentPath, e.name), "utf8")).join("\n");
  return /(?:Skelby|Dunmarrow) Sailing \d+/u.exec(words)?.[0];
}

const FILES: readonly (readonly [string, () => string | Promise<string>])[] = [
  ["Word", word],
  ["workbook", book],
  ["deck", deck],
  ["PDF", form],
];

describe("a replace over every file of the folder, ao's state too", () => {
  it.each(FILES)("is saved, saved again after a number's, and undone: %s", async (_, made) => {
    const file = await made();
    await ao("open", file);
    replaced(file, "Skelby", "Dunmarrow");
    const first = await ao("save", file);
    expect(first.exit, first.text).toBe(0);
    expect(first.text).not.toContain("Nothing to save");
    // A short number stands in many files' bytes by chance; a line editor may put a newline at a file's end.
    replaced(file, "12", "14", "\n");
    const second = await ao("save", file);
    expect(second.exit, second.text).toBe(0);
    expect(second.text).not.toContain("Nothing to save");
    const undone = await ao("undo", file);
    expect(undone.exit, undone.text).toBe(0);
    expect(await clubOf(file)).toBe("Dunmarrow Sailing 12");
  });
});

describe("a state changed all the same", () => {
  it.each(FILES)("is said by a save and a close, and laid out anew by --fresh: %s", async (_, made) => {
    const file = await made();
    await ao("open", file);
    const was = readFileSync(file);
    const state = join(folder(file), ".state");
    for (const name of readdirSync(state).filter((n) => n.endsWith(".json")))
      writeFileSync(join(state, name), '{"schema": 1, "words": "Skelby"');
    for (const verb of ["save", "close"]) {
      const said = await ao(verb, file);
      expect(said.exit, verb).toBe(1);
      expect(said.text).toContain("was changed by something other than ao");
      expect(said.text).toContain(`ao open "${file.split("/").at(-1)}" --fresh`);
    }
    expect(existsSync(state)).toBe(true);
    expect(readFileSync(file).equals(was)).toBe(true);
    const anew = await ao("open", file, "--fresh");
    expect(anew.exit, anew.text).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
  });

  it.each(FILES)("and one that is gone is laid out anew by --fresh too: %s", async (_, made) => {
    const file = await made();
    await ao("open", file);
    rmSync(join(folder(file), ".state"), { recursive: true });
    expect((await ao("open", file, "--fresh")).exit).toBe(0);
    expect(await clubOf(file)).toBe("Skelby Sailing 12");
  });
});
