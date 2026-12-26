// ao check on links whose words give one address and that lead to another, as a script leaves them that writes a new
// e-mail address into the words alone: in a Word file, a workbook, a deck and a PDF.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { linksApart, type LinkShown } from "@agentic-office/service/ao/check";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { checkLines } from "./testing/check-lines.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { link, linkedFile, linkField, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const [OLD, NEW] = ["yard@slipway.example", "berths@slipway.example"];
const line = (at: string, how: string): string =>
  `- ${at}: a link leads to another address than its words give: "${NEW}" to ${OLD}. Set the link to the address it shows now, which new words alone do not (${how}).`;
async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names one in a Word file, a workbook, a deck and a PDF whose words alone were changed", async () => {
  const letter = (shown: string): string => linkedFile("Yard.docx", par(run("Write to "), link("rId90", shown), run(" by Friday.")), { rId90: `mailto:${OLD}` });
  expect(await findings(letter(NEW), letter(OLD))).toEqual([line("the text", 'python-docx: doc.part.rels[id]._target = "mailto:...", by the r:id of the w:hyperlink')]);

  const book = (shown: string): string => {
    const s = new XSheet("Yard");
    s.cols.push({ min: 1, max: 2, width: 30 });
    s.line(1, 1, [{ v: "Berth" }, { v: "Write to" }]);
    s.line(2, 1, [{ v: "Long quay" }, { v: shown }]);
    s.hyperlinks.push({ ref: "B2", display: shown, target: `mailto:${OLD}` });
    return bookFile("Yard.xlsx", [s]);
  };
  expect(await findings(book(NEW), book(OLD))).toEqual([line('sheet "Yard", B2', 'openpyxl: cell.hyperlink = "mailto:..."')]);

  const deck = (shown: string): Uint8Array => smallDeck("Yard", [{ layout: "Title Only", pieces: [titleOf("The yard"), boxOf("Text 2", 3, shown, { link: { url: `mailto:${OLD}` } })] }]);
  expect(await checkLines(deck(NEW), deck(OLD))).toEqual([line("slide 1", 'python-pptx: run.hyperlink.address = "mailto:..."')]);

  const page = (shown: string): string =>
    written("Yard.pdf", pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /An#6eots [6 0 R] >>",
      stream("", `${words(72, 100, shown)} ${words(72, 130, "The yard is shut in August.")}`),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      `<< /Type /An#6eot /Sub#74ype /Link /Re#63t [70 685 400 705] /Border [0 0 0] /A << /S /URI /URI (mailto:${OLD}) >> >>`,
    ]));
  expect(await findings(page(NEW), page(OLD))).toEqual([line("page 1", 'PyMuPDF: link["uri"] = "mailto:...", then page.update_link(link)')]);
});

it("reads the part after an address's # where Word and LibreOffice keep it, in the link's anchor or its field's code", async () => {
  const [page, part] = ["https://slipway.example/berths", "long-quay"];
  const shown = `${page}#${part}`;
  const file = (inner: string, to: string): string => linkedFile("Berths.docx", par(run("The berths are on "), inner, run(".")), { rId90: to });
  const old = file(link("rId90", shown), shown);
  expect(await findings(file(link("rId90", shown).replace("<w:hyperlink ", `<w:hyperlink w:anchor="${part}" `), page), old)).toEqual([]);
  expect(await findings(file(linkField(`HYPERLINK "${page}" \\l "${part}"`, shown), page), old)).toEqual([]);
  expect(await findings(file(linkField(`HYPERLINK "${page}" \\l "yard"`, shown), page), old)).toEqual([expect.stringContaining(`"${shown}" to ${page}#yard.`)]);
});

it("leaves the links of a sheet whose lines moved to the finding that says so", async () => {
  const crew = ["Asta", "Bjarne", "Ciara", "Dov"];
  const book = (rows: readonly string[]): string => {
    const s = new XSheet("Crew");
    s.cols.push({ min: 1, max: 2, width: 30 });
    s.line(1, 1, [{ v: "Name" }, { v: "Write to" }]);
    rows.forEach((name, k) => s.line(k + 2, 1, [{ v: name }, { v: `${name.toLowerCase()}@slipway.example` }]));
    crew.forEach((name, k) => s.hyperlinks.push({ ref: `B${k + 2}`, display: name, target: `mailto:${name.toLowerCase()}@slipway.example` }));
    return bookFile("Crew.xlsx", [s]);
  };
  expect(await findings(book(["Gro", ...crew]), book(crew))).toEqual([expect.stringContaining("rows moved and left 4 links where they were")]);
});

it("goes by the address alone, and leaves links that lead on, were so before or stand on other words", () => {
  const said = (now: readonly (readonly [string, string])[], was: readonly (readonly [string, string])[] | null = null): string[] => {
    const links = (all: typeof now): LinkShown[] => all.map(([shown, to]) => ({ at: "the text", words: shown, to }));
    return linksApart(was === null ? null : links(was), links(now), "how").map((f) => `${f.seen}. ${f.fix}`);
  };
  const [site, other] = ["https://www.slipway.example/berths", "https://www.slipway.example/yard"];
  expect(said([[NEW, `mailto:${OLD}?subject=Berth`]])).toEqual([`a link leads to another address than its words give: "${NEW}" to ${OLD}. Make the two one, by the address that the request or the source gives (how)`]);
  expect(said([["01632 960 413", "tel:+441632960857"]])).toEqual([expect.stringContaining('"01632 960 413" to +441632960857.')]);
  // The link was changed, and the words not.
  expect(said([["www.slipway.example/yard", site]], [["www.slipway.example/yard", other]])).toEqual([expect.stringContaining(`"www.slipway.example/yard" to ${site}. Make the two one`)]);
  for (const [shown, to] of [
    [OLD.toUpperCase(), `mailto:${OLD}?subject=Berth`],
    [`${OLD}.`, `mailto:${OLD.replace("@", "%40")},${NEW}`],
    ["www.slipway.example", "https://slipway.example/en/home"],
    ["www.slipway.example/yard/", "https://safe.example/?url=https%3A%2F%2Fwww.slipway.example%2Fyard&data=1"],
    ["www.slipway.example/yard", "https://short.example/x7"],
    [NEW, "https://www.slipway.example/contact"],
    ["Write to us", `mailto:${OLD}`],
    ["+44 (0)1632 960-857", "tel:01632960857;ext=4"],
    ["2026-04-12", "https://www.slipway.example/diary"],
    ["Yard plan.docx", "Yard%20plan%20v2.docx"],
  ] as const) expect(said([[shown, to]]), shown).toEqual([]);
  expect(said([[NEW, `mailto:${OLD}`]], [[NEW, `mailto:${OLD}`]])).toEqual([]);
});

it("holds every model's turn", () => {
  expect(isSure({ key: `links apart ${NEW} mailto:${OLD}`, rank: 1 })).toBe(true);
});
