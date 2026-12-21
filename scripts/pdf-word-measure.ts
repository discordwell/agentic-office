// pdf-word-measure.ts <file.pdf> <made.docx> [<source.docx>] [--leave <regex>]... [--raw]: how a Word file made from a
// PDF holds the PDF (cli/src/testing/pdf-word.ts). The PDF's words are poppler's pdftotext's, a reading apart from
// ao's, in its reading order, or with --raw in the order the page's content draws them (which a page in columns may
// need: poppler's order can run across them); a line that matches a --leave pattern (a running head the receipt names
// as left out) is not counted.
// <source.docx>: the Word file the PDF was drawn from, whose paragraphs, headings and list levels are the truth.
import { execFileSync } from "node:child_process";
import { measured, wordFactsOf, wordsOf } from "../cli/src/testing/pdf-word.ts";

const args = process.argv.slice(2).filter((a) => a !== "--raw");
const raw = process.argv.includes("--raw") ? ["-raw"] : [];
const leave = args.flatMap((a, i) => (args[i - 1] === "--leave" ? [new RegExp(a, "u")] : []));
const [pdf, made, source] = args.filter((a, i) => a !== "--leave" && args[i - 1] !== "--leave");
if (pdf === undefined || made === undefined) {
  console.error("usage: pdf-word-measure.ts <file.pdf> <made.docx> [<source.docx>] [--leave <regex>]... [--raw]");
  process.exit(2);
}
const text = execFileSync("pdftotext", [...raw, "-enc", "UTF-8", pdf, "-"], { encoding: "utf8" });
const lines = text.split(/\n|\f/u).filter((l) => !leave.some((r) => r.test(l.trim())));
const m = measured(wordsOf(lines.join("\n")), wordFactsOf(made), source === undefined ? null : wordFactsOf(source));
const pct = (x: number): string => `${(x * 100).toFixed(1)}%`;
const against = (n: number | null): string => (n === null ? "" : ` (source ${n})`);
console.log(
  [
    `words in order: ${pct(m.pdfInWord)} of the PDF's in the Word body, ${pct(m.wordInPdf)} of the Word body's in the PDF`,
    `text boxes ${m.textBoxes}, frames ${m.frames}, line breaks in body paragraphs ${m.breaks}`,
    `paragraphs ${m.paragraphs.made}${against(m.paragraphs.source)}${m.breaksIn.source ? `, ${(m.paragraphs.source ?? 0) + m.breaksIn.source} with its line breaks as paragraph ends` : ""}`,
    `headings ${m.headings.made}${against(m.headings.source)}${m.headings.source === null ? "" : `, ${m.headings.same} the source's at the same level, in order`}`,
    `list paragraphs ${m.items.made}${against(m.items.source)}${m.items.source === null ? "" : `, ${m.items.same} the source's at the same level, in order`}`,
  ].join("\n"),
);
