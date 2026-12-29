// What ao makes of a PDF drawn by hand: the lines of the Word file's text and what the answer says of it, read in
// memory; or the finished Word file, made by the command.
import { readFileSync } from "node:fs";
import type { InlineToken } from "@agentic-office/contracts";
import { renderMarked } from "@agentic-office/contracts/marks";
import { ENTROPY } from "@agentic-office/calls/file";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { wordFromPdfBytes, type FromPdf, type WordBlock } from "@agentic-office/service/ao/word-from-pdf";
import { runAo } from "../../cli.ts";
import { drawnPdf, words } from "../../testing/drawn-pdf.ts";
import { besides } from "../../testing/page-files.ts";

type Ops = readonly string[];
const pdfium = pdfiumEngine(pdfiumHere());
const bytesOf = (pdf: Uint8Array | readonly Ops[]): Uint8Array => (pdf instanceof Uint8Array ? pdf : drawnPdf(pdf));

/** Lines from the left margin, 14 pt apart, the first `down` points from the top of its page. */
export const text = (down: number, ...lines: readonly string[]): string[] => lines.map((l, k) => words(72, down + 14 * k, l, "F 11"));

export type Made = Extract<FromPdf, { readonly ok: true }> & { readonly lines: string[] };
/** A block as a line: an item with its list's number and its sign or number, a table a line a row. */
function linesOf(b: WordBlock): string[] {
  const said = (text: readonly InlineToken[]): string => renderMarked(text, []).replaceAll("\\", "");
  if (b.k === "table") return b.rows.map((r) => `| ${r.map((c) => said(c.text)).join(" | ")} |`);
  if (b.k === "row") return [b.cells.join(" ⇥ ")];
  if (b.k === "section") return [`== ${b.goesOn ? "goes on" : "next page"}`];
  if (b.k === "empty") return [];
  const before = { title: "Title: ", subtitle: "Subtitle: ", heading: b.k === "heading" ? `${"#".repeat(b.level)} ` : "", paragraph: "", item: b.k === "item" ? `${"  ".repeat(b.level)}(${b.list + 1}) ${b.bullet ? "•" : b.label} ` : "" };
  return [`${before[b.k]}${said(b.text)}`];
}
/** The text of a Word file made of this PDF, or of these pages. */
export async function wordOf(pdf: Uint8Array | readonly Ops[]): Promise<Made> {
  const read = await wordFromPdfBytes(bytesOf(pdf), pdfium, ENTROPY, { file: "Kiln.docx", source: "Kiln.pdf" });
  if (!read.ok) throw new Error(read.why);
  return { ...read, lines: read.blocks.flatMap(linesOf) };
}

/** The finished Word file and the answer of `ao new Kiln.docx --from Kiln.pdf`. */
export async function wordFile(pdf: Uint8Array | readonly Ops[]): Promise<{ readonly file: string; readonly bytes: Uint8Array; readonly said: string }> {
  const from = besides({ "Kiln.pdf": bytesOf(pdf) })["Kiln.pdf"] ?? "";
  const file = from.replace(/pdf$/u, "docx");
  const { exit, text: said } = await runAo(["new", file, "--from", from], { PATH: "" });
  if (exit !== 0) throw new Error(said);
  return { file, bytes: new Uint8Array(readFileSync(file)), said };
}

const KINDS = ["default", "first", "even"] as const;
/** Each header and footer of the Word file: its section, the pages it is on, and its words, a field in < >. */
export const headsIn = (m: Made): string[] =>
  m.finish.heads.flatMap((s, k) =>
    KINDS.flatMap((kind) =>
      (["head", "foot"] as const).flatMap((side) => {
        const lines = s[kind]?.[side]?.lines ?? [];
        const said = lines.map((l) => l.pieces.map((p) => p.text.map((t) => ("text" in t ? t.text : `<${t.field} ${t.shown}>`)).join("")).join(" ⇥ "));
        return said.length === 0 ? [] : [`${k + 1} ${kind} ${side}: ${said.join(" / ")}`];
      }),
    ),
  );
