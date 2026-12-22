// Word files with a table of contents for ao's tests, and a stand-in soffice that draws pages of the lines given, so
// a save lays the file out with no LibreOffice.
import { chmodSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { written } from "./files.ts";
import { pdfBytes, stream } from "./pdf-bytes.ts";
import { mainXml, withStyles } from "./word.ts";

export const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${run(text)}</w:p>`;
export const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const TABS = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>';
/** Word's own instruction for an automatic table. */
export const WORD_TOC = ' TOC \\o "1-3" \\h \\z \\u ';
export const begin = (instr: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r>${fld("separate")}`;
export const PAGE_BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
export const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';

/** An entry, [level, words, page]; page "" for none. */
export type Line = readonly [number, string, string];

/**
 * A table of contents of `entries` under `instr`: its begin in the first one's paragraph, its end in the last's, or
 * with `end`, in a paragraph of its own after them, `end` the runs after it there.
 */
export function toc(entries: readonly Line[], instr: string = WORD_TOC, end?: string): string {
  const lines = entries.map(([level, words, page], k) => {
    const shown =
      page === ""
        ? run(words)
        : `<w:r><w:t xml:space="preserve">${words}</w:t><w:tab/><w:t>${page}</w:t></w:r>`;
    const head = k === 0 ? begin(instr) : "";
    const tail = k === entries.length - 1 && end === undefined ? fld("end") : "";
    return `<w:p><w:pPr><w:pStyle w:val="TOC${level}"/>${TABS}</w:pPr>${head}${shown}${tail}</w:p>`;
  });
  return `${lines.join("")}${end === undefined ? "" : `<w:p>${fld("end")}${end}</w:p>`}`;
}

/** A block content control of these paragraphs. */
export const control = (tag: string, ...paras: readonly string[]): string =>
  `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${paras.join("")}</w:sdtContent></w:sdt>`;

/** A table of one column, a row a cell of these paragraphs each. */
export const table = (...cells: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${cells
    .map((c) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${c}</w:tc></w:tr>`)
    .join("")}</w:tbl>`;

/** The file on disk given Word's "toc 1" to "toc 3" styles, and its "TOC Heading": Heading 1 as body text. */
export function withTocStyles(file: string): string {
  withStyles(
    file,
    [1, 2, 3]
      .map(
        (k) =>
          `<w:style w:type="paragraph" w:styleId="TOC${k}"><w:name w:val="toc ${k}"/><w:basedOn w:val="Normal"/></w:style>`,
      )
      .join("") +
      '<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>',
  );
  return file;
}

/** The entries the folder shows, as each line's field reads: "Summary⇥3". */
export const entriesOf = (lines: readonly string[]): string[] =>
  lines.flatMap((l) => {
    const m = /⟦field TOC: "(.*)"⟧/u.exec(l);
    return m === null ? [] : [m[1] ?? ""];
  });

const PARA = /<w:p>(?:(?!<\/w:p>).)*<\/w:p>/gsu;

/** The entries in this markup of a table of contents: each one's level and text, its tab as ⇥. */
const entriesIn = (xml: string): string[] =>
  [...xml.matchAll(PARA)].flatMap(([p]) => {
    const level = /<w:pStyle w:val="TOC(\d)"\/>/u.exec(p)?.[1];
    if (level === undefined) return [];
    const runs = [...p.replace(/<w:pPr>.*?<\/w:pPr>/su, "").matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/gu)];
    return [`${level} ${runs.map((t) => t[1] ?? "⇥").join("")}`];
  });

/** The paragraphs left where those whose mark is `gone` go, and the runs in a `w:<gone>` with them. */
const without = (gone: "ins" | "del", xml: string): string =>
  xml
    .replace(PARA, (p) => (new RegExp(`<w:rPr><w:${gone} [^>]*/></w:rPr></w:pPr>`, "u").test(p) ? "" : p))
    .replace(new RegExp(`<w:${gone} [^>]*[^/]>.*?</w:${gone}>`, "gsu"), "");

/** The table of contents in the main part once every tracked change is taken: each entry's level and text. */
export const acceptedEntries = (file: string): string[] => entriesIn(without("del", mainXml(file)));

/** The same once every tracked change is refused. */
export const refusedEntries = (file: string): string[] =>
  entriesIn(without("ins", mainXml(file)).replace(/w:delText/gu, "w:t"));

/** The table of contents in the main part as it is once its tracked changes are taken. */
export const writtenEntries: (file: string) => string[] = acceptedEntries;

const esc = (s: string): string => s.replace(/[\\()]/gu, (c) => `\\${c}`);

/** A PDF whose pages draw these lines of text, one under the other; a tab parts words side by side at one height. */
export const textPdf = (pages: readonly (readonly string[])[]): Uint8Array =>
  contentPdf(
    pages.map((lines) =>
      lines
        .flatMap((l, k) =>
          l
            .split("\t")
            .map((w, j) => `BT /F1 12 Tf ${72 + 240 * j} ${770 - 20 * k} Td (${esc(w)}) Tj ET`),
        )
        .join("\n"),
    ),
  );

/** A PDF of pages of these contents, which set Helvetica as F1, on pages of `media`, their width and height in points. */
export function contentPdf(pages: readonly string[], media = "595 842"): Uint8Array {
  const kids = pages.map((_, i) => `${4 + 2 * i} 0 R`).join(" ");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${kids}] /Count ${pages.length} >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...pages.flatMap((content, i) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${media}] /Resources << /Font << /F1 3 0 R >> >> /Contents ${5 + 2 * i} 0 R >>`,
      stream("", content),
    ]),
  ]);
}

/** ao's environment with a stand-in soffice that converts any file to pages of these lines. */
export const drawing = (pages: readonly (readonly string[])[]): Record<string, string> =>
  drawingPdf(textPdf(pages));

/** ao's environment with a stand-in soffice that converts any file to this PDF. */
export const drawingPdf = (bytes: Uint8Array): Record<string, string> => drawingInTurn([bytes]);

/** The same that converts the first file it is given to the first of these PDFs, the next to the second, and on. */
export function drawingInTurn(files: readonly Uint8Array[]): Record<string, string> {
  const pdfs = files.map((bytes, k) => written(`pages${k}.pdf`, bytes));
  const soffice = join(dirname(pdfs[0] ?? ""), "soffice");
  const pick = pdfs.map((pdf, k) => `${k === pdfs.length - 1 ? "*" : k}) pdf="${pdf}";;`).join(" ");
  writeFileSync(
    soffice,
    `#!/bin/sh\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done\n[ -n "$out" ] || exit 0\nb=$(basename "$last")\nturn=$(cat "$0.turn" 2>/dev/null || echo 0)\necho $((turn + 1)) > "$0.turn"\ncase $turn in ${pick} esac\nmkdir -p "$out" && cp "$pdf" "$out/\${b%.*}.pdf"\n`,
  );
  chmodSync(soffice, 0o755);
  return { PATH: process.env["PATH"] ?? "", SOFFICE: soffice };
}
