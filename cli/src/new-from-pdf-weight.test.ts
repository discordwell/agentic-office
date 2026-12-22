// ao new <file.docx> --from <file.pdf>, a PDF whose fonts say their stems wrong, as TeX's do: its regular face thicker
// than its bold one. The text is regular, its short lines are no headings, and the heading and a term are bold as the
// fonts' names say.
import { readFileSync } from "node:fs";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterAll(removeCopies);

/** A page of one font a name in `fonts`, each with the stems it says, every letter half as wide as it is high. */
const page = (fonts: Readonly<Record<string, readonly [name: string, stem: number]>>, ops: readonly string[]): Uint8Array => {
  const named = Object.entries(fonts);
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << ${named.map(([k], n) => `/${k} ${5 + 2 * n} 0 R`).join(" ")} >> >> >>`,
    stream("", ops.join("\n")),
    ...named.flatMap(([, [name, stem]], n) => [
      `<< /Type /Font /Subtype /Type1 /BaseFont /${name} /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [${Array.from({ length: 95 }, () => 500).join(" ")}] /FontDescriptor ${6 + 2 * n} 0 R >>`,
      `<< /Type /FontDescriptor /FontName /${name} /Flags 32 /FontBBox [0 -200 500 800] /ItalicAngle 0 /Ascent 700 /Descent -200 /CapHeight 700 /StemV ${stem} >>`,
    ]),
  ]);
};

it("text in a regular font whose stems are said thick is regular, its short lines no headings", async () => {
  const pdf = written(
    "tides.pdf",
    page({ R: ["ABCDEF+SFRM1000", 151], X: ["ABCDEF+SFBX1440", 83], O: ["DejaVuSans-Oblique", 122] }, [
      words(72, 56, "Ferry notes", "X 17"),
      words(72, 86, "1 The spring tides", "X 14"),
      words(72, 110, "The water stands highest two days after the new moon, and the ferry then", "R 10"),
      words(72, 122, "leaves from the upper step. A", "R 10"),
      words(222, 122, "neap tide", "X 10"),
      words(272, 122, "is the lowest of the month.", "R 10"),
      words(72, 146, "There is no ferry at night.", "R 10"),
      words(72, 170, "Ask the master of the ferry.", "O 10"),
      words(72, 194, "The upper step is dry at every tide of the year but for one or two of them", "R 10"),
      words(72, 206, "in March, when the wind stands in the west for some days.", "R 10"),
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const lines = readFileSync(`${docx}.ao/body.md`, "utf8").split("\n").flatMap((l) => /^\{\w+\} (?:\[(?!Title)[^\]]*\] )?(.*)$/u.exec(l)?.[1] ?? []);
  expect(lines).toEqual([
    "[Title] Ferry notes",
    "# 1 The spring tides",
    "The water stands highest two days after the new moon, and the ferry then leaves from the upper step. A **neap tide** is the lowest of the month.",
    "There is no ferry at night.",
    "*Ask the master of the ferry.*",
    "The upper step is dry at every tide of the year but for one or two of them in March, when the wind stands in the west for some days.",
  ]);
}, 120_000);
