// Every check box a viewer can tick is ticked by a save, and drawn ticked in every viewer. A box may name two looks
// besides Off, "☐" that draws nothing and "☒" that draws the tick, with no Off look, and PDFium reads the names' bytes
// in its own encoding: a save ticks the box under the look that draws the tick, never the blank one.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const BLANK = "#E2#98#90";
const MARKED = "#E2#98#92";
const box = (name: string, y: number, blank: number, marked: number): string =>
  `<< /FT /Btn /T (${name}) /TU (${name}) /V /Off /DV /Off /AS /Off /DA (0 0 0 rg /ZaDb 0 Tf) /MK << /CA (8) >> /Subtype /Widget /P 3 0 R /F 4 /Rect [300 ${y} 310 ${y + 10}] /AP << /N << /${BLANK} ${blank} 0 R /${MARKED} ${marked} 0 R >> >> >>`;
const LOOK = "/Type /XObject /Subtype /Form /BBox [0 0 10 10]";

/** A Letter page that prints two questions, each with a box whose looks are named by the box characters. */
const sheet = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 7 0 R] /NeedAppearances true /DR << /Font << /ZaDb 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 8 0 R >> >> /Annots [6 0 R 7 0 R] >>",
    stream(
      "",
      [
        "BT /F1 10 Tf 72 702 Td (Above the limit) Tj ET",
        "BT /F1 10 Tf 72 672 Td (Sampled twice) Tj ET",
        "0 0 0 RG 0.5 w 300 700 10 10 re 300 670 10 10 re S",
      ].join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats >>",
    box("Above", 700, 9, 10),
    box("Twice", 670, 11, 12),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    stream(LOOK, "/Tx BMC\nEMC"),
    stream(LOOK, "/Tx BMC\nq 0 0 0 RG 1 w 2 2 m 8 8 l 2 8 m 8 2 l S Q\nEMC"),
    stream(LOOK, "/Tx BMC\nEMC"),
    stream(LOOK, "/Tx BMC\nq 0 0 0 RG 1 w 2 2 m 8 8 l 2 8 m 8 2 l S Q\nEMC"),
  ]);

/** Each object's body as the file's last revision writes it. */
function objectsOf(file: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    out.set(Number(m[1]), m[2] ?? "");
  return out;
}

const NAME = "([^\\s/<>()[\\]]+)";
/** The name a key of `body` holds, its #xx escapes in capitals. */
const nameAt = (body: string, key: string): string | undefined =>
  new RegExp(`/${key}\\s*/${NAME}`, "u").exec(body)?.[1]?.toUpperCase();

/** The states a widget's /AP /N names, in capitals, each with its look's content. */
function looksOf(objects: ReadonlyMap<number, string>, body: string): Map<string, string> {
  const n = /\/N\s*<<([^>]*)>>/u.exec(body)?.[1] ?? "";
  const out = new Map<string, string>();
  for (const m of n.matchAll(new RegExp(`/${NAME}\\s+(\\d+)\\s+0\\s+R`, "gu"))) {
    const look = objects.get(Number(m[2])) ?? "";
    out.set(
      m[1]?.toUpperCase() ?? "",
      /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(look)?.[1] ?? "",
    );
  }
  return out;
}

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");
const lineOf = (file: string, words: string): string =>
  readFileSync(fieldsPath(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("{") && l.includes(words)) ?? "";

describe("a check box whose looks are two states besides Off, one blank", () => {
  it("is ticked by a save under the state that draws the tick, the only one besides Off", async () => {
    const file = written("Sheet.pdf", sheet());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const above = lineOf(file, "Above");
    expect(above).toMatch(/: unchecked$/u);
    const text = readFileSync(fieldsPath(file), "utf8");
    writeFileSync(fieldsPath(file), text.replace(above, above.replace(/unchecked$/u, "checked")));
    const said = await runAo(["save", file], {});
    expect(said.text).not.toMatch(/not written/iu);
    expect(said.exit).toBe(0);

    const objects = objectsOf(file);
    const body = objects.get(6) ?? "";
    expect(nameAt(body, "AS")).toBe(MARKED);
    expect(nameAt(body, "V")).toBe(MARKED);
    const looks = looksOf(objects, body);
    expect([...looks.keys()].filter((k) => k !== "OFF")).toEqual([MARKED]);
    expect(looks.get(MARKED)).toMatch(/\bS\b/u);
    // The other box was not written.
    expect(nameAt(objects.get(7) ?? "", "AS")).toBe("OFF");

    await runAo(["open", file], {});
    expect(lineOf(file, "Above")).toMatch(/: checked$/u);
    expect(lineOf(file, "twice")).toMatch(/: unchecked$/u);
  });
});
