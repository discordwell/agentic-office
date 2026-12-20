// A form a word processor exports asks each viewer to draw its fields (/NeedAppearances) and holds a drop-down's
// options as UTF-16. Poppler (Evince, Okular, pdftoppm) then finds the chosen option by the bytes of /V and draws no
// word when they differ from its /Opt entry's: a save writes a chosen option in the bytes its /Opt entry holds.
// A key such as /R#65ct holds one letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const hex = (bytes: readonly number[]): string =>
  bytes.map((b) => b.toString(16).toUpperCase().padStart(2, "0")).join("");
/** A text string's UTF-16BE bytes with the byte order mark. */
const utf16 = (s: string): number[] => [
  0xfe,
  0xff,
  ...[...s].flatMap((c) => [c.charCodeAt(0) >> 8, c.charCodeAt(0) & 0xff]),
];
const u16 = (s: string): string => `<${hex(utf16(s))}>`;

const OPTIONS = ["None yet.", "Quince", "Damson", "Medlar"];
const LOOK = "/Type /XObject /Sub#74ype /Form";

/**
 * A page that asks two things, as a word processor exports a form: a tick box whose looks draw by themselves, and a
 * drop-down whose options and value are UTF-16 and whose look draws nothing.
 */
const sheet = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R 8 0 R] /NeedAppearances true /DR << /Font << /ZaDb 5 0 R /Helv 6 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> >> /Annots [7 0 R 8 0 R] >>",
    stream(
      "",
      [
        "BT /F1 14 Tf 72 740 Td (Picking sheet) Tj ET",
        "BT /F1 10 Tf 72 702 Td (Hedge cut?) Tj ET",
        "BT /F1 10 Tf 72 672 Td (Fruit picked:) Tj ET",
      ].join("\n"),
    ),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /ZapfDingbats >>",
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /FT /Btn /T (hedge) /TU (Hedge cut?) /V /Off /AS /Off /DA (0 g /ZaDb 0 Tf) /MK << /CA (4) >> /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [200 700 210 710] /AP << /N << /Off 9 0 R /Yes 10 0 R >> >> >>",
    `<< /FT /Ch /Ff 131072 /T (fruit) /TU (Fruit picked) /V ${u16("None yet.")} /Opt [${OPTIONS.map(u16).join(" ")}] /DA (0 g /Helv 10 Tf) /Sub#74ype /Widget /P 3 0 R /F 4 /R#65ct [200 668 320 682] /AP << /N 11 0 R >> >>`,
    stream(`${LOOK} /BBox [0 0 10 10]`, "/Tx BMC\nEMC"),
    stream(
      `${LOOK} /BBox [0 0 10 10] /Resources << /Font << /ZaDb 5 0 R >> >>`,
      "q BT 0 g /ZaDb 8 Tf 1.5 2 Td (4) Tj ET Q",
    ),
    stream(`${LOOK} /BBox [0 0 120 14]`, "/Tx BMC\nEMC"),
  ]);

const ESCAPES: Readonly<Record<string, number>> = { n: 10, r: 13, t: 9, b: 8, f: 12 };

/** A literal string's bytes, from just after its "(" to its closing ")". */
function literal(s: string, from: number): number[] {
  const out: number[] = [];
  let depth = 1;
  for (let i = from; i < s.length; i++) {
    const c = s[i] ?? "";
    if (c === "\\") {
      const e = s[++i] ?? "";
      const octal = /^[0-7]{1,3}/u.exec(s.slice(i, i + 3))?.[0];
      if (octal !== undefined) {
        out.push(Number.parseInt(octal, 8) & 0xff);
        i += octal.length - 1;
      } else if (e === "\r" || e === "\n") {
        if (e === "\r" && s[i + 1] === "\n") i++;
      } else out.push(ESCAPES[e] ?? e.charCodeAt(0));
      continue;
    }
    if (c === "(") depth++;
    if (c === ")" && --depth === 0) return out;
    out.push(c.charCodeAt(0));
  }
  return out;
}

/** The bytes of the string that starts at `at` in a body read as Latin-1, hex or literal. */
function stringBytes(body: string, at: number): number[] {
  if (body[at] === "<") {
    const digits = body.slice(at + 1, body.indexOf(">", at)).replace(/\s/gu, "");
    return (digits.match(/../gu) ?? []).map((h) => Number.parseInt(h, 16));
  }
  return literal(body, at + 1);
}

/** The bytes of the string a key of `body` holds. */
const keyString = (body: string, key: string): number[] => {
  const m = new RegExp(`/${key}\\s*(?=[<(])`, "u").exec(body);
  return m === null ? [] : stringBytes(body, m.index + m[0].length);
};

/** The bytes of each string in the array a key of `body` holds. */
function keyStrings(body: string, key: string): number[][] {
  const m = new RegExp(`/${key}\\s*\\[`, "u").exec(body);
  const out: number[][] = [];
  if (m === null) return out;
  let i = m.index + m[0].length;
  while (i < body.length && body[i] !== "]") {
    if (body[i] === "<" || body[i] === "(") {
      out.push(stringBytes(body, i));
      i = body[i] === "<" ? body.indexOf(">", i) + 1 : i + 1 + literalLength(body, i + 1);
    } else i++;
  }
  return out;
}

/** How many characters a literal string takes from just after its "(" through its ")". */
function literalLength(s: string, from: number): number {
  let depth = 1;
  for (let i = from; i < s.length; i++) {
    if (s[i] === "\\") i++;
    else if (s[i] === "(") depth++;
    else if (s[i] === ")" && --depth === 0) return i - from + 1;
  }
  return s.length - from;
}

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

/** fields.md with the box ticked and the drop-down set to `fruit`. */
function fill(file: string, fruit: string): void {
  const text = readFileSync(fieldsPath(file), "utf8");
  const next = text
    .replace(/^(\{\w+\} Hedge cut\?: )unchecked$/mu, "$1checked")
    .replace(/^(\{\w+\} Fruit picked: \[one of: [^\n]*\]: ).*$/mu, `$1${fruit}`);
  expect(next).not.toBe(text);
  writeFileSync(fieldsPath(file), next);
}

describe("a drop-down whose options are UTF-16, on a form that asks viewers to draw its fields", () => {
  it("is saved with the chosen option in the bytes its /Opt entry holds", async () => {
    const file = written("Picking.pdf", sheet());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    fill(file, "Damson");
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(/Saved/u);

    const body = lastBody(readFileSync(file), 8);
    expect(keyStrings(body, "Opt")[2]).toEqual(utf16("Damson"));
    expect(keyString(body, "V")).toEqual(utf16("Damson"));
  });
});
