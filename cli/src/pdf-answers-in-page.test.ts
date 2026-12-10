// An answer to a form with no fields is written into the page's content, in a marked section of ao's own, where ao
// reads it back as its place's value: a later save changes it or takes it out, and the old text leaves the file. On a
// file whose signature forbids a change to its pages' content, the answers stay notes typed onto the page, which keep
// the signature, and the receipt says so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { pageAnswers, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const rules = (ls: readonly (readonly [number, number, number, number])[]): string =>
  `0 0 0 RG 0.75 w ${ls.map(([a, b, c, d]) => `${a} ${b} m ${c} ${d} l S`).join(" ")}`;
const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;

/** A form with no fields: two ruled answer boxes, a row of four character boxes and a drawn tick square. */
const CONTENT = [
  rules([
    [72, 724, 432, 724],
    [72, 700, 432, 700],
    [72, 676, 432, 676],
    [72, 676, 72, 724],
    [172, 676, 172, 724],
    [432, 676, 432, 724],
    [72, 656, 252, 656],
    [72, 640, 252, 640],
    ...[72, 172, 192, 212, 232, 252].map((x) => [x, 640, x, 656] as const),
  ]),
  "150 520 9 9 re S",
  text(76, 708, "Family name"),
  text(76, 684, "Town"),
  text(76, 644, "Ref"),
  text(76, 522, "Member?"),
  text(163, 522, "Yes"),
].join("\n");

const HELVETICA =
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
const PAGE =
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>";
const FORM = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  PAGE,
  stream("", CONTENT),
  HELVETICA,
]);
/** The same form with usage rights that let a reader add notes but change nothing on the pages. */
const RIGHTS = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R /Perms << /UR3 6 0 R >> >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  PAGE,
  stream("", CONTENT),
  HELVETICA,
  "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Lane Office) /Reference [<< /Type /SigRef /TransformMethod /UR3 /TransformParams << /Type /TransformParams /Annots [/Create /Delete /Modify] /V /2.2 >> >>] /ByteRange [0 10 20 10] /Contents <00> >>",
]);

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");
const lineWith = (file: string, words: string): string =>
  readFileSync(fieldsPath(file), "utf8")
    .split("\n")
    .find((l) => l.startsWith("{") && l.includes(words)) ?? "";
function setValues(file: string, values: Readonly<Record<string, string>>): void {
  const out = readFileSync(fieldsPath(file), "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(values).find((w) => l.startsWith("{") && l.includes(w));
      return key === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${values[key] ?? ""}`;
    });
  writeFileSync(fieldsPath(file), out.join("\n"));
}
/** The text of each answer the saved file writes into its page. */
const answers = (file: string): string[] => pageAnswers(file).map((a) => a.text);

describe("an answer to a form with no fields", () => {
  it("is written into the page, as no note, and reads back as its place's value", async () => {
    const file = written("Form.pdf", FORM);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    setValues(file, {
      "Family name": "Vasterby",
      Town: "Brindlemoor",
      Ref: "QX27",
      "Member? · Yes": "checked",
    });
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(
      /Family name: "" → "Vasterby"; it is written into the page inside its printed box/u,
    );
    expect(printedNotes(file)).toEqual([]);
    expect(answers(file).sort()).toEqual(["Brindlemoor", "QX27", "Vasterby", "X"]);

    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lineWith(file, "Family name")).toMatch(/: Vasterby$/u);
    expect(lineWith(file, "Ref")).toMatch(/: QX27$/u);
    expect(lineWith(file, "Member? · Yes")).toMatch(/: checked$/u);
  });

  it("is changed or taken out by a later save, and the old text leaves the file", async () => {
    const file = written("Form.pdf", FORM);
    await runAo(["open", file], {});
    setValues(file, { "Family name": "Vasterby", Town: "Brindlemoor" });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    setValues(file, { "Family name": "Marrowfield", Town: "" });
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(/Family name: "Vasterby" → "Marrowfield"/u);
    expect(said.text).toMatch(/Town: "Brindlemoor" → ""; it is taken out of the page/u);
    expect(answers(file)).toEqual(["Marrowfield"]);
    const bytes = readFileSync(file, "latin1");
    expect(bytes).not.toContain("Vasterby");
    expect(bytes).not.toContain("Brindlemoor");
    await runAo(["open", file], {});
    expect(lineWith(file, "Family name")).toMatch(/: Marrowfield$/u);
    expect(lineWith(file, "Town")).toMatch(/\]:$/u);
  });

  it("stays a note typed onto the page where the file's signature forbids a change to its pages, and says so", async () => {
    const file = written("Rights.pdf", RIGHTS);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    setValues(file, { "Family name": "Vasterby" });
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(/Family name: "" → "Vasterby"; .*a note typed onto the page/u);
    expect(answers(file)).toEqual([]);
    expect(printedNotes(file).map((n) => n.text)).toEqual(["Vasterby"]);
    expect(readFileSync(file).subarray(0, RIGHTS.length).equals(Buffer.from(RIGHTS))).toBe(true);
  });

  it("wraps a long answer in a narrow box at words, never inside one", async () => {
    const value = "Noted: information, see p 4";
    const narrow = pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      PAGE,
      stream("", ["0 0 0 RG 0.75 w 190 560 44 60 re S", text(72, 586, "Remarks")].join("\n")),
      HELVETICA,
    ]);
    const file = written("Narrow.pdf", narrow);
    await runAo(["open", file], {});
    setValues(file, { Remarks: value });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    // The lines as drawn, in the page or, as a file an earlier ao wrote holds it, in a note typed on it.
    const typed = [...(printedNotes(file)[0]?.drawing ?? "").matchAll(/\((.*?)\) Tj/gu)];
    const runs = pageAnswers(file)[0]?.runs.map((r) => r.s) ?? typed.map((m) => m[1] ?? "");
    expect(runs.length).toBeGreaterThan(1);
    expect(runs.flatMap((r) => r.split(" "))).toEqual(value.split(" "));
  });
});
