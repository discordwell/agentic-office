// Every answer ao wrote reads back, and no line says more than the save did. An answer in the page that a signature
// added later covers is neither changed nor taken out: its line is refused with why, and the rest of the save is
// written. A form that gains a field still lists the answers in its pages. A value no answer's font draws is told only
// what a value can do. An answer an earlier ao typed onto the page is changed in place by a printed line on its place,
// so it prints once, and its receipt names that line; taking one out never says the notes are unchanged.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { appended, lastBody, pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { addNotes, pageAnswers, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const rules = (ls: readonly (readonly [number, number, number, number])[]): string =>
  `0 0 0 RG 0.75 w ${ls.map(([a, b, c, d]) => `${a} ${b} m ${c} ${d} l S`).join(" ")}`;
const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;

/** A form with no fields: two ruled answer boxes and a row of four character boxes. */
const FORM = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
  stream(
    "",
    [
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
      text(76, 708, "Family name"),
      text(76, 684, "Town"),
      text(76, 644, "Ref"),
    ].join("\n"),
  ),
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
]);
const UR3 =
  "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Lane Office) /Reference [<< /Type /SigRef /TransformMethod /UR3 /TransformParams << /Type /TransformParams /Annots [/Create /Delete /Modify] /V /2.2 >> >>] /ByteRange [0 10 20 10] /Contents <00> >>";
/** The file given usage rights that let a reader add notes and change nothing on its pages, as a signing tool does. */
const withRights = (bytes: Uint8Array): Uint8Array =>
  appended(bytes, [
    [1, "<< /Type /Catalog /Pages 2 0 R /Perms << /UR3 90 0 R >> >>"],
    [90, UR3],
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
const answers = (file: string): string[] => pageAnswers(file).map((a) => a.text);

/** FORM with `values` written into its page by a save, as bytes. */
async function answered(values: Readonly<Record<string, string>>): Promise<Uint8Array> {
  const file = written("Form.pdf", FORM);
  await runAo(["open", file], {});
  setValues(file, values);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return new Uint8Array(readFileSync(file));
}

describe("an answer in the page that a signature added later covers", () => {
  it("is neither changed nor taken out: its line is refused with why, and the rest of the save is written", async () => {
    const signed = withRights(await answered({ "Family name": "Vasterby", Town: "Brindlemoor" }));
    const file = written("Signed.pdf", signed);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    setValues(file, { "Family name": "Marrowfield", Town: "", Ref: "QX27" });
    const said = (await runAo(["save", file], {})).text;
    expect(said).toMatch(
      /Family name: is an answer written into the page's content.*signature covers it/u,
    );
    expect(said).toMatch(
      /Town: is an answer written into the page's content.*signature covers it/u,
    );
    expect(said).not.toMatch(/taken out of the page/u);
    expect(answers(file).sort()).toEqual(["Brindlemoor", "Vasterby"]);
    expect(printedNotes(file).map((n) => n.text)).toEqual(["QX27"]);
    expect(readFileSync(file).subarray(0, signed.length).equals(Buffer.from(signed))).toBe(true);
    // Read afresh: the folder keeps a refused line as it was written, to fix.
    const again = written("Again.pdf", new Uint8Array(readFileSync(file)));
    await runAo(["open", again], {});
    expect(lineWith(again, "Family name")).toMatch(/: Vasterby$/u);
  });
});

describe("a form that gains a field after it was answered", () => {
  /** The answered form with a text field added on its page by another tool. */
  async function gained(rect: string): Promise<Uint8Array> {
    const bytes = await answered({ "Family name": "Vasterby", Town: "Brindlemoor" });
    const page = lastBody(bytes, 3).replace(/>>\s*$/u, "/Annots [91 0 R] >>");
    return appended(bytes, [
      [
        1,
        "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [91 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 92 0 R >> >> >> >>",
      ],
      [3, page],
      [
        91,
        `<< /Type /Annot /Subtype /Widget /FT /Tx /T (Date signed) /Rect [${rect}] /P 3 0 R /F 4 /DA (/Helv 10 Tf 0 g) /MK << /BC [0 0 0] >> >>`,
      ],
      [92, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"],
    ]);
  }

  it("lists its field and the answers in its page, which a save changes and takes out", async () => {
    const file = written("Gained.pdf", await gained("400 100 550 120"));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lineWith(file, "Date signed")).toMatch(/:$/u);
    expect(lineWith(file, "Family name")).toMatch(/: Vasterby$/u);
    expect(lineWith(file, "Town")).toMatch(/: Brindlemoor$/u);
    setValues(file, { "Family name": "Marrowfield", Town: "" });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(answers(file)).toEqual(["Marrowfield"]);
    await runAo(["open", file], {});
    expect(lineWith(file, "Family name")).toMatch(/: Marrowfield$/u);
  });

  it("lists an answer whose place has become a field, as a line a save changes", async () => {
    const file = written("Gained.pdf", await gained("172 700 432 724"));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(lineWith(file, "Family name [printed box]")).toMatch(/: Vasterby$/u);
    setValues(file, { "Family name [printed box]": "Marrowfield" });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(answers(file).sort()).toEqual(["Brindlemoor", "Marrowfield"]);
  });
});

describe("a value of a printed place", () => {
  it("that its font cannot draw is told to leave those characters out, not to make a note", async () => {
    const file = written("Form.pdf", FORM);
    await runAo(["open", file], {});
    setValues(file, { Town: "Łąkomir" });
    const said = (await runAo(["save", file], {})).text;
    expect(said).toMatch(/Town: holds "Ł", "ą", which an answer's font cannot draw/u);
    expect(said).not.toMatch(/a note without printed/u);
  });

  /** FORM answered as a note typed onto the page, as an earlier ao and a signed file write it, then the rights gone. */
  async function typed(): Promise<string> {
    const file = written("Rights.pdf", withRights(FORM));
    await runAo(["open", file], {});
    setValues(file, { "Family name": "Vasterby", Town: "Brindlemoor" });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const bytes = appended(new Uint8Array(readFileSync(file)), [
      [1, "<< /Type /Catalog /Pages 2 0 R >>"],
    ]);
    const out = written("Typed.pdf", bytes);
    expect((await runAo(["open", out], {})).exit).toBe(0);
    expect(
      printedNotes(out)
        .map((n) => n.text)
        .sort(),
    ).toEqual(["Brindlemoor", "Vasterby"]);
    return out;
  }

  it("a printed line on a place an earlier ao typed an answer in changes that answer, printed once", async () => {
    const file = await typed();
    const place = /^\{([^}]+)\}/u.exec(lineWith(file, "Family name"))?.[1] ?? "";
    addNotes(file, [`printed on {${place}}: Marrowfield`]);
    const said = (await runAo(["save", file], {})).text;
    expect(said).toMatch(/notes\.md line \d+ Family name: "Vasterby" → "Marrowfield"/u);
    expect(
      printedNotes(file)
        .map((n) => n.text)
        .sort(),
    ).toEqual(["Brindlemoor", "Marrowfield"]);
    expect(answers(file)).toEqual([]);
  });

  it("an answer an earlier ao typed, taken out, is not said to leave the notes unchanged", async () => {
    const file = await typed();
    setValues(file, { Town: "" });
    const said = (await runAo(["save", file], {})).text;
    expect(said).toMatch(/Town: "Brindlemoor" → ""/u);
    expect(said).not.toMatch(/Proven unchanged:[^\n]*the notes/u);
    expect(printedNotes(file).map((n) => n.text)).toEqual(["Vasterby"]);
  });
});
