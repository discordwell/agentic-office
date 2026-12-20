// Another person's note is theirs: deleting its line removes nothing, and the receipt names the line that does,
// `remove {anchor}`, or `remove notes by "Name"` for every note signed with that name. Such a line removes the note,
// its replies only with it, names each removed note by its author and first words, and the file is written whole,
// so the removed text is in it no more. A key such as /R#65ct holds one letter as # and its hex code, which a reader
// reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const CLIENT = "Orla Tenpenny";
const BINDERY = "Wendel Pask (Bindery)";

/** A sticky note by `by`: its text, its height on the page, and the note it answers. */
const note = (by: string, text: string, y: number, answers: number | null): string =>
  `<< /Type /Ann#6Ft /Sub#74ype /Text /R#65ct [500 ${y} 520 ${y + 20}] /T (${by}) /Contents (${text}) /M (D:20261101090000Z) /NM (theirs-${y}) /P 3 0 R${answers === null ? "" : ` /IRT ${answers} 0 R`} >>`;

const leaflet = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Ann#6Fts [6 0 R 7 0 R 8 0 R] >>",
    stream("", "0 g BT /F1 12 Tf 72 700 Td (Spring opening hours at the mill) Tj ET"),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica >>",
    note(CLIENT, "Say the mill opens at ten.", 700, null),
    note(BINDERY, "Agreed, changed for the next run.", 660, 6),
    note(BINDERY, "Bindery only: trim marks still off.", 620, null),
  ]);

const notesOf = (file: string): string => join(`${file}.ao`, "notes.md");
const lineOf = (file: string, words: string): string =>
  readFileSync(notesOf(file), "utf8")
    .split("\n")
    .find((l) => l.includes(words)) ?? "";
const anchorOf = (line: string): string => /^\{(\w+)\}/u.exec(line)?.[1] ?? "";

it("keeps another's note whose line is deleted, and names the line that removes it", async () => {
  const file = written("Leaflet.pdf", leaflet());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const line = lineOf(file, "trim marks");
  writeFileSync(notesOf(file), readFileSync(notesOf(file), "utf8").replace(`${line}\n`, ""));
  const said = (await runAo(["save", file], {})).text;
  expect(said).toContain(`write \`remove {${anchorOf(line)}}\`, or \`remove notes by "${BINDERY}"\``);
  expect(readFileSync(file, "latin1")).toContain("trim marks still off");
});

it("removes every note signed with a name when a line asks, and writes the file whole", async () => {
  const file = written("Leaflet.pdf", leaflet());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  writeFileSync(notesOf(file), `${readFileSync(notesOf(file), "utf8")}remove notes by "${BINDERY}"\n`);
  const said = (await runAo(["save", file], {})).text;
  expect(said).toMatch(/^Saved Leaflet\.pdf: 2 notes, with the file written whole/u);
  expect(said).toContain(`a note removed on page 1, ${BINDERY}'s: "Bindery only: trim marks still off."`);
  const bytes = readFileSync(file, "latin1");
  expect({
    trim: bytes.includes("trim marks"),
    reply: bytes.includes("Agreed, changed"),
    client: bytes.includes("Say the mill opens at ten."),
  }).toEqual({ trim: false, reply: false, client: true });
});

it("keeps another's note whose reply would be left answering nothing", async () => {
  const file = written("Leaflet.pdf", leaflet());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const first = anchorOf(lineOf(file, "opens at ten"));
  const reply = anchorOf(lineOf(file, "Agreed, changed"));
  writeFileSync(notesOf(file), `${readFileSync(notesOf(file), "utf8")}remove {${first}}\n`);
  const said = (await runAo(["save", file], {})).text;
  expect(said).toContain(`its replies {${reply}} would answer no note: remove them too, \`remove {${reply}}\``);
  expect(readFileSync(file, "latin1")).toContain("Say the mill opens at ten.");
});
