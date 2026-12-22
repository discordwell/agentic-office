// All of a person's marks go with `remove notes by "Name"`, whatever they are: words struck out, a caret, a drawing, a
// shape, a stamp and an attached file as much as a note, each named in the receipt with its place, and with its words
// where it holds some. Another person's marks stay.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { lineY, notedPdf, notesOn, sticky } from "./testing/noted-pdf.ts";

afterEach(removeCopies);

const BY = "Nettie Voss";
const at = (kind: string, rect: string, more = ""): string => `/Subtype /${kind} /Rect [${rect}] /T (${BY}) /F 4 ${more}`;
const struck = `72 ${lineY(0) + 12} 138 ${lineY(0) + 12} 72 ${lineY(0) - 3} 138 ${lineY(0) - 3}`;

const plan = (): Uint8Array =>
  notedPdf([
    {
      lines: ["The towpath floods every winter.", "The bridge is closed on Sundays."],
      notes: [
        at("StrikeOut", `72 ${lineY(0) - 3} 138 ${lineY(0) + 12}`, `/QuadPoints [${struck}] /C [1 0 0]`),
        at("Caret", `158 ${lineY(0) - 4} 164 ${lineY(0) + 4}`, "/Contents (often)"),
        at("Ink", "300 500 360 540", "/InkList [[300 500 330 540 360 500]] /C [1 0 0]"),
        at("Square", "72 400 200 440", "/C [0 0 1]"),
        at("Stamp", "400 400 500 440", "/Name /Draft"),
        at("FileAttachment", "540 300 560 320", "/Contents (Survey photo)"),
        at("Highlight", `72 ${lineY(1) - 3} 130 ${lineY(1) + 12}`, `/QuadPoints [72 ${lineY(1) + 12} 130 ${lineY(1) + 12} 72 ${lineY(1) - 3} 130 ${lineY(1) - 3}] /C [1 1 0]`),
        sticky({ y: 600, by: BY, text: "Since when?" }),
        sticky({ y: 560, by: "Osk Ketteridge", text: "Every week." }),
      ],
    },
  ]);

it("removes every mark signed with a name, and names each", async () => {
  const file = written("Towpath.pdf", plan());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(notes, `${readFileSync(notes, "utf8")}remove notes by "${BY}"\n`);
  const said = await runAo(["save", file], {});
  const told = said.text.split("\n").flatMap((l) => /(an? [a-z ]+) removed on page 1(.*)$/u.exec(l)?.slice(1).join("|") ?? []);
  expect({ exit: said.exit, told: told.map((l) => l.trim()).toSorted(), left: notesOn(file, 1).map((n) => n.key("Contents")) }).toEqual({
    exit: 0,
    told: [
      `a caret|, ${BY}'s: "often"`,
      `a drawing|, ${BY}'s`,
      `a highlight|, on "The bridge", ${BY}'s`,
      `a note|, ${BY}'s: "Since when?"`,
      `a shape|, ${BY}'s`,
      `a stamp|, ${BY}'s`,
      `a strikeout|, on "The towpath", ${BY}'s`,
      `an attached file|, ${BY}'s: "Survey photo"`,
    ].toSorted(),
    left: ["(Every week.)"],
  });
});

it("names whose the notes are where a name to remove signs none", async () => {
  const file = written("Towpath.pdf", plan());
  await runAo(["open", file], {});
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(notes, `${readFileSync(notes, "utf8")}remove notes by "Nettie"\n`);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(1);
  expect(said.text).toContain(`no note is signed "Nettie": they are signed "${BY}" and "Osk Ketteridge"`);
});
