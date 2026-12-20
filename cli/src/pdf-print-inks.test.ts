// A printed note may name its colour: `printed in blue on ...` prints its text in blue, so each group a reader acts
// on (a person, an action) can have its own; a line that names none prints in red, as before, which stays for
// warnings. Every ink reads clear on white paper, and a note whose text changes keeps its ink.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const LINES = [
  "Sign on the line below for the landlord.",
  "Date the form on the line below.",
  "Initial each page in its lower corner.",
  "Witness the signature on this page.",
  "Return the form within two weeks.",
  "This page is not for signing.",
];

/** A Letter page of LINES in Helvetica, room to their right for notes. */
const pack = (): Uint8Array =>
  letterPage(LINES.map((l, i) => `0 g BT /F1 10 Tf 72 ${700 - 40 * i} Td (${l}) Tj ET`));

type Rgb = readonly [number, number, number];

/** A colour operator's components as red, green and blue: "0.8 0 0 rg", or a grey's "0 g". */
function rgbOf(colour: string): Rgb {
  const n = colour.trim().split(/\s+/u).slice(0, -1).map(Number);
  return n.length === 1 ? [n[0] ?? 0, n[0] ?? 0, n[0] ?? 0] : [n[0] ?? 0, n[1] ?? 0, n[2] ?? 0];
}

/** The hue a reader names: the strongest component, when one is. */
function hue(colour: string): string {
  const [r, g, b] = rgbOf(colour);
  if (b > r && b > g) return "blue";
  if (g > r && g > b) return "green";
  return r > g && r > b ? "red" : "other";
}

/** Contrast against white paper, as WCAG 2 measures it; 4.5 to 1 is its least for body text. */
function contrast(colour: string): number {
  const lin = (c: number): number => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
  const [r, g, b] = rgbOf(colour).map(lin);
  return 1.05 / (0.2126 * (r ?? 0) + 0.7152 * (g ?? 0) + 0.0722 * (b ?? 0) + 0.05);
}

/** The colour each printed note's text is set in, by its text. */
const colours = (file: string): Map<string, string> =>
  new Map(printedNotes(file).map((n) => [n.text, n.colour]));

it("prints each note in the ink its line names, red when it names none, each clear on white", async () => {
  const file = written("Pack.pdf", pack());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [
    'printed in blue on page 1 "Sign on the line": Ann: sign here.',
    'printed in blue on page 1 "Date the form": Ann: date it.',
    'printed in green on page 1 "Initial each page": Ola: initial here.',
    'printed in purple on page 1 "Witness the signature": Pim: witness.',
    'printed in orange on page 1 "Return the form": Post it back.',
    'printed on page 1 "not for signing": Do not sign this page.',
  ]);
  const saved = await runAo(["save", file], {});
  const c = colours(file);
  expect({ exit: saved.exit, notes: c.size }).toEqual({ exit: 0, notes: 6 });
  const of = (text: string): string => c.get(text) ?? "";
  expect({
    blue: hue(of("Ann: sign here.")),
    green: hue(of("Ola: initial here.")),
    red: hue(of("Do not sign this page.")),
  }).toEqual({ blue: "blue", green: "green", red: "red" });
  // One person's notes share one ink; each ink differs from the others and from the default red.
  expect(of("Ann: date it.")).toBe(of("Ann: sign here."));
  const inks = [...new Set(c.values())];
  expect(inks.length).toBe(5);
  expect(inks.filter((ink) => contrast(ink) < 4.5)).toEqual([]);
  // The drawing prints in the ink its /DA names.
  for (const n of printedNotes(file)) expect(n.drawing).toContain(n.colour);
});

it("keeps a note's ink when its text changes", async () => {
  const file = written("Pack.pdf", pack());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, ['printed in green on page 1 "Initial each page": Ola: initial here.']);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(
    notes,
    readFileSync(notes, "utf8").replace("Ola: initial here.", "Ola: initial every page."),
  );
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(hue(colours(file).get("Ola: initial every page.") ?? "")).toBe("green");
});

it("prints a note that names no ink in blue, reads each note back in its ink, and says a changed ink", async () => {
  const file = written("Pack.pdf", pack());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [
    'printed on page 1 "Sign on the line": Sign here.',
    'printed in red on page 1 "not for signing": Do not sign this page.',
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const notes = join(`${file}.ao`, "notes.md");
  const lineOf = (text: string): string =>
    readFileSync(notes, "utf8")
      .split("\n")
      .find((l) => l.endsWith(text)) ?? "";
  expect({
    plain: hue(colours(file).get("Sign here.") ?? ""),
    read: lineOf("Sign here.").includes("printed note in blue on"),
    red: lineOf("Do not sign this page.").includes("printed note in red on"),
  }).toEqual({ plain: "blue", read: true, red: true });
  writeFileSync(notes, readFileSync(notes, "utf8").replace("printed note in blue on", "printed note in green on"));
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toMatch(/nothing new/u);
  expect(saved.text).toMatch(/a printed note changed on page 1, on "Sign on the line"; now in green, not blue/u);
  expect(hue(colours(file).get("Sign here.") ?? "")).toBe("green");
});
