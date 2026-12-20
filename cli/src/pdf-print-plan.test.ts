// A printed note about a name in a plan's room stays in that room. Where the room has a place for it, it prints there;
// where it has none, the note is refused with the room there is, never printed in the room beside it. A note is broken
// into lines at its spaces only: a word or code wider than the room leaves the note no room there. Outside its room a
// note takes the best place beside its line that lies in no other room, whatever its length, and a place more than
// half an inch off is flagged with how far it is.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** A plan from x 100 to 400 and y 300 to 500 in the page's space, cut in a room 50 wide and two wider ones. */
const PLAN = letterPage([
  "0 0 0 RG 1 w 100 300 300 200 re S",
  "0 0 0 RG 1 w 150 300 m 150 500 l S 260 300 m 260 500 l S",
  "BT /F1 8 Tf 106 460 Td (Dovecote) Tj ET",
  "BT /F1 8 Tf 190 460 Td (Loomhall) Tj ET",
  "BT /F1 8 Tf 310 460 Td (Glazing lab) Tj ET",
  "BT /F1 12 Tf 100 520 Td (Ground floor) Tj ET",
]);
const NARROW = [100, 300, 150, 500] as const;

async function saved(note: string): Promise<{ file: string; said: string }> {
  const file = written("Plan.pdf", PLAN);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [`printed on page 1 "Dovecote": ${note}`]);
  const said = (await runAo(["save", file], {})).text;
  return { file, said };
}

describe("a printed note about a name in a narrow room of a plan", () => {
  it("prints inside that room where it has a place there", async () => {
    const note = "Two crates block the door. Move them.";
    const { file } = await saved(note);
    const n = printedNotes(file).find((p) => p.text === note);
    if (n === undefined) throw new Error("no printed note");
    const [x0, y0, x1, y1] = n.rect;
    expect(x0 >= NARROW[0] && x1 <= NARROW[2] && y0 >= NARROW[1] && y1 <= NARROW[3]).toBe(true);
  });

  it("is refused with the room there is where the room has none, and printed in no other room", async () => {
    const note = `${"Two crates stand in front of the door here, with a ladder across them and a box of tiles on top. ".repeat(3)}Move them all.`;
    const { file, said } = await saved(note);
    expect(said).toMatch(
      /has no room inside the box of ruled lines that holds what it marks for a printed note, even at 8 pt/u,
    );
    expect(said).toMatch(/about \d+ of its \d+ characters fit there/u);
    expect(printedNotes(file)).toEqual([]);
    expect(readFileSync(join(`${file}.ao`, "notes.md"), "utf8")).toMatch(
      /printed on page 1 "Dovecote"/u,
    );
  });

  it("is never printed with a code wider than the room broken inside it", async () => {
    const note = "Step 6b: Hang a 4-K:20-P:QQ gatepost by the shed.";
    const { file, said } = await saved(note);
    const n = printedNotes(file).find((p) => p.text === note);
    if (n === undefined) expect(said).toMatch(/has no room/u);
    else {
      const lines = [...n.drawing.matchAll(/\(((?:\\.|[^\\)])*)\) Tj/gu)].map((m) => m[1] ?? "");
      expect(lines.join(" ").split(" ")).toEqual(note.split(" "));
    }
  });
});

/**
 * A plan whose narrow room holds a name, and whose room beside it is free on that name's row: its own name and the
 * third room's sit lower down.
 */
const ROW_FREE = letterPage([
  "0 0 0 RG 1 w 100 300 300 200 re S",
  "0 0 0 RG 1 w 150 300 m 150 500 l S 230 300 m 230 500 l S",
  "BT /F1 8 Tf 106 460 Td (Kilnhouse) Tj ET",
  "BT /F1 8 Tf 156 320 Td (Tackroom) Tj ET",
  "BT /F1 8 Tf 240 320 Td (Malting floor) Tj ET",
]);

describe("a printed note whose room has no place for it, beside a room with space on its row", () => {
  const said = async (note: string): Promise<string> => {
    const file = written("Steading.pdf", ROW_FREE);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    addNotes(file, [`printed on page 1 "Kilnhouse": ${note}`]);
    return (await runAo(["save", file], {})).text;
  };
  const OUTSIDE = /its text is printed outside that box, in the margin, (\d+\.\d) in away/u;

  it("takes the place a longer note with the same code takes, and is flagged with how far it is", async () => {
    const short = await said("Hang a 4-K:20-P:QQ gate.");
    const long = await said("Hang a 4-K:20-P:QQ gatepost-and-hurdle-set.");
    const away = OUTSIDE.exec(short)?.[1];
    expect(away).toBeDefined();
    expect(OUTSIDE.exec(long)?.[1]).toBe(away);
    expect(short).toContain(`⚑ it is ${away} in from what it marks, outside its box`);
  });
});
