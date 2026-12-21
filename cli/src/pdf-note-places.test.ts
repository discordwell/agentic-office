// Where a new note's icon goes. On a turned page it lands where it is aimed: the room a label names on a plan turned by
// /Rotate holds the icon as a viewer draws it, upright from its /Rect's top left corner in user space (ISO 32000-2
// 12.5.6.4, NoRotate), though the room has no space beside the label: the icon goes above or below it, not past the
// room's wall. And a new note never hides an existing one: at another note's place its icon sits clear of that
// note's, and the receipt says so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { HELVETICA, pages } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

/** A room as the turned page shows it, in points from the top left, its label centred in it. */
const ROOM = { x0: 300, top: 200, x1: 380, bottom: 320 };

/**
 * A Letter page turned by `rotate` (90 or 270), which shows the room's four walls and a label inside it. On a page
 * turned by 90 a shown point (x, top) is the user point (top, x); by 270, (612 - top, 792 - x).
 */
function plan(rotate: 90 | 270): Uint8Array {
  const user = (x: number, top: number): [number, number] =>
    rotate === 90 ? [top, x] : [612 - top, 792 - x];
  const line = (a: [number, number], b: [number, number]): string =>
    `${a[0]} ${a[1]} m ${b[0]} ${b[1]} l S`;
  const { x0, top, x1, bottom } = ROOM;
  const walls = [
    line(user(x0, top), user(x1, top)),
    line(user(x1, top), user(x1, bottom)),
    line(user(x1, bottom), user(x0, bottom)),
    line(user(x0, bottom), user(x0, top)),
  ].join("\n");
  // The label reads left to right as the page is shown: its baseline runs along +y on a page turned by 90, -y by 270.
  const [tx, ty] = user(325, 262);
  const m = rotate === 90 ? `0 1 -1 0 ${tx} ${ty}` : `0 -1 1 0 ${tx} ${ty}`;
  return pages([`2 w ${walls}\nBT /F1 10 Tf ${m} Tm (STAIR) Tj ET`], ` /Rotate ${rotate}`);
}

/** The sticky note's /Rect in the saved file, and the box a viewer draws its icon in, as the page is shown. */
function drawnIcon(
  file: string,
  rotate: 90 | 270,
): { x0: number; top: number; x1: number; bottom: number } {
  const text = readFileSync(file).toString("latin1");
  const note = /\/Subtype \/Text[\s\S]*?\/Rect \[([^\]]+)\]/u.exec(text)?.[1];
  if (note === undefined) throw new Error("no sticky note in the file");
  const [ux0 = 0, uy0 = 0, ux1 = 0, uy1 = 0] = note.trim().split(/\s+/u).map(Number);
  // Upright from the user-space top left corner (ux0, uy1), as wide and tall as the /Rect.
  const [x, top] = rotate === 90 ? [uy1, ux0] : [792 - uy1, 612 - ux0];
  return { x0: x, top, x1: x + (ux1 - ux0), bottom: top + (uy1 - uy0) };
}

const addNote = (file: string, line: string): void => {
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(notes, `${readFileSync(notes, "utf8").trimEnd()}\n${line}\n`);
};

/** A page of one line of words with a sticky note by another person just after them, its /Rect 18 points square. */
function reviewed(): Uint8Array {
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 12 Tf 72 700 Td (The car park holds twelve cars.) Tj ET"),
    HELVETICA,
    "<< /Type /Annot /Subtype /Text /Rect [260 696 278 714] /T (Rowan Pike) /Contents (Too few for the summer.) /F 4 /NM (re-1) >>",
  ]);
}

describe("a new note at another note's place", () => {
  it("sits clear of that note's icon, and the receipt says so", async () => {
    const file = written("Study.pdf", reviewed());
    await runAo(["open", file], {});
    const notes = readFileSync(join(`${file}.ao`, "notes.md"), "utf8");
    const anchor = /^\{([a-z0-9]+)\} page 1, .*: Too few for the summer\.$/mu.exec(notes)?.[1];
    if (anchor === undefined) throw new Error("the other person's note is not listed");
    addNote(file, `on {${anchor}}: The lot by the boat ramp needs the state's leave.`);
    const saved = await runAo(["save", file], {});
    const mine = [...readFileSync(file, "latin1").matchAll(/\d+ 0 obj\b([\s\S]*?)endobj/gu)]
      .map((m) => m[1] ?? "")
      .find((d) => d.includes("/Subtype /Text") && d.includes("/NM (ao-"));
    const rect = /\/Rect \[([^\]]+)\]/u.exec(mine ?? "")?.[1];
    const [x0 = 0, , , y1 = 0] = (rect ?? "").trim().split(/\s+/u).map(Number);
    // Each icon as viewers draw it: 24 points square from its /Rect's top left, as PDFKit does at most.
    const clear = x0 >= 260 + 24 || x0 + 24 <= 260 || y1 - 24 >= 714 || y1 <= 714 - 24;
    expect({
      exit: saved.exit,
      said: saved.text.includes("a note by Rowan Pike is at that place"),
      clear: rect !== undefined && clear,
    }).toEqual({ exit: 0, said: true, clear: true });
  });
});

describe("a note at a label on a turned plan", () => {
  it.each([90, 270] as const)(
    "is drawn inside the label's room on a page turned by %i",
    async (rotate) => {
      const file = written("Plan.pdf", plan(rotate));
      await runAo(["open", file], {});
      addNote(file, 'icon on page 1 "STAIR": Clear the stair.');
      const saved = await runAo(["save", file], {});
      const icon = drawnIcon(file, rotate);
      expect({
        exit: saved.exit,
        inside:
          icon.x0 >= ROOM.x0 &&
          icon.x1 <= ROOM.x1 &&
          icon.top >= ROOM.top &&
          icon.bottom <= ROOM.bottom,
      }).toEqual({ exit: 0, inside: true });
    },
  );
});
