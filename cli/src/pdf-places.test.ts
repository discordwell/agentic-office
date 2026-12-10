// Where a note sits, as ao's PDF folder writes it and says it: a note that marks the place after quoted words sits
// just after them, with an insert icon, and a printed note's receipt says where its text is printed about its black
// box.
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** One Letter page of Helvetica lines from (x, y) down, `step` points apart, and what else `drawn` draws. */
function page(lines: readonly string[], drawn = "", at = { x: 72, y: 700, step: 18 }): Uint8Array {
  const text = [
    ...lines.map((l, i) => `BT /F1 11 Tf ${at.x} ${at.y - at.step * i} Td (${l}) Tj ET`),
    drawn,
  ].join("\n");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", text),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);
}

const LINES = ["Rent rises in May.", "The deposit is two months.", "Repairs are shared."];
const lineOf = (notes: string, ends: string): string =>
  notes.split("\n").find((l) => l.endsWith(ends)) ?? "";

describe("a note that marks the place after quoted words", () => {
  it("is written with an insert icon there, and reads back as after those words", async () => {
    const file = written("Memo.pdf", page(LINES));
    await runAo(["open", file], {});
    const notes = join(`${file}.ao`, "notes.md");
    appendFileSync(notes, 'on page 1 after "two months.": A sentence was taken out here.\n');
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toContain("it marks the place just after those words, with its icon there");
    expect(lineOf(readFileSync(notes, "utf8"), "A sentence was taken out here.")).toContain(
      'note after "two months."',
    );
    expect(readFileSync(file, "latin1")).toMatch(/\/Name\s*\/Insert/u);
  });
});

describe("the receipt of a printed note", () => {
  it("says it is inside its black box when the box holds it", async () => {
    const file = written("Memo.pdf", page(LINES, "0 g 200 646 120 14 re f"));
    await runAo(["open", file], {});
    const box = /^\{(\w{6})\} \(a black box/mu.exec(
      readFileSync(join(`${file}.ao`, "pages/01.md"), "utf8"),
    )?.[1];
    appendFileSync(join(`${file}.ao`, "notes.md"), `printed on {${box ?? ""}}: Kept back.\n`);
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toContain(
      `on the black box {${box ?? ""}}; its text is printed in white inside the black box`,
    );
  });
});
