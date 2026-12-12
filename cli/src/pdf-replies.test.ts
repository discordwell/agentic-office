// A reply shows as an answer where notes are drawn one by one. Preview and Chrome draw each note by itself, so a reply
// at the /Rect of the note it answers, drawn like it, would cover that note: a reply sits beside the note's icon and is
// drawn unlike it. A reply stays a reply (/IRT, /RT /R) for a viewer that threads comments.
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const BLOCK =
  "Read each line of this block with care before you answer the question it asks of you here";

/**
 * A Letter page of a block of 10 pt lines 12 points apart, with a note another person signed on it, drawn by its own
 * yellow square, and a field for a full name below the block.
 */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 8 0 R 7 0 R] >>",
    stream(
      "",
      [
        ...Array.from(
          { length: 16 },
          (_, i) => `BT /F1 10 Tf 40 ${700 - 12 * i} Td (${BLOCK}) Tj ET`,
        ),
        "BT /F1 10 Tf 40 380 Td (Full name) Tj ET",
      ].join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Annot /Subtype /Text /Rect [300 604 320 624] /Contents (Is this right?) /T (Pat Q. Doe) /Name /Comment /C [1 0.82 0] /F 28 /P 3 0 R /Popup 8 0 R /AP << /N 9 0 R >> >>",
    "<< /FT /Tx /T (Person) /TU (Full name) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 372 450 392] >>",
    "<< /Type /Annot /Subtype /Popup /Rect [320 504 520 604] /Parent 6 0 R /Open false /F 28 >>",
    stream(
      "/Type /XObject /Subtype /Form /BBox [0 0 20 20]",
      "q 1 0.82 0 rg 0 0 0 RG 0.6 w 0.5 0.5 19 19 re B Q",
    ),
  ]);

/** One Letter page of short Helvetica lines with room around them. */
const memo = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream(
      "",
      ["Rent rises in May.", "The deposit is two months."]
        .map((l, i) => `BT /F1 11 Tf 72 ${700 - 18 * i} Td (${l}) Tj ET`)
        .join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

type Box = readonly [number, number, number, number];
interface Note {
  readonly num: number;
  readonly rect: Box;
  readonly irt: number | null;
  readonly rt: string | null;
  /** Its /AP /N drawing, as written. */
  readonly drawing: string | null;
  readonly color: string | null;
}

/** The text notes of the saved file, each object as its last revision writes it. */
function notesOf(file: string): Note[] {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  return [...objects].flatMap(([num, body]) => {
    if (!/\/Subtype\s*\/Text\b/u.test(body)) return [];
    const ref = (key: string): number | null => {
      const n = new RegExp(`/${key}\\s+(\\d+)\\s+0\\s+R`, "u").exec(body)?.[1];
      return n === undefined ? null : Number(n);
    };
    const ap = /\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(body)?.[1];
    const drawing =
      ap === undefined
        ? null
        : (/stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(objects.get(Number(ap)) ?? "")?.[1] ?? null);
    const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = (/\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "")
      .trim()
      .split(/\s+/u)
      .map(Number);
    return [
      {
        num,
        rect: [x0, y0, x1, y1] as const,
        irt: ref("IRT"),
        rt: /\/RT\s*\/(\w+)/u.exec(body)?.[1] ?? null,
        drawing,
        color: /\/C\s*\[([^\]]*)\]/u.exec(body)?.[1]?.trim() ?? null,
      },
    ];
  });
}

/** A text note's icon as Preview draws it: about 24 points square from its /Rect's top left (measured 2026-11-27). */
const drawn = ([x0, , x1, y1]: Box): Box => [x0, y1 - 24, Math.max(x1, x0 + 24), y1];
const overlaps = (a: Box, b: Box): boolean =>
  a[0] < b[2] && b[0] < a[2] && a[1] < b[3] && b[1] < a[3];
const gap = (a: Box, b: Box): number =>
  Math.hypot(Math.max(0, b[0] - a[2], a[0] - b[2]), Math.max(0, b[1] - a[3], a[1] - b[3]));
/** Next to: at most a quarter inch away. */
const NEXT_TO = 18;

const anchorOf = (file: string, words: string): string =>
  /^\{(\w{6})\}/u.exec(
    readFileSync(join(`${file}.ao`, "notes.md"), "utf8")
      .split("\n")
      .find((l) => l.includes(words)) ?? "",
  )?.[1] ?? "";

describe("a reply ao writes", () => {
  it("answers another's note in its thread, beside its icon and not over it, drawn unlike a note", async () => {
    const file = written("Form.pdf", form());
    await runAo(["open", file], {});
    const fields = readFileSync(join(`${file}.ao`, "fields.md"), "utf8");
    const name = /^\{(\w{6})\} .*Full name/mu.exec(fields)?.[1] ?? "";
    const theirs = anchorOf(file, "Is this right?");
    appendFileSync(
      join(`${file}.ao`, "notes.md"),
      `on {${name}}: A note of ours.\nreply on {${theirs}}: Yes, it is right.\n`,
    );
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);

    const notes = notesOf(file);
    const parent = notes.find((n) => n.num === 6);
    const reply = notes.find((n) => n.irt !== null);
    const ours = notes.find((n) => n.num !== 6 && n.irt === null);
    if (parent === undefined || reply === undefined || ours === undefined)
      throw new Error(`notes read: ${JSON.stringify(notes)}`);
    expect([reply.irt, reply.rt]).toEqual([6, "R"]);
    expect(overlaps(reply.rect, drawn(parent.rect))).toBe(false);
    expect(gap(reply.rect, drawn(parent.rect))).toBeLessThanOrEqual(NEXT_TO);
    expect(reply.drawing).not.toBe(parent.drawing);
    expect(reply.drawing).not.toBe(ours.drawing);
    expect(reply.color).not.toBe(ours.color);
    // The receipt says where the reply shows.
    expect(said.text).toMatch(
      /a note added as a reply on page 1; its icon [^\n]*the note it answers/u,
    );
  });

  it("answers a note of ours beside it, not over it, drawn unlike it", async () => {
    const file = written("Memo.pdf", memo());
    await runAo(["open", file], {});
    appendFileSync(
      join(`${file}.ao`, "notes.md"),
      'icon on page 1 "Rent rises": Ask for the old figure.\n',
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const mine = anchorOf(file, "Ask for the old figure.");
    appendFileSync(join(`${file}.ao`, "notes.md"), `reply on {${mine}}: Asked on Monday.\n`);
    expect((await runAo(["save", file], {})).exit).toBe(0);

    const notes = notesOf(file);
    const reply = notes.find((n) => n.irt !== null);
    const parent = notes.find((n) => n.num === reply?.irt);
    if (parent === undefined || reply === undefined)
      throw new Error(`notes read: ${JSON.stringify(notes)}`);
    expect(reply.rt).toBe("R");
    expect(overlaps(reply.rect, drawn(parent.rect))).toBe(false);
    expect(gap(reply.rect, drawn(parent.rect))).toBeLessThanOrEqual(NEXT_TO);
    expect(reply.drawing).not.toBe(parent.drawing);
    expect(reply.color).not.toBe(parent.color);
  });
});
