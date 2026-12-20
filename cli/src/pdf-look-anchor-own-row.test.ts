// ao look draws a field's anchor in or beside its own box, never in another field's: in a table of stacked rows a
// box whose value fills it has no clear place above, under or after it, and its anchor set in the row above would
// print over that row's value and send a reader of the picture to the wrong row.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { inflateSync } from "node:zlib";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const PAGE_W = 595;
const PAGE_H = 842;
const ROWS = [600, 580, 560];
const COLS = [
  { x0: 50, x1: 210, key: "stint" },
  { x0: 214, x1: 300, key: "scythed" },
];
const HEIGHT = 16;
const LONG = "Raking brambles off the far north bed";

function sheet(): Uint8Array {
  const boxes = ROWS.flatMap((y0) => COLS.map((c) => ({ ...c, y0 })));
  const text = [
    "0.5 w 0 G",
    "BT /H 9 Tf 50 622 Td (Stint) Tj ET",
    "BT /H 9 Tf 214 622 Td (Scythed) Tj ET",
    ...boxes.map((b) => `${b.x0} ${b.y0} ${b.x1 - b.x0} ${HEIGHT} re S`),
  ].join("\n");
  const first = 6;
  const kids = boxes.map((_, i) => `${first + i} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${kids}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [4 0 R] /Count 1 >>",
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] /Resources << /Font << /H 3 0 R >> >> /Contents 5 0 R /Ann#6Fts [${kids}] >>`,
    stream("", text),
    ...boxes.map(
      (b, i) =>
        `<< /Type /Ann#6Ft /Sub#74ype /Widget /F 4 /P 4 0 R /R#65ct [${b.x0} ${b.y0} ${b.x1} ${b.y0 + HEIGHT}] /FT /Tx /T (${b.key}${Math.floor(i / 2) + 1}) /DA (/Helv 9 Tf 0 g) >>`,
    ),
  ]);
}

/** An 8-bit RGB PNG of unfiltered rows, as ao look writes it: its width, height and pixels. */
function pixels(png: Buffer): { width: number; height: number; rgb: Buffer } {
  const width = png.readUInt32BE(16);
  const height = png.readUInt32BE(20);
  const data: Buffer[] = [];
  for (let at = 8; at < png.length; ) {
    const length = png.readUInt32BE(at);
    if (png.toString("latin1", at + 4, at + 8) === "IDAT")
      data.push(png.subarray(at + 8, at + 8 + length));
    at += 12 + length;
  }
  const raw = inflateSync(Buffer.concat(data));
  const rgb = Buffer.alloc(width * height * 3);
  const row = width * 3;
  for (let y = 0; y < height; y++) raw.copy(rgb, y * row, y * (row + 1) + 1, (y + 1) * (row + 1));
  return { width, height, rgb };
}

it("keeps a boxed-in field's anchor out of the row above", async () => {
  const file = written("Sheaf.pdf", sheet());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const fields = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(fields, "utf8").split("\n");
  const values = ["Tilling", "3", LONG, "11", "Scything", "2"];
  let n = 0;
  const filled = lines.map((l) => (/^\{\w+\} /u.test(l) ? `${l} ${values[n++] ?? ""}` : l));
  expect(n).toBe(6);
  writeFileSync(fields, filled.join("\n"));
  expect((await runAo(["save", file], {})).text).toContain(LONG);
  const dir = join(`${file}.ao`, "drawn");
  expect((await runAo(["look", file, "--out", dir], {})).exit).toBe(0);
  const p = pixels(readFileSync(join(dir, "page-01.png")));
  const s = p.width / PAGE_W;
  // A row's first box, clear of its outline: the anchor-blue pixels that lie across its value's dark ink.
  const across = (y0: number): number => {
    const [left, right] = [Math.ceil(50 * s) + 4, Math.floor(210 * s) - 4];
    const [top, bottom] = [
      Math.ceil((PAGE_H - y0 - HEIGHT) * s) + 4,
      Math.floor((PAGE_H - y0) * s) - 4,
    ];
    const ink: number[] = [];
    const blue: number[] = [];
    for (let y = top; y <= bottom; y++)
      for (let x = left; x <= right; x++) {
        const i = (y * p.width + x) * 3;
        const [r, g, b] = [p.rgb[i] ?? 255, p.rgb[i + 1] ?? 255, p.rgb[i + 2] ?? 255];
        if (r === 0x1a && g === 0x5f && b === 0xd0) blue.push(x);
        else if (r + g + b < 600) ink.push(x);
      }
    expect(ink.length).toBeGreaterThan(0);
    const [from, to] = [Math.min(...ink), Math.max(...ink)];
    return blue.filter((x) => x >= from && x <= to).length;
  };
  // The first row's own anchor sits at its clear end, and no anchor of the row under it lies across its value.
  expect(across(600)).toBe(0);
  // The boxed-in row's anchor goes in the margin beside its box, not over the value that fills it.
  expect(across(580)).toBe(0);
});
