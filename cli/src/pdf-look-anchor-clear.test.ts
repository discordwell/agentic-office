// ao look draws each field's anchor where nothing is drawn: a long value that fits its box shows whole, the anchor
// set at an end the value leaves clear or outside the box, never over the value's last words. A key such as /R#65ct
// holds one letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { inflateSync } from "node:zlib";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const PAGE_W = 595;
const BOX = { x0: 48, y0: 620, x1: 238, y1: 640 };
const VALUE = "Brass kettles off the high kitchen shelf";

function claim(): Uint8Array {
  const { x0, y0, x1, y1 } = BOX;
  const text = [
    "0.5 w 0 G",
    "BT /H 9 Tf 50 646 Td (What went missing) Tj ET",
    `${x0} ${y0} ${x1 - x0} ${y1 - y0} re S`,
  ].join("\n");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [4 0 R] /Count 1 >>",
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W} 842] /Resources << /Font << /H 3 0 R >> >> /Contents 5 0 R /Ann#6Fts [6 0 R] >>`,
    stream("", text),
    `<< /Type /Ann#6Ft /Sub#74ype /Widget /F 4 /P 4 0 R /R#65ct [${x0} ${y0} ${x1} ${y1}] /FT /Tx /T (what) /DA (/Helv 8 Tf 0 g) >>`,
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

it("draws a field's anchor clear of the value it holds", async () => {
  const file = written("Claim.pdf", claim());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const fields = join(`${file}.ao`, "fields.md");
  const listed = readFileSync(fields, "utf8");
  writeFileSync(fields, listed.replace(/(\{\w+\} What went missing[^\n]*:)/u, `$1 ${VALUE}`));
  expect((await runAo(["save", file], {})).text).toContain(VALUE);
  const dir = join(`${file}.ao`, "drawn");
  expect((await runAo(["look", file, "--out", dir], {})).exit).toBe(0);
  const p = pixels(readFileSync(join(dir, "page-01.png")));
  const s = p.width / PAGE_W;
  // The box's inside, clear of its outline: the value's dark ink, and the anchor's blue, by column.
  const [left, right] = [Math.ceil(BOX.x0 * s) + 4, Math.floor(BOX.x1 * s) - 4];
  const [top, bottom] = [Math.ceil((842 - BOX.y1) * s) + 4, Math.floor((842 - BOX.y0) * s) - 4];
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
  const value = [Math.min(...ink), Math.max(...ink)];
  // No anchor pixel inside the box lies across the value's columns.
  expect(blue.filter((x) => x >= (value[0] ?? 0) && x <= (value[1] ?? 0)).length).toBe(0);
});
