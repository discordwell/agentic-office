// A photo a phone stored on its side: the file's EXIF says how the phone was held, and a viewer turns the photo by it,
// where a slide draws the pixels as they are stored. A photo put on a slide stands upright there, in a box of its upright
// proportions, however it was held and however its file is coded; the person's own file is left as it was.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partBytes, relationshipsOf } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { jpegMeans } from "./deck/jpeg.ts";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PICTURES = new URL("testing/pictures/", import.meta.url).pathname;
const HELD = Array.from({ length: 8 }, (_, i) => `held-${i + 1}.jpg`);
const CODED = ["held-6-progressive.jpg", "held-8-restarts.jpg"];

/** A new deck with the made-up photos beside it. */
async function deck(): Promise<string> {
  const file = written("Breakwater.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  for (const f of [...HELD, ...CODED]) copyFileSync(join(PICTURES, f), join(dirname(file), f));
  return file;
}

/** The images slide 1 draws, its background first, then its pictures in order. */
function images(file: string): Uint8Array[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const links = relationshipsOf(opened.doc, "/ppt/slides/slide1.xml" as PartName);
  return [...deckPart(file, "/ppt/slides/slide1.xml").matchAll(/r:embed="([^"]+)"/gu)].map(([, id]) => {
    const read = partBytes(opened.doc, links.find((r) => r.id === id)?.part ?? "");
    return read?.ok === true ? read.bytes : new Uint8Array();
  });
}

const NAMES = [
  ["red", 200, 60, 60],
  ["green", 60, 160, 80],
  ["blue", 60, 80, 190],
  ["yellow", 230, 210, 70],
] as const;
/** The colour nearest each quarter of a JPEG, from its top left, across and down. */
function quarters(b: Uint8Array): string[] {
  const mean = jpegMeans(b);
  return [[0.1, 0.1], [0.6, 0.1], [0.1, 0.6], [0.6, 0.6]].map(([x0 = 0, y0 = 0]) => {
    const rgb = mean?.({ x0, y0, x1: x0 + 0.3, y1: y0 + 0.3 })?.rgb ?? "000000";
    const seen = [0, 2, 4].map((i) => Number.parseInt(rgb.slice(i, i + 2), 16));
    const off = (n: (typeof NAMES)[number]): number => Math.hypot(...[n[1], n[2], n[3]].map((v, i) => v - (seen[i] ?? 0)));
    return [...NAMES].sort((a, c) => off(a) - off(c))[0]?.[0] ?? "";
  });
}
const UPRIGHT = ["red", "green", "blue", "yellow"];

it("puts a photo on a slide upright however the phone was held, in a box of its upright proportions", async () => {
  const file = await deck();
  const all = [...HELD, ...CODED];
  all.forEach((f, i) => {
    const at = `x ${(0.5 + (i % 5) * 2.4).toFixed(2)} y ${i < 5 ? "1.80" : "4.40"} w 2.00 h 2.00`;
    pieceAdded(file, 1, `picture · ${at}: ${f}\n  alt: The breakwater, ${i + 1}`);
  });
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/ot written/u);
  const slide = deckPart(file, "/ppt/slides/slide1.xml");
  const boxes = [...slide.matchAll(/<p:pic>.*?<a:ext cx="(\d+)" cy="(\d+)"/gsu)].map(([, w, h]) => Number(w) / Number(h));
  expect(boxes.map((r) => r.toFixed(2))).toEqual(all.map(() => "1.33"));
  const put = images(file);
  expect(put.map(quarters)).toEqual(all.map(() => UPRIGHT));
  const said = put.map((b) => Buffer.from(b).toString("latin1"));
  // Only the first, which needs no turn, is the file as it was.
  expect(said.map((s) => s.includes("Exif") || s.includes("Quillcam"))).toEqual(all.map((_, i) => i === 0));
  expect(await reread(file, 1)).not.toContain("stretched");
  for (const f of all) expect(readFileSync(join(dirname(file), f))).toEqual(readFileSync(join(PICTURES, f)));
});

it("turns a photo that takes another picture's place, and one a slide has as its background", async () => {
  const file = await deck();
  pieceAdded(file, 1, "picture · x 2.00 y 2.20 w 4.00 h 3.00: held-1.jpg\n  alt: The breakwater");
  await ao("save", file);
  edit(file, 1, / picture /u, (l) => `${l}: held-8.jpg`);
  const changed = await ao("save", file);
  expect(changed.text).not.toMatch(/ot written/u);
  expect(quarters(images(file)[0] ?? new Uint8Array())).toEqual(UPRIGHT);
  expect(await reread(file, 1)).not.toContain("stretched");

  edit(file, 1, /^# /u, (l) => `${l} · background held-3.jpg`);
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  expect(quarters(images(file)[0] ?? new Uint8Array())).toEqual(UPRIGHT);
});

it("puts in as it is a photo whose coding it does not read", async () => {
  const file = await deck();
  const other = readFileSync(join(PICTURES, "held-6.jpg"));
  // A frame of arithmetic coding, where the file has one of Huffman's.
  other[other.indexOf(Buffer.from([0xff, 0xc0])) + 1] = 0xc9;
  writeFileSync(join(dirname(file), "other.jpg"), other);
  pieceAdded(file, 1, "picture · x 2.00 y 2.20 w 4.00 h 4.00: other.jpg\n  alt: The breakwater");
  await ao("save", file);
  expect(Buffer.compare(Buffer.from(images(file)[0] ?? []), other)).toBe(0);
});
