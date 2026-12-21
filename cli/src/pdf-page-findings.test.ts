// What page-order.md says of a page with no words of its own: blank only of a page with nothing on it. A scan with a
// line of writing says so, one with a stroke of a pen says it may, and one with dust says specks; a page that holds a
// form field, a signature's place or a note says so, and the receipt of a save that takes the page out says it again.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { deflateSync } from "node:zlib";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { stream } from "./testing/pdf-bytes.ts";
import { besides, folderLines, removeFolders, scanDraw, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

/** Letters of 5 by 7 dots, each row's dots as bits. */
const LETTERS = [
  [17, 17, 17, 31, 17, 17, 17],
  [31, 16, 16, 30, 16, 16, 31],
  [16, 16, 16, 16, 16, 16, 31],
  [30, 17, 17, 17, 17, 17, 30],
];
type Dot = (x: number, y: number) => boolean;
/** HELD, in letters 7 points high, halfway down the page. */
const held: Dot = (x, y) => {
  const row = LETTERS[Math.floor((x - 72) / 7)]?.[y - 396] ?? 0;
  return x >= 72 && (row & (16 >> ((x - 72) % 7))) !== 0;
};
/** One stroke of a pen, a wave 120 points long. */
const stroke: Dot = (x, y) => x >= 200 && x < 320 && Math.abs(y - 600 - 14 * Math.sin(x / 7)) < 3;
/** Eleven specks of a point, far apart. */
const dust: Dot = (x, y) => x % 53 === 7 && y === (x * 5) % 760;

/** A page's picture, a point a pixel, dark where `dot` says. */
const scan = (dot: Dot): string =>
  stream(
    "/Type /XObject /Subtype /Image /Width 612 /Height 792 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode",
    deflateSync(
      Uint8Array.from({ length: 612 * 792 }, (_, i) => (dot(i % 612, Math.floor(i / 612)) ? 30 : 246)),
    ).toString("latin1"),
  );

const widget = (rest: string): string =>
  `<< /Type /Annot /Subtype /Widget /F 4 /Rect [72 600 312 622] /DA (/Helv 11 Tf 0 g) ${rest} >>`;
/** The objects after the pages', in the order the pages below name them. */
const FIRST = 4 + 2 * 8;
const at = (k: number): string => `${FIRST + k} 0 R`;
const scanned = (k: number): { lines: string[]; draw: string; resources: string } => ({
  lines: [],
  draw: scanDraw(612, 792),
  resources: ` /XObject << /Scan ${at(k)} >>`,
});
const holding = (k: number): { lines: string[]; keys: string } => ({
  lines: [],
  keys: ` /Annots [${at(k)}]`,
});
const wattle = textPdf(
  [scanned(0), scanned(1), scanned(2), holding(3), holding(4), holding(5), holding(6), { lines: [] }],
  ` /AcroForm << /Fields [${at(3)} ${at(4)} ${at(5)}] /DA (/Helv 0 Tf 0 g) >>`,
  [
    scan(held),
    scan(stroke),
    scan(dust),
    widget("/FT /Tx /T (Sidenote)"),
    widget("/FT /Tx /T (Initialled) /V (Initialled by Odo Wherry)"),
    widget("/FT /Sig /T (Undersigned)"),
    "<< /Type /Annot /Subtype /Text /F 4 /Rect [72 600 92 620] /Contents (Ask the weaver first) /T (O. Wherry) >>",
  ],
);

const FOUND = [
  "no words ao can read, but writing: a scan, one line at its middle: look at it",
  "no words ao can read: a scan that may hold writing: look at it",
  expect.stringMatching(/^no words, almost no ink: a scan, specks on /u) as string,
  "no printed words, 1 form field",
  'no printed words, 1 form field, filled ("Initialled by Odo Wherry")',
  "no printed words, a signature field, not signed",
  'no printed words, 1 note ("Ask the weaver first")',
  "blank",
];

it("calls only the page with nothing on it blank, and says which scans hold writing", async () => {
  const f = besides({ "wattle.pdf": wattle })["wattle.pdf"] ?? "";
  expect((await runAo(["open", f], {})).exit).toBe(0);
  const pages = folderLines(f, "page-order.md").filter((l) => l.startsWith("{"));
  expect(pages.map((l) => l.split(" · ").slice(2).join(" · "))).toEqual(FOUND);
});

it("says in the receipt what each page it takes out held", async () => {
  const f = besides({ "wattle.pdf": wattle })["wattle.pdf"] ?? "";
  await runAo(["open", f], {});
  const order = join(`${f}.ao`, "page-order.md");
  const kept = readFileSync(order, "utf8")
    .split("\n")
    .filter((l) => !/^\{\w+\} page [1567] /u.test(l));
  writeFileSync(order, kept.join("\n"));
  const said = await runAo(["save", f], {});
  expect(said.exit).toBe(0);
  const out = [1, 5, 6, 7].map((n) => `its page ${n}, ${FOUND[n - 1] ?? ""}`);
  expect(said.text).toContain(`Taken out: ${out.join("; ")}.`);
});

/** A page of letters of 7 points, `n` telling its order of them from another page's. */
const full =
  (n: number): Dot =>
  (x, y) => {
    const [column, row] = [Math.floor(x / 7), Math.floor(y / 11)];
    const row7 = LETTERS[(column * column + row * n + (column * n) % 7) % 4]?.[y % 11] ?? 0;
    return x > 60 && x < 550 && y > 60 && y < 700 && (row7 & (16 >> (x % 7))) !== 0;
  };

it("finds the empty page and the page of one line in a long scan without drawing every full one", async () => {
  const pages = [...Array.from({ length: 6 }, (_, k) => full(k)), held, ...Array.from({ length: 6 }, (_, k) => full(k + 6)), dust];
  const long = textPdf(
    pages.map((_, k) => ({ ...scanned(0), resources: ` /XObject << /Scan ${4 + 2 * pages.length + k} 0 R >>` })),
    "",
    pages.map(scan),
  );
  const f = besides({ "skein.pdf": long })["skein.pdf"] ?? "";
  expect((await runAo(["open", f], {})).exit).toBe(0);
  const found = folderLines(f, "page-order.md")
    .filter((l) => l.startsWith("{"))
    .map((l) => l.split(" · ").slice(2).join(" · "));
  const drawn = found.filter((l) => /^no words: a scan, ink on /u.test(l));
  const left = found.filter((l) => l === "no words: a scan, not looked at");
  expect([found[6], found[13], drawn.length, left.length]).toEqual([FOUND[0], FOUND[2], 10, 2]);
});
