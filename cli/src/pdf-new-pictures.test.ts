// ao new on a PDF with pictures as sources: a page a picture in the order given, the picture upright and whole, a scan
// of a page to the paper's edges and any other inside a margin, a JPEG's data as it is; and page-order.md's line that
// brings a picture in. The pages are drawn by ao look, and the colours read off them.
import { existsSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { decodePng, type Pixels } from "@agentic-office/service/core/pdf/projection";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const FIXTURES = join(import.meta.dirname, "testing", "pictures");
const picture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(FIXTURES, name)));
const beside = (first: string | undefined, name: string): string => join(dirname(first ?? ""), name);
const pageLines = (file: string): string[] =>
  folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));

/** Every page of `file` as ao look draws it. */
async function drawn(file: string): Promise<Pixels[]> {
  const out = `${file}.drawn`;
  expect((await runAo(["look", file, "--out", out], {})).exit).toBe(0);
  return readdirSync(out)
    .sort()
    .map((n) => decodePng(new Uint8Array(readFileSync(join(out, n)))));
}

/** The colour at a share of the page across and down, by the nearest of the fixtures' own. */
const INKS = { red: [220, 30, 30], green: [30, 170, 60], blue: [30, 60, 210], yellow: [240, 210, 30], white: [255, 255, 255], black: [0, 0, 0], pink: [227, 127, 127] };
function inkAt(p: Pixels | undefined, across: number, down: number): string {
  if (p === undefined) return "no page";
  const at = (Math.floor(down * p.height) * p.width + Math.floor(across * p.width)) * 3;
  const far = (ink: readonly number[]): number => ink.reduce((n, v, k) => n + Math.abs(v - (p.rgb[at + k] ?? 0)), 0);
  return Object.entries(INKS).sort((a, b) => far(a[1]) - far(b[1]))[0]?.[0] ?? "";
}
const quarters = (p: Pixels | undefined): string[] =>
  [[0.3, 0.3], [0.7, 0.3], [0.3, 0.7], [0.7, 0.7]].map(([x = 0, y = 0]) => inkAt(p, x, y));
const UPRIGHT = ["red", "green", "blue", "yellow"];

/** A JPEG's coded picture, from its first scan to its end. */
function coded(jpeg: Uint8Array): Buffer {
  const b = Buffer.from(jpeg);
  return b.subarray(b.indexOf(Buffer.from([0xff, 0xda])));
}

it("makes a page of each picture and each PDF's page in the order given, a scan to the edges of its paper, its JPEG data as it was", async () => {
  const f = besides({
    "sheet.jpg": picture("sheet.jpg"),
    "held.jpg": picture("held-1.jpg"),
    "tally.pdf": textPdf([{ lines: ["Tally of the crates"], size: [595, 842] }]),
  });
  const made = beside(f["sheet.jpg"], "claim.pdf");
  const said = await runAo(["new", made, "--from", f["held.jpg"] ?? "", f["tally.pdf"] ?? "", f["sheet.jpg"] ?? ""], {});
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toMatch(/^claim\.pdf: 3 pages, \d+ KB\.$/u);
  expect(said.text).toContain('page 1 is the picture "held.jpg", page 2 is the page of "tally.pdf" and page 3 is the picture "sheet.jpg"');
  expect(pageLines(made).map((l) => l.split(" · ").slice(1, 3).join(" · "))).toEqual([
    'A4 landscape · from "held.jpg" 160 × 120 pixels',
    'A4 portrait · from "tally.pdf" page 1',
    'A4 portrait · from "sheet.jpg" 248 × 351 pixels',
  ]);
  const pages = await drawn(made);
  expect(quarters(pages[0])).toEqual(UPRIGHT);
  expect(quarters(pages[2])).toEqual(UPRIGHT);
  // The photo keeps clear of the edge; the scan is drawn to every corner.
  expect([inkAt(pages[0], 0.01, 0.01), inkAt(pages[0], 0.99, 0.99)]).toEqual(["white", "white"]);
  expect([inkAt(pages[2], 0.004, 0.003), inkAt(pages[2], 0.996, 0.997)]).toEqual(["red", "yellow"]);
  expect(readFileSync(made).includes(coded(picture("sheet.jpg")))).toBe(true);
  expect(said.text).toContain("Words on pages 1, 3 are part of a picture, not text");
});

it("sets a photo upright however the camera was held, and leaves out where it was taken", async () => {
  const names = Array.from({ length: 8 }, (_, i) => `held-${i + 1}.jpg`);
  const f = besides(Object.fromEntries(names.map((n) => [n, picture(n)])));
  const made = beside(f["held-1.jpg"], "round.pdf");
  const said = await runAo(["new", made, "--from", ...names.map((n) => f[n] ?? "")], {});
  expect(said.exit).toBe(0);
  const pages = await drawn(made);
  expect(pages.map(quarters)).toEqual(names.map(() => UPRIGHT));
  expect(pages.every((p) => p.width > p.height)).toBe(true);
  expect(said.text).toContain("Turned upright as the camera marked them: pages 2-8.");
  expect(said.text).toContain("Not in the PDF: where page 6 was photographed (GPS)");
  expect(readFileSync(made).includes("Quillcam")).toBe(false);
});

it("lays a see-through PNG on white, reads an interlaced one, a fax's pages and a TIFF's JPEG strips", async () => {
  const names = ["clear.png", "interlaced.png", "fax.tif", "strips.tif"];
  const f = besides(Object.fromEntries(names.map((n) => [n, picture(n)])));
  const made = beside(f["clear.png"], "mixed.pdf");
  const said = await runAo(["new", made, "--from", ...names.map((n) => f[n] ?? "")], {});
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(/^mixed\.pdf: 5 pages, /u);
  const pages = await drawn(made);
  expect(quarters(pages[0])).toEqual(["pink", "white", "white", "black"]);
  expect(quarters(pages[1])).toEqual(UPRIGHT);
  // The fax's rows stand 2.18 times as far apart as its columns: each page fills A4 all the same.
  expect(quarters(pages[2])).toEqual(["black", "black", "white", "white"]);
  expect(quarters(pages[3])).toEqual(["black", "white", "black", "white"]);
  expect(inkAt(pages[2], 0.996, 0.003)).toBe("black");
  expect(quarters(pages[4])).toEqual(UPRIGHT);
  expect(pageLines(made).slice(1).every((l) => l.includes("· A4 portrait ·"))).toBe(true);
});

it("takes Letter for a photo alone as a new Word file does, A4 when asked, and names one too small to read in print", async () => {
  const f = besides({ "held.jpg": picture("held-1.jpg") });
  const photo = f["held.jpg"] ?? "";
  const letter = await runAo(["new", beside(photo, "us.pdf"), "--from", photo], {});
  expect(letter.text).toMatch(/^us\.pdf: 1 page, \d+ KB, Letter landscape: the picture "held\.jpg"\./u);
  expect(letter.text).toContain('("held.jpg · A4" gives A4)');
  expect(letter.text).toContain('page 1 ("held.jpg", 160 × 120 pixels, 16 to the inch)');
  const a4 = await runAo(["new", beside(photo, "eu.pdf"), "--from", `${photo} · A4`], {});
  expect(a4.text).toMatch(/^eu\.pdf: 1 page, \d+ KB, A4 landscape/u);
});

it("says that a picture's file is cut short, and makes nothing of a HEIC photo but says how to have it read", async () => {
  const sheet = picture("sheet.jpg");
  const heic = new Uint8Array([0, 0, 0, 24, ...Buffer.from("ftypheic"), 0, 0, 0, 0, ...Buffer.from("mif1heic")]);
  const f = besides({ "half.jpg": sheet.slice(0, sheet.length - 900), "IMG_4.HEIC": heic });
  const half = f["half.jpg"] ?? "";
  const cut = await runAo(["new", beside(half, "half.pdf"), "--from", half], {});
  expect(cut.exit).toBe(0);
  expect(cut.text).toContain('Cut short: the file of page 1 ("half.jpg") ends before its picture does');
  const made = beside(half, "both.pdf");
  const none = await runAo(["new", made, "--from", half, f["IMG_4.HEIC"] ?? ""], {});
  expect(none.exit).toBe(2);
  expect(none.text).toContain("IMG_4.HEIC is a HEIC picture, as an iPhone takes them, which ao cannot read. Nothing was made.");
  expect(none.text).toContain('sips -s format jpeg "IMG_4.HEIC" --out "IMG_4.jpg"');
  expect(existsSync(made)).toBe(false);
});

it("brings a picture into a PDF as a page by a line of its page list, on the PDF's own paper, and turns it", async () => {
  const f = besides({
    "tally.pdf": textPdf([{ lines: ["Tally of the crates"], size: [595, 842] }]),
    "held.jpg": picture("held-1.jpg"),
  });
  const file = f["tally.pdf"] ?? "";
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  writeFileSync(order, `${readFileSync(order, "utf8")}all of "held.jpg"\nall of "held.jpg" · turn right\n`);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(0);
  expect(said.text).toMatch(/^tally\.pdf: 3 pages\./u);
  expect(said.text).toContain("Pages 2-3 hold their pictures whole inside a 1 cm margin on A4, as the other pages");
  expect(pageLines(file).slice(1).map((l) => l.split(" · ").slice(1, 3).join(" · "))).toEqual([
    'A4 landscape · from "held.jpg" 160 × 120 pixels',
    'A4 portrait · from "held.jpg" 160 × 120 pixels',
  ]);
  const pages = await drawn(file);
  expect(quarters(pages[1])).toEqual(UPRIGHT);
  expect(quarters(pages[2])).toEqual(["blue", "red", "yellow", "green"]);
});
