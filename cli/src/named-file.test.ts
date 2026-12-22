// A file a line names by a path: a picture for a slide in a folder under the deck's or beside it, by its full path,
// under a name with blanks, in other letters or typed otherwise than it is stored, and a PDF whose pages come in. A
// name that no file has is said once, with the nearest names there are.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(() => {
  removeCopies();
  removeFolders();
});

/** A new deck in the folder "decks" of a folder of its own, with `files` written by their paths from the deck's. */
async function deckBeside(files: Readonly<Record<string, Uint8Array | string>>): Promise<string> {
  const file = join(dirname(written("about.txt", new Uint8Array())), "decks", "Pontoon.pptx");
  for (const [path, bytes] of Object.entries(files)) {
    const at = join(dirname(file), path);
    mkdirSync(dirname(at), { recursive: true });
    writeFileSync(at, bytes);
  }
  await ao("new", file);
  return file;
}

const picture = (k: number, name: string): string =>
  `picture · x ${1 + (k % 4) * 3}.00 y ${k < 4 ? "2.00" : "4.50"} w 2.00 h 2.00: ${name}\n  alt: Named the ${k}. way`;

it("places a picture named by a path from the deck's folder, by a full path, and as a person reads a stored name", async () => {
  const png = framedSquarePng(80, 20, 60);
  const file = await deckBeside({
    "deck side/low water at the slip.png": png,
    "deck side/понтон.png": png,
    "deck side/港/夜の港.png": png,
    ["deck side/jetée d’été.png".normalize("NFD")]: png,
    "deck side/Screenshot at 3.04.11\u202fPM.png": png,
    "../beside/gull (1).png": png,
  });
  const names = [
    "deck side/low water at the slip.png",
    "./deck side/понтон.png",
    join(dirname(file), "deck side/港/夜の港.png"),
    "deck side/jetée d'été.png",
    "deck side/Screenshot at 3.04.11 PM.png",
    "../beside/gull (1).png",
    '"Deck side/Low water at the slip.PNG"',
    "../../deck side/low water at the slip.png",
  ];
  pieceAdded(file, 1, names.map((name, k) => picture(k, name)).join("\n"));
  const said = await ao("save", file);
  const slide = await reread(file, 1);
  expect(names.filter((_, k) => !slide.includes(`alt: Named the ${k}. way`))).toEqual([]);
  expect(said.exit).toBe(0);
});

it("says once that no file has a name, on whichever lines it is typed, with the nearest names there are", async () => {
  const png = framedSquarePng(80, 20, 60);
  const file = await deckBeside({ "photos/low water at the slip.png": png, "photos/old/buoy.png": png, "buoy notes.txt": "No picture" });
  pieceAdded(file, 1, [picture(0, "photos/low water at the ship.png"), picture(1, "photos/low water at the ship.png"), picture(2, "buoy.jpg")].join("\n"));
  const lines = (await ao("save", file)).text.split("\n");
  const missing = lines.filter((l) => l.includes("there is no file"));
  expect(missing).toHaveLength(2);
  expect(missing[0]).toMatch(/ lines \d+ and \d+: .*there is no file "photos\/low water at the ship\.png"\. The nearest names there are: "photos\/low water at the slip\.png"/u);
  expect(missing[1]).toMatch(/there is no file "buoy\.jpg"\. The nearest names there are: "photos\/old\/buoy\.png"/u);
});

it("tells a file that is there and is no image a slide takes from one that is not there", async () => {
  const file = await deckBeside({ "photos/slip.webp": "RIFF....WEBPVP8 ", "photos/slip.svg": '<svg xmlns="http://www.w3.org/2000/svg"/>' });
  pieceAdded(file, 1, [picture(0, "photos/slip.webp"), picture(1, "photos/slip.svg")].join("\n"));
  const { text } = await ao("save", file);
  expect(text).toContain('"photos/slip.webp" does not read as a PNG, JPEG or GIF');
  expect(text).toContain('"photos/slip.svg" is an SVG');
  expect(text).not.toContain("there is no file");
});

it("puts another image in a picture's place by its path", async () => {
  const file = await deckBeside({ "slip.png": framedSquarePng(80, 20, 60), "photos/buoy.png": framedSquarePng(80, 10, 70) });
  pieceAdded(file, 1, picture(0, "slip.png"));
  await ao("save", file);
  edit(file, 1, /picture "slip\.png"/u, (l) => `${l}: photos/buoy.png`);
  const said = await ao("save", file);
  expect(said.text).toContain("photos/buoy.png in its place");
  expect(said.exit).toBe(0);
});

it("brings in the pages of a PDF named by its path, and names the nearest file for a path that has none", async () => {
  const pontoon = textPdf([{ lines: ["Pontoon page"] }]);
  const file = besides({ "pontoon.pdf": pontoon })["pontoon.pdf"] ?? "";
  mkdirSync(join(dirname(file), "old scans"));
  writeFileSync(join(dirname(file), "old scans", "slip lease.pdf"), textPdf([{ lines: ["Slip lease"] }]));
  await ao("open", file);
  const order = join(`${file}.ao`, "page-order.md");
  const own = folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));
  writeFileSync(order, [...own, 'page 1 of "old scans/slip lease.pdf"', 'page 1 of "old scans/slip leases.pdf"', ""].join("\n"));
  const { text } = await ao("save", file);
  expect(text.split("\n")[0]).toBe("pontoon.pdf: 2 pages.");
  expect(text).toContain('page 2 is page 1 of "old scans/slip lease.pdf"');
  expect(text).toContain('there is no PDF "old scans/slip leases.pdf"');
  expect(text).toContain('The nearest names there are: "old scans/slip lease.pdf"');
});
