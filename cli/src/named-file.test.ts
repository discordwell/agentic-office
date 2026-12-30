// A file that a line names by a path: a picture for a slide, or a PDF whose pages come in, found from the folder of the
// file it is typed in, under a name typed otherwise than it is stored; and one that is not there, said with the nearest.
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { deck, title } from "../../calls/src/testing/decks.ts";
import { pdf } from "../../calls/src/testing/pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, filesIn, folderOf, folderText } from "./testing/kinds.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

/** A file opened in the folder "talks" of a folder of its own, with these others by their paths from its own. */
async function beside(name: string, bytes: Uint8Array, files: Readonly<Record<string, Uint8Array | string>>): Promise<string> {
  const path = join(dirname(written("about.txt", new Uint8Array())), "talks", name);
  for (const [at, of] of Object.entries({ [name]: bytes, ...files })) {
    mkdirSync(dirname(join(dirname(path), at)), { recursive: true });
    writeFileSync(join(dirname(path), at), of);
  }
  await ao("open", path);
  return path;
}
const type = (path: string, ...lines: string[]): void => {
  const slide = filesIn(path).find((f) => f.includes("/slides/")) ?? "";
  writeFileSync(slide, `${readFileSync(slide, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
};
const PNG = framedSquarePng(80, 20, 60);
const TALK = deck([{ id: 256, shapes: title("The slip") }]);
const picture = (k: number, name: string): string => `picture · x ${1 + (k % 4) * 3}.00 y ${k < 4 ? "2.00" : "4.50"} w 2.00 h 2.00: ${name}\n  alt: Named the ${k}. way`;

test("a picture is found by its path from the deck's folder, by its whole path, and as a person reads a name that is stored otherwise", async () => {
  const path = await beside("Pontoon.pptx", TALK, {
    "side/low water at the slip.png": PNG,
    "side/港/夜の港.png": PNG,
    ["side/jetée d’été.png".normalize("NFD")]: PNG,
    "side/Screenshot at 3.04.11\u202fPM.png": PNG,
    "../beside/gull (1).png": PNG,
  });
  const names = ["side/low water at the slip.png", join(dirname(path), "side/港/夜の港.png"), "./side/jetée d'été.png", "side/Screenshot at 3.04.11 PM.png", "../beside/gull (1).png", '"Side/Low water at the slip.PNG"'];
  type(path, ...names.map((name, k) => picture(k, name)));
  const { exit, text } = await ao("save", path);
  expect(exit, text).toBe(0);
  const fresh = written("Pontoon.pptx", bytesAt(path));
  await ao("open", fresh);
  expect(names.filter((_, k) => !folderText(fresh).includes(`alt: Named the ${k}. way`))).toEqual([]);
});

test("a name that no file has is said once with the nearest names there are, and a file that is there and is no picture as that", async () => {
  const path = await beside("Pontoon.pptx", TALK, { "photos/low water at the slip.png": PNG, "photos/slip.webp": "RIFF....WEBPVP8 " });
  type(path, picture(0, "photos/low water at the ship.png"), picture(1, "photos/low water at the ship.png"), picture(2, "photos/slip.webp"));
  const { text } = await ao("save", path);
  expect(text.split("\n").filter((l) => l.includes("there is no file"))).toEqual([expect.stringMatching(/ lines \d+ and \d+: .*"photos\/low water at the ship\.png"\. The nearest names there are: "photos\/low water at the slip\.png"/u)]);
  expect(text).toContain('"photos/slip.webp" does not read as a PNG, JPEG or GIF');
});

test("a page of a PDF named by its path comes in, and a path that has none is said with the nearest", async () => {
  const path = await beside("Pontoon.pdf", pdf([[["Pontoon page", 72, 700]]]), { "old scans/slip lease.pdf": pdf([[["Slip lease", 72, 700]]]) });
  const order = join(folderOf(path), "page-order.md");
  writeFileSync(order, `${readFileSync(order, "utf8").trimEnd()}\npage 1 of "old scans/slip lease.pdf"\npage 1 of "old scans/slip leases.pdf"\n`);
  const { text } = await ao("save", path);
  expect(text).toContain('page 2 is page 1 of "old scans/slip lease.pdf"');
  expect(text).toMatch(/there is no PDF "old scans\/slip leases\.pdf".*The nearest names there are: "old scans\/slip lease\.pdf"/u);
});
