// A row of photos, each with a caption in a text box of its own, refitted in one save: every line is written, a caption
// whose own line moves it stands where that says, and one whose line stays goes with its photo. A photo that takes
// a new box and `crop to fill` in one line is cropped to the new box, and one whose one new side would lay it over the
// photo beside it takes the box its line has.
import { rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { bandPng } from "./testing/png.ts";

afterEach(removeCopies);

const LEFT = ["0.92", "4.87", "8.82"];
const WORDS = ["Sorting the hops", "The oast at noon", "Pressing the pockets"];

/** A deck whose second slide has three photos, 120 by 80 pixels, in boxes 3.60 by 2.40, each with its caption under it. */
async function deck(): Promise<string> {
  const file = written("Hops.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(dirname(file), "oast.png"), bandPng(120, 80, 40, 100));
  const rows = LEFT.map((x, i) => `picture · x ${x} y 1.80 w 3.60 h 2.40: oast.png\n  alt: Photo ${i + 1}\ntext box · x ${x} y 4.30 w 3.60 h 0.40: ${WORDS[i]}`);
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: A day of hops\n${rows.join("\n")}\n`);
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  return file;
}
const boxes = (file: string, kind: string): string[] =>
  (savedDeck(file).deck.slides[1]?.pieces ?? []).flatMap((p) =>
    p.kind === kind && p.placeholder === null && p.box !== null ? [[p.box.x, p.box.y, p.box.w, p.box.h].map((v) => (v / 914_400).toFixed(2)).join(" ")] : [],
  );
/** Every line of slide 2 of `kind` typed anew. */
const lines = (file: string, kind: string, to: (line: string) => string): void =>
  LEFT.forEach((x) => edit(file, 2, new RegExp(`\\} ${kind} .*x ${x.replace(".", "\\.")} y`, "u"), to));

it("writes the photos and the captions of a row where each has a new box", async () => {
  const file = await deck();
  lines(file, "picture", (l) => l.replace("y 1.80 w 3.60 h 2.40", "y 1.70 w 3.30 h 4.20 · crop to fill"));
  lines(file, "text box", (l) => l.replace("y 4.30 w 3.60", "y 6.05 w 3.30"));
  const said = await ao("save", file);
  expect(said.text).not.toMatch(/ot written/u);
  expect(boxes(file, "picture")).toEqual(LEFT.map((x) => `${x} 1.70 3.30 4.20`));
  expect(boxes(file, "text")).toEqual(LEFT.map((x) => `${x} 6.05 3.30 0.40`));
  // 3.30 by 4.20 shows the middle 52% of the width of a photo three by two.
  expect((await reread(file, 2)).match(/crop left 23\.8% right 23\.8%/gu)).toHaveLength(3);
  expect(said.text).not.toContain("stretched");
});

it("moves a caption with its photo where the caption's line stays as it was", async () => {
  const file = await deck();
  lines(file, "picture", (l) => l.replace("y 1.80", "y 2.30"));
  edit(file, 2, new RegExp(WORDS[0] ?? "", "u"), (l) => l.replace("y 4.30", "y 5.10"));
  expect((await ao("save", file)).text).not.toMatch(/ot written/u);
  expect(boxes(file, "text")).toEqual(["0.92 5.10 3.60 0.40", "4.87 4.80 3.60 0.40", "8.82 4.80 3.60 0.40"]);
});

it("gives a photo the box its line has where its own shape would lay it over the one beside it", async () => {
  const file = await deck();
  edit(file, 2, /x 0\.92 y 1\.80/u, (l) => l.replace("h 2.40", "h 3.40"));
  const said = await ao("save", file);
  expect(boxes(file, "picture")[0]).toBe("0.92 1.80 3.60 3.40");
  expect(said.text).toMatch(/⚑ stretched 1\.42 times tall against its image: write `crop left [\d.]+% right [\d.]+%`/u);
  // With room beside it, the last one keeps its shape.
  edit(file, 2, /x 8\.82 y 1\.80/u, (l) => l.replace("h 2.40", "h 2.60"));
  expect((await ao("save", file)).text).toMatch(/sized to h 2\.60 and w 3\.90 with it, as the picture keeps its shape/u);
  expect(slidePath(file, 2)).toContain("02");
});

it("fits another image to the box its line gives it in the same save, with the crop that line says", async () => {
  const file = await deck();
  writeFileSync(join(dirname(file), "kiln.png"), bandPng(80, 80, 40, 60));
  edit(file, 2, /x 0\.92 y 1\.80/u, (l) => `${l.replace("w 3.60 h 2.40", "w 3.00 h 4.00")}: kiln.png`);
  edit(file, 2, /x 4\.87 y 1\.80/u, (l) => `${l} · crop left 25% top 50%: kiln.png`);
  const said = await ao("save", file);
  expect(said.text).not.toMatch(/ot written|stretched/u);
  const text = await reread(file, 2);
  expect(text).toMatch(/picture "kiln\.png" · x 0\.92 y 1\.80 w 3\.00 h 4\.00 · crop left 12\.5% right 12\.5%/u);
  expect(text).toMatch(/picture "kiln\.png" · x 4\.87 y 1\.80 w 3\.60 h 2\.40 · crop left 25% top 50%/u);
});
