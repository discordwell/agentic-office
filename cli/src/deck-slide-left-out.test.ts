// A new slide that a save's receipt says is not written is not in the file, nor is a copied one, also where the save
// writes a change of another slide: the file is written again without the slide, and the folder lists the deck's own.
import { copyFileSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck of two sections, `peat` of slides 1 and 2, `loam` of 3 and 4. */
async function soils(): Promise<{ file: string; dir: string }> {
  const file = written("Soils.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const dir = join(`${file}.ao`, "slides");
  for (const f of readdirSync(dir)) rmSync(join(dir, f));
  ["peat", "peat", "loam", "loam"].forEach((section, i) =>
    writeFileSync(join(dir, `0${i + 1}.md`), `# slide · layout "Title Only" · section "${section}"\ntitle: Soil ${i + 1}\n`),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return { file, dir };
}

/** The slides of the file in order, by their titles, as a copy of it opened anew has them. */
async function titles(file: string): Promise<string[]> {
  const copy = written("Anew.pptx", new Uint8Array(readFileSync(file)));
  await ao("open", copy);
  const dir = join(`${copy}.ao`, "slides");
  return readdirSync(dir).sort().map((f) => /Soil \d/u.exec(readFileSync(join(dir, f), "utf8"))?.[0] ?? "");
}

it.each([
  ["a new slide", (dir: string) => writeFileSync(join(dir, "03z.md"), '# slide · layout "Title Only" · section "peat"\ntitle: Soil 5\n')],
  ["a copied slide", (dir: string, one: string) => {
    copyFileSync(one, join(dir, "02z.md"));
    writeFileSync(join(dir, "02z.md"), readFileSync(one, "utf8").replace('"peat"', '"clay"').replace("Soil 1", "Soil 5"));
    writeFileSync(join(dir, "03z.md"), readFileSync(one, "utf8").replace('"peat"', '"clay"').replace("Soil 1", "Soil 6"));
  }],
] as const)("is not in the file where the receipt says %s is not written", async (_, put) => {
  const { file, dir } = await soils();
  put(dir, slidePath(file, 1));
  const four = slidePath(file, 4);
  writeFileSync(four, readFileSync(four, "utf8").replace("Soil 4", "Soil 9"));
  const s = await ao("save", file);
  expect(s.exit).toBe(1);
  expect(s.text).toMatch(/^- slides\/03z\.md line 1: .*not written/imu);
  expect(await titles(file)).toEqual(["Soil 1", "Soil 2", "Soil 3", "Soil 9"]);
});
