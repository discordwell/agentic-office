// A save that adds a slide and moves another, the new slide's file named to sort straight after one slide and another
// slide's file renamed to sort further on, leaves the slides in the files' order by name, and says each move written.
import { readdirSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const slide = (title: string): string =>
  `# slide · layout "Title and Content"\ntitle: ${title}\ncontent:\n  • ${title} rows\n`;

/** Each slide's title in a fresh read of the saved file, after the cover. */
async function titles(file: string, count: number): Promise<string[]> {
  const out: string[] = [];
  for (let n = 2; n <= count + 1; n++) {
    const m = /^\{[a-z0-9]+\} title · [^\n]*?(?:: (.+)|\n {2}\{[a-z0-9]+\} (.+))$/mu.exec(await reread(file, n));
    out.push(m?.[1] ?? m?.[2] ?? "?");
  }
  return out;
}

it("puts a new slide and a renamed one where their files' names sort", async () => {
  const file = written("Stall plan.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const dir = join(`${file}.ao`, "slides");
  ["Orvane", "Varrick", "Brimlow"].forEach((t, i) => writeFileSync(join(dir, `0${i + 2}.md`), slide(t)));
  expect((await ao("save", file)).exit).toBe(0);
  expect(await titles(file, 3)).toEqual(["Orvane", "Varrick", "Brimlow"]);
  const named = (n: string): string => readdirSync(dir).find((f) => f.startsWith(n)) ?? "";
  // Varrick's file renamed to sort after Brimlow's; a new slide's file to sort straight after Orvane's.
  renameSync(join(dir, named("03-")), join(dir, `${named("04-").slice(0, 2)}b.md`));
  writeFileSync(join(dir, `${named("02-").slice(0, 2)}a.md`), slide("Taskel"));
  const out = (await ao("save", file)).text;
  expect(out).not.toContain("Not written");
  expect(await titles(file, 4)).toEqual(["Orvane", "Taskel", "Brimlow", "Varrick"]);
});
