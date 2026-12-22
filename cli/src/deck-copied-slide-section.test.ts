// A slide's file copied to stand among another section's slides: its head line still names the section it came from, and
// a deck holds a section's slides together, so the copy is in the section it stands in, as a slide put there is, and the
// receipt says so. A copy beside a slide of the section it names stays in that one.
import { copyFileSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck of three sections of two slides each, its slides' folder, and its order as deck.md lists it. */
async function sections(): Promise<{ file: string; dir: string; order: () => string }> {
  const file = written("Fernley.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const dir = join(`${file}.ao`, "slides");
  for (const f of readdirSync(dir)) rmSync(join(dir, f));
  ["moss", "reed", "sedge"].forEach((section, k) =>
    ["one", "two"].forEach((n, j) =>
      writeFileSync(join(dir, `0${2 * k + j + 1}.md`), `# slide · layout "Title Only" · section "${section}"\ntitle: ${section} ${n}\n`),
    ),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const order = (): string =>
    (/The slides in order[^\n]*\n([\s\S]*)$/u.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[1] ?? "")
      .split("\n")
      .flatMap((l) => {
        const section = /^## section "([^"]+)"/u.exec(l)?.[1];
        const title = / · ([a-z]+ (?:one|two))\b/u.exec(l)?.[1];
        return section !== undefined ? [`[${section}]`] : title !== undefined ? [title] : [];
      })
      .join(", ");
  expect(order()).toBe("[moss], moss one, moss two, [reed], reed one, reed two, [sedge], sedge one, sedge two");
  return { file, dir, order };
}

const READ = "Read otherwise than typed:";

it.each([
  ["between two slides of another section", [[1, "03z.md"]], "[moss], moss one, moss two, [reed], reed one, moss one, reed two, [sedge], sedge one, sedge two", "reed"],
  ["with another of its section's", [[1, "03y.md"], [2, "03z.md"]], "[moss], moss one, moss two, [reed], reed one, moss one, moss two, reed two, [sedge], sedge one, sedge two", "reed"],
  ["at the end of the deck", [[1, "09.md"]], "[moss], moss one, moss two, [reed], reed one, reed two, [sedge], sedge one, sedge two, moss one", "sedge"],
  ["between two other sections", [[1, "04z.md"]], "[moss], moss one, moss two, [reed], reed one, reed two, moss one, [sedge], sedge one, sedge two", "reed"],
] as const)("is in the section it stands in, copied to stand %s", async (_, copies, is, section) => {
  const { file, dir, order } = await sections();
  for (const [n, to] of copies) copyFileSync(slidePath(file, n), join(dir, to));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(order()).toBe(is);
  const said = s.text.slice(s.text.indexOf(READ)).split("\n").slice(1, 1 + copies.length);
  expect(said).toEqual(
    copies.map(([, to]) => `- slides/${to} line 1: the copy stands with the slides of section "${section}" and is in that section, not in "moss" as the slide it copies`),
  );
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("stays in the section it names beside a slide of it, and nothing is said", async () => {
  const { file, dir, order } = await sections();
  copyFileSync(slidePath(file, 1), join(dir, "02z.md"));
  copyFileSync(slidePath(file, 5), join(dir, "05z.md"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(order()).toBe("[moss], moss one, moss two, moss one, [reed], reed one, reed two, [sedge], sedge one, sedge one, sedge two");
  expect(s.text).not.toContain(READ);
});

it("is written with the words changed on it and the other slides' changes of the same save", async () => {
  const { file, dir, order } = await sections();
  copyFileSync(slidePath(file, 1), join(dir, "03z.md"));
  for (const [path, from, to] of [[join(dir, "03z.md"), "moss one", "moss two"], [slidePath(file, 5), "sedge one", "sedge two"]] as const)
    writeFileSync(path, readFileSync(path, "utf8").replace(from, to));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(order()).toBe("[moss], moss one, moss two, [reed], reed one, moss two, reed two, [sedge], sedge two, sedge two");
});
