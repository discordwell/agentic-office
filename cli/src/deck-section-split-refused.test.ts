// Slides whose head lines would put one section in two places, by files renamed to sort inside another section or by a
// head line naming another section in a section's middle, are refused before the save writes any of it: no slide
// moves and no section changes, so a slide the agent did not touch never ends up in another section, and the receipt
// says what to write instead and, where renamed files are back under their own names, lists the slides' files. The
// save after it has nothing to write. A new slide whose head asks for such a section is not made, which is said once,
// with what to write, and its file stays; what the save changes on the other slides is written. A deck whose file already holds a section in two places is not the save's to
// refuse: its other changes are written.
import { readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BEFORE = "[furze], furze one, furze two, [scrub], scrub one, scrub two, [sallow], sallow one, sallow two";

/** A deck of three sections of two slides each, its folder's slides directory, and its order as deck.md lists it. */
async function sections(): Promise<{ file: string; dir: string; order: () => string }> {
  const file = written("Brakeholt.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const dir = join(`${file}.ao`, "slides");
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  for (const f of readdirSync(dir)) rmSync(join(dir, f));
  ["furze", "scrub", "sallow"].forEach((section, k) =>
    ["one", "two"].forEach((n, j) =>
      writeFileSync(
        join(dir, `0${2 * k + j + 1}.md`),
        [`# slide · layout "${layout}" · section "${section}"`, `title: ${section} ${n}`, "content:", `  • ${section} ${n} notes`, ""].join("\n"),
      ),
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
  expect(order()).toBe(BEFORE);
  return { file, dir, order };
}

it("moves no slide whose files are renamed to sort inside another section and keep their own", async () => {
  const { file, dir, order } = await sections();
  // The last section's two files renamed to sort between the first section's two slides.
  for (const [from, to] of [["05-", "01a-"], ["06-", "01b-"]] as const) {
    const f = readdirSync(dir).find((x) => x.startsWith(from)) ?? "";
    renameSync(join(dir, f), join(dir, `${to}${f.slice(from.length)}`));
  }
  const s = await ao("save", file);
  expect(s.exit).toBe(1);
  expect(s.text).not.toMatch(/moved after|starts at/u);
  expect(s.text).toMatch(
    /^- slides\/01a-\S+ line 1: not written: section "furze" would stand in two places, slides \{[a-z0-9]+\}, \{[a-z0-9]+\} of section "sallow" between its slides \{[a-z0-9]+\} and \{[a-z0-9]+\}, and a deck holds a section's slides together, so this save moves no slide and sets no section: write `section "furze"` on the head line of each slide between, or rename files so that the slides of "furze" sort together$/mu,
  );
  // The renamed files are back under their own names, which the receipt lists.
  expect(s.text).toMatch(/^The slides' files now:(?:\n {2}slides\/0[1-6]-[a-z0-9]+\.md){6}$/mu);
  expect(order()).toBe(BEFORE);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("sets no section when a head line names a section a slide of another stands between", async () => {
  const { file, dir, order } = await sections();
  const f = join(dir, readdirSync(dir).find((x) => x.startsWith("04-")) ?? "");
  writeFileSync(f, readFileSync(f, "utf8").replace(/ · section "scrub"$/mu, ' · section "furze"'));
  const s = await ao("save", file);
  expect(s.exit).toBe(1);
  expect(s.text).not.toMatch(/starts at|removed/u);
  expect(s.text).toMatch(/^- slides\/04-\S+ line 1: not written: section "furze" would stand in two places, slide \{[a-z0-9]+\} of section "scrub" between its slides/mu);
  expect(order()).toBe(BEFORE);
  expect(readFileSync(f, "utf8")).toMatch(/ · section "furze"$/mu);
});

it("refuses a new slide once whose head names a section another's slides stand between, and writes the other slides", async () => {
  const { file, dir, order } = await sections();
  const typed = (n: number): string => `# slide · layout "Title Only" · section "furze"\ntitle: furze ${n}\n`;
  writeFileSync(join(dir, "03y.md"), typed(3));
  writeFileSync(join(dir, "03z.md"), typed(4));
  const other = join(dir, readdirSync(dir).find((x) => x.startsWith("05-")) ?? "");
  writeFileSync(other, readFileSync(other, "utf8").replace("sallow one notes", "sallow one cut"));
  const s = await ao("save", file);
  expect(s.exit).toBe(1);
  expect(s.text).toMatch(/^Saved Brakeholt\.pptx: 1 change written, 2 not\.$/mu);
  expect(s.text).toMatch(/^- slides\/03y\.md line 1: not written: section "furze" would stand in two places, slide \{[a-z0-9]+\} of section "scrub" between its slides \{[a-z0-9]+\} and the new slide slides\/03y\.md, .*write `section "furze"`/mu);
  expect(s.text).toMatch(/^- slides\/03z\.md line 1: not written: section "furze" would stand in two places, and what slides\/03y\.md line 1 is told goes for this slide too$/mu);
  expect(s.text).not.toMatch(/read back/u);
  expect(order()).toBe(BEFORE);
  expect(readFileSync(other, "utf8")).toMatch(/ sallow one cut$/mu);
  // Both files stay as typed; in the section they stand in, they are made.
  for (const [k, name] of [[3, "03y.md"], [4, "03z.md"]] as const) {
    expect(readFileSync(join(dir, name), "utf8")).toBe(typed(k));
    writeFileSync(join(dir, name), typed(k).replace('"furze"', '"scrub"'));
  }
  const again = await ao("save", file);
  expect(again.exit, again.text).toBe(0);
  expect(order()).toBe("[furze], furze one, furze two, [scrub], scrub one, scrub two, [sallow], sallow one, sallow two");
});

it("writes a words change on a deck whose file already holds a section in two places", async () => {
  const { file, dir, order } = await sections();
  await ao("close", file);
  // The third section given the first's name, as PowerPoint lets a person name two sections alike.
  writeFileSync(
    file,
    partsRewritten(
      readFileSync(file),
      (d) => [d.part],
      (xml) => xml.replace('<p14:section name="sallow"', '<p14:section name="furze"'),
    ),
  );
  await ao("open", file);
  expect(order()).toBe("[furze], furze one, furze two, [scrub], scrub one, scrub two, [furze], sallow one, sallow two");
  const f = join(dir, readdirSync(dir).find((x) => x.startsWith("03-")) ?? "");
  writeFileSync(f, readFileSync(f, "utf8").replace("scrub one notes", "scrub one cleared"));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/two places/u);
  expect(s.exit).toBe(0);
  expect(readFileSync(f, "utf8")).toMatch(/ scrub one cleared$/mu);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
