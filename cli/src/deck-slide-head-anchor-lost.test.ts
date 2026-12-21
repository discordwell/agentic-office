// A slide's file whose head line lost its anchor, or names one the deck lacks, or is gone, while its lines keep theirs:
// the file is still that slide's, so the save edits it and says how it read the file, and nothing on the slide goes
// that no new slide takes. One whose lines are of two slides is refused whole. A new slide written in a slide's file
// takes that slide's place only once it is added.
import { readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A picture of one dot. */
const DOT = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==",
  "base64",
);

/** A deck of a cover and two slides, each a title and a picture. */
async function deck(): Promise<{ file: string; layout: string }> {
  const file = written("Sprue.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(join(dirname(file), "dot.png"), DOT);
  for (const [name, title, alt] of [
    ["01a.md", "Frit tally", "Sagger"],
    ["01b.md", "Quern tally", "Bisque"],
  ])
    writeFileSync(
      join(`${file}.ao`, "slides", name ?? ""),
      [
        `# slide · layout "${layout}"`,
        `title: ${title}`,
        "picture · x 1.00 y 2.00 w 2.00 h 2.00: dot.png",
        `  alt: ${alt}`,
        "",
      ].join("\n"),
    );
  expect((await ao("save", file)).exit).toBe(0);
  return { file, layout };
}

const text = (path: string): string => readFileSync(path, "utf8");
const headOf = (path: string): string => text(path).split("\n")[0] ?? "";
const headed = (path: string, head: (was: string) => string): void =>
  writeFileSync(path, text(path).replace(/^.*\n/u, (was) => head(was)));
const picture = /^\{[a-z0-9]+\} picture "[^"]*" · x 1\.00 y 2\.00 /mu;

it.each([
  ["lost its anchor", (h: string) => h.replace(/\{[a-z0-9]+\} /u, ""), "the head line's anchor was missing"],
  ["has an anchor of no slide", (h: string) => h.replace(/\{[a-z0-9]+\}/u, "{zz9zz9}"), "the head line's anchor {zz9zz9} is no slide's"],
  ["is gone", () => "", "the head line was missing"],
])("edits the slide whose file's head line %s, and says how it read the file", async (_, head, why) => {
  const { file } = await deck();
  const path = slidePath(file, 3);
  const [was, anchor] = [headOf(path), /\{([a-z0-9]+)\}/u.exec(headOf(path))?.[1] ?? ""];
  headed(path, head);
  writeFileSync(path, text(path).replace("Quern tally", "Quern count"));
  const s = await ao("save", file);
  expect(s.text).toContain(`: ${why}: read as slide {${anchor}}`);
  expect(s.text).not.toMatch(/slide (?:added|\{[a-z0-9]+\} deleted)/u);
  expect(headOf(slidePath(file, 3))).toBe(was);
  const now = await reread(file, 3);
  expect(now).toMatch(/Quern count/u);
  expect(now).toMatch(picture);
  expect(s.exit).toBe(0);
});

it("edits the slide whose lines stand in a file of another name with no anchor on its head line", async () => {
  const { file } = await deck();
  const path = slidePath(file, 3);
  headed(path, (h) => h.replace(/\{[a-z0-9]+\} /u, ""));
  renameSync(path, join(dirname(path), "03-quern.md"));
  const s = await ao("save", file);
  expect(s.text).toMatch(/^- slides\/03-quern\.md: the head line's anchor was missing: read as slide \{[a-z0-9]+\}$/mu);
  expect(await reread(file, 3)).toMatch(picture);
});

it("keeps the slide's number where its file is written like a new slide's round its picture", async () => {
  const { file, layout } = await deck();
  const path = slidePath(file, 3);
  const block = /^\{[a-z0-9]+\} picture .*\n(?: {2}.*\n)*/mu.exec(text(path))?.[0] ?? "";
  writeFileSync(path, `# slide 3 · layout "${layout}"\ntitle: Quern count\n${block}`);
  const s = await ao("save", file);
  expect(s.text).toMatch(/: the head line's anchor was missing: read as slide \{[a-z0-9]+\}, its slide number kept$/mu);
  const now = await reread(file, 3);
  expect(now).toMatch(/Quern count/u);
  expect(now).toMatch(picture);
  expect(now).toMatch(/ slide number · /u);
  expect(s.exit).toBe(0);
});

it("writes nothing of a slide's file with no anchor on its head line and another slide's piece on its lines", async () => {
  const { file } = await deck();
  const [two, three] = [slidePath(file, 2), slidePath(file, 3)];
  const moved = /^\{[a-z0-9]+\} picture .*\n(?: {2}.*\n)*/mu.exec(text(two))?.[0] ?? "";
  writeFileSync(two, text(two).replace(moved, ""));
  headed(three, (h) => h.replace(/\{[a-z0-9]+\} /u, ""));
  writeFileSync(three, text(three).replace("Quern tally", "Quern count").replace(/^notes /mu, `${moved}notes `));
  const mine = text(three);
  const s = await ao("save", file);
  expect(s.text).toMatch(/^Not saved: /u);
  expect(s.text).toMatch(/^- slides\/03-[a-z0-9]+\.md: not written: .* lines of slide 2 \{[a-z0-9]+\} are in it: nothing of it is written/mu);
  // The agent's file stays as it wrote it, to be given its head line; both slides keep their pictures.
  expect(text(three)).toBe(mine);
  expect(await reread(file, 2)).toMatch(picture);
  const third = await reread(file, 3);
  expect(third).toMatch(picture);
  expect(third).toMatch(/Quern tally/u);
  expect(s.exit).toBe(1);
});

it("keeps the slide in whose file a new slide is written that the save does not add", async () => {
  const { file, layout } = await deck();
  const path = slidePath(file, 3);
  writeFileSync(path, '# slide · layout "Spout"\ntitle: Tessel tally\n');
  const s = await ao("save", file);
  expect(s.text).toMatch(/no layout is named "Spout"/u);
  expect(text(path)).toBe('# slide · layout "Spout"\ntitle: Tessel tally\n');
  expect(await reread(file, 3)).toMatch(picture);
  // Its layout put right, it takes the slide's place.
  writeFileSync(path, `# slide · layout "${layout}"\ntitle: Tessel tally\n`);
  const t = await ao("save", file);
  expect(t.text).toMatch(/slide \{[a-z0-9]+\} deleted: Quern tally$/mu);
  const now = await reread(file, 3);
  expect(now).toMatch(/Tessel tally/u);
  expect(now).not.toMatch(picture);
  expect(t.exit).toBe(0);
});
