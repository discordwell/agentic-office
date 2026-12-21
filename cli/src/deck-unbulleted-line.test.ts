// A body line written with no bullet in a body whose lines draw one draws none: a new slide's line, a line added to a
// slide, and a line whose bullet is deleted are each written with a:buNone, their first line where the bullet stood
// (at level 1 the box's left, marL="0" indent="0"), read back with no `•`, and the receipt says a bullet came off.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ITEMS = ["A wedge of clay", "An apron", "A flask of tea"];

/** A new deck with a slide whose body is a lead-in line written with no bullet, then three bulleted lines. */
async function kiln(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Kiln morning",
      "content:",
      "  Each potter brings",
      ...ITEMS.map((x) => `  • ${x}`),
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Each paragraph of the saved deck's slides that holds words: its words and its a:pPr as written. */
function paragraphs(file: string): { words: string; pPr: string }[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return [];
  return [1, 2, 3].flatMap((n) => {
    const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:p>(.*?)<\/a:p>/gsu)].map((m) => ({
      words: [...(m[1] ?? "").matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""),
      pPr: /^<a:pPr\b[^>]*\/>|^<a:pPr\b.*?<\/a:pPr>/su.exec(m[1] ?? "")?.[0] ?? "",
    }));
  });
}

const drawsNone = (pPr: string): boolean =>
  pPr.includes("<a:buNone/>") && / marL="0"/u.test(pPr) && / indent="0"/u.test(pPr);

/** Whether the saved deck writes the paragraph of `words` with no bullet, its first line at the box's left. */
const unbulleted = (file: string, words: string): boolean | undefined => {
  const p = paragraphs(file).find((x) => x.words === words);
  return p === undefined ? undefined : drawsNone(p.pPr);
};

/** The list lines of slide 2's file in a copy opened afresh, without their anchors. */
async function listLines(file: string): Promise<string[]> {
  const text = await reread(file, 2);
  const body = text.split("\n").filter((l) => /^ {2}\{[a-z0-9]+\} /u.test(l));
  return body.slice(1).map((l) => l.replace(/^ {2}\{[a-z0-9]+\} /u, ""));
}

it("writes a new slide's body line written with no bullet with none, and its bulleted lines with theirs", async () => {
  const file = await kiln("Kiln one.pptx");
  expect(await listLines(file)).toEqual(["Each potter brings", ...ITEMS.map((x) => `• ${x}`)]);
  expect(unbulleted(file, "Each potter brings")).toBe(true);
  expect(ITEMS.map((x) => unbulleted(file, x))).toEqual([false, false, false]);
});

it("writes a line added with no bullet to a body that draws them with none", async () => {
  const file = await kiln("Kiln two.pptx");
  const path = slidePath(file, 2);
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(/^( {2}\{[a-z0-9]+\} • A flask of tea)$/mu, "$1\n  Firing starts at nine"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  expect((await listLines(file)).at(-1)).toBe("Firing starts at nine");
  expect(unbulleted(file, "Firing starts at nine")).toBe(true);
});

it("takes the bullet off a line whose `•` is deleted, says so, and keeps it off", async () => {
  const file = await kiln("Kiln three.pptx");
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace("} • An apron", "} An apron"));
  const s = await ao("save", file);
  expect({ exit: s.exit, refused: /Not saved|Not written/u.test(s.text) }).toEqual({ exit: 0, refused: false });
  expect(s.text).toMatch(/^- slides\/02-[a-z0-9]+\.md line \d+: \{[a-z0-9]+\} drawn with no bullet$/mu);
  expect(readFileSync(path, "utf8")).toMatch(/^ {2}\{[a-z0-9]+\} An apron$/mu);
  expect(unbulleted(file, "An apron")).toBe(true);
  expect(await listLines(file)).toEqual(["Each potter brings", "• A wedge of clay", "An apron", "• A flask of tea"]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("says in the receipt that a line added with no bullet among bulleted lines has none", async () => {
  const file = await kiln("Kiln four.pptx");
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  writeFileSync(path, text.replace(/^( {2}\{[a-z0-9]+\} • A flask of tea)$/mu, "$1\n  Firing starts at nine"));
  const bare = await ao("save", file);
  expect(bare.text).toMatch(
    /^- slides\/02-[a-z0-9]+\.md line \d+: a line added after \{[a-z0-9]+\}, with no bullet, as written: "Firing starts at nine"$/mu,
  );
  const again = readFileSync(path, "utf8");
  writeFileSync(path, again.replace(/^( {2}\{[a-z0-9]+\} • A flask of tea)$/mu, "$1\n  • A spare sponge"));
  const marked = await ao("save", file);
  expect(marked.text).toMatch(/^- slides\/02-[a-z0-9]+\.md line \d+: a line added after \{[a-z0-9]+\}: "A spare sponge"$/mu);
});
