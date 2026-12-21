// Spaces or tabs written before a line's anchor are no part of the line: the line is that anchored paragraph, and its
// edit saves. A new plain line's spaces before its words name no list level, so the file's paragraph starts at its
// words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";
const NOTICE = [
  "The ferry to the outer skerry runs at dawn.",
  "Bring a flask and a dry coat.",
  "Tickets are sold on the quay.",
];

const body = (file: string): string => join(`${file}.ao`, "body.md");
/** Each paragraph's words in the file's main part, in order, as written. */
const paragraphs = (file: string): string[] =>
  mainXml(file)
    .split("</w:p>")
    .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""))
    .filter((t) => t !== "");

/** A new notice of three paragraphs, saved, and its body's anchors. */
async function notice(): Promise<{ readonly file: string; readonly anchors: string[] }> {
  const file = written("ferry notice.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  writeFileSync(body(file), `${[...NOTICE, END].join("\n")}\n`);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const anchors = readFileSync(body(file), "utf8")
    .split("\n")
    .flatMap((l) => /^\{[0-9a-z]{6}\}/u.exec(l)?.[0] ?? []);
  expect(anchors).toHaveLength(3);
  return { file, anchors };
}

it("reads a line with spaces or a tab before its anchor as that anchor's paragraph", async () => {
  const { file, anchors } = await notice();
  const [a, b, c] = anchors;
  writeFileSync(
    body(file),
    `${[
      ` ${a} ${NOTICE[0]}`,
      `\t${b} Bring a flask, a dry coat and gloves.`,
      `   ${c} ${NOTICE[2]}`,
      END,
    ].join("\n")}\n`,
  );
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toContain("two lines ran into one");
  expect(saved.exit, saved.text).toBe(0);
  expect(paragraphs(file)).toEqual([
    NOTICE[0],
    "Bring a flask, a dry coat and gloves.",
    NOTICE[2],
  ]);
});

it("writes a new line typed with spaces before its words from its first word", async () => {
  const { file, anchors } = await notice();
  writeFileSync(
    body(file),
    `${[...NOTICE.map((l, k) => `${anchors[k] ?? ""} ${l}`), "  Dogs ride free on a lead.", END].join("\n")}\n`,
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(paragraphs(file)).toEqual([...NOTICE, "Dogs ride free on a lead."]);
});
