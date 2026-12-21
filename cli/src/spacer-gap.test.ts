// A line with no words typed to space a heading off is refused with a line that widens the gap: the heading's space
// before made 12 pt more than its style gives, whether a line of the body has that style yet or not, and that line,
// written, saves a change.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";

/** A new file of these lines, saved. */
async function made(name: string, lines: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes(END))]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

/** The refusal's line for body.md line `n`, and the line it offers in its place. */
function offered(text: string, n: number): string | undefined {
  const said = text.split("\n").find((l) => l.startsWith(`- body.md line ${n}: `)) ?? "";
  expect(said).toContain("in body.md it is no paragraph");
  return / its space: (.*)$/u.exec(said)?.[1];
}

/** `wordless` and `after` typed before the end line. */
const typed = (wordless: string, after: string) => (ls: string[]) =>
  ls.flatMap((l) => (l.includes(END) ? [wordless, after, l] : [l]));

it("offers a heading its style spaces 12 pt more before than that, which saves", async () => {
  const file = await made("Moth count.docx", [
    "# Moth count",
    "Moths were counted twice.",
    "## Beetles",
    "Beetles hid under the bark.",
  ]);
  const para = bodyLines(file).find((l) => l.endsWith("Moths were counted twice.")) ?? "";
  const like = /^\{([0-9a-z]{6})\}/u.exec(para)?.[1] ?? "";
  editBody(file, typed(`[like {${like}}]`, "## Spiders"));
  const refused = await runAo(["save", file], {});
  expect(refused.exit, refused.text).toBe(1);
  const line = offered(refused.text, 5);
  expect(line).toBe("[24 pt before] ## Spiders");
  editBody(file, (ls) =>
    ls.flatMap((l) => (l.startsWith("[like") ? [] : [l === "## Spiders" ? (line ?? l) : l])),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const p = /<w:p>(?:(?!<\/w:p>).)*Spiders/su.exec(mainXml(file))?.[0] ?? "";
  expect(p).toContain('w:before="480"');
});

it("reads the space of a style no line has yet from the file", async () => {
  const file = await made("Moth log.docx", ["# Moth log", "Moths were counted twice."]);
  editBody(file, typed("⍽", "## Spiders"));
  const refused = await runAo(["save", file], {});
  expect(refused.exit, refused.text).toBe(1);
  expect(offered(refused.text, 3)).toBe("[24 pt before] ## Spiders");
});
