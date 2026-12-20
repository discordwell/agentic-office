// ao find looks for the words in what the folder's lines say, not in their anchors: letters that only an anchor holds
// are nowhere in the deck, and words a line holds are still found on it.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Every file of the deck's folder, its anchors taken out: the words a find may match. */
function wordsOf(file: string): string {
  const dir = `${file}.ao`;
  const files = ["deck.md", "theme.md", ...readdirSync(join(dir, "slides")).map((f) => `slides/${f}`)];
  return files
    .map((f) => readFileSync(join(dir, f), "utf8"))
    .join("\n")
    .replace(/\{[a-z0-9]{6}\}/gu, "")
    .toLowerCase();
}

it("finds no line by letters only its anchor holds, and still finds the line's words", async () => {
  const file = written("Medlar harvest.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "${layout}"\ntitle: Medlar harvest\ncontent:\n  Rows one to four were picked\n  The late rows wait a week\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  const words = wordsOf(file);
  const anchors = [...readFileSync(slidePath(file, 2), "utf8").matchAll(/\{([a-z0-9]{6})\}/gu)].map(
    (m) => m[1] ?? "",
  );
  const probe = anchors
    .flatMap((a) => [0, 1, 2, 3].map((i) => a.slice(i, i + 3)))
    .find((t) => /^[a-z]{3}$/u.test(t) && !words.includes(t));
  expect(probe).toBeDefined();
  const P = (probe ?? "").toUpperCase();
  const none = await ao("find", file, P);
  expect(none.text.split("\n")[0]).toMatch(new RegExp(`^"${P}" is nowhere in Medlar harvest\\.pptx: `, "u"));
  const some = await ao("find", file, "late rows");
  expect(some.text).toMatch(/^- slides\/02-\S+ line \d+: \{[a-z0-9]+\} • The late rows wait a week$/mu);
});
