// A column typed between two cells a merge spans is refused: every row's typed cell stays in the folder as written,
// not the first row's alone, the reason is in words with what to write, and the next save refuses the same column
// rather than rows of unequal length.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TYPED = ["Oarlocks", "m1", "m2", "m3"];

it("keeps each row's typed cell of a column refused inside a merge", async () => {
  const file = written("Ottermere.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Skiff tally",
      "content:",
      "  | Skiff | Tally | Prow |",
      "  | Ebbstone | Corrack | 9 |",
      "  | Fasker | Grisby | 2 |",
      "  | Fore | Aft | 1 |",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  await ao("close", file);
  // The header's first two cells merged across, as PowerPoint writes it: the first spans two, the second continues it.
  const merged = partsRewritten(
    readFileSync(file),
    (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
    (xml) => {
      const row = xml.indexOf("<a:tr");
      const [one = 0, two = 0] = [...xml.matchAll(/<a:tc(?=[ >])/gu)]
        .map((m) => m.index)
        .filter((i) => i > row);
      return `${xml.slice(0, one)}<a:tc gridSpan="2"${xml.slice(one + 5, two)}<a:tc hMerge="1"${xml.slice(two + 5)}`;
    },
  );
  writeFileSync(file, merged);
  await ao("open", file);
  const path = slidePath(file, 2);
  let k = 0;
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(/^( {2}\| \{[a-z0-9]+\} [^|]+\| )/gmu, (m) => `${m}${TYPED[k++] ?? ""} | `),
  );
  const s = await ao("save", file);
  const refused = s.text.split("\n").filter((l) => /not written/iu.test(l) && / line \d+:/u.test(l));
  const rows = readFileSync(path, "utf8").split("\n").filter((l) => /^ {2}\|/u.test(l));
  expect(rows.map((r) => TYPED.some((t) => r.includes(`| ${t} |`)))).toEqual([true, true, true, true]);
  expect(refused).toHaveLength(1);
  expect(refused[0]).not.toMatch(/[a-z]+_[a-z0-9_]+/u);
  expect(refused[0]).toMatch(/before or after/u);
  expect((await ao("save", file)).text).not.toMatch(/no longer have/u);
});
