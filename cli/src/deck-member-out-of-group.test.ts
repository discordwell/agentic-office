// A group's member whose lines are written out of the group, at the slide's top level: a save moves no piece out of
// its group, so the line is named with what to write instead, not passed over as asking nothing; with the group's own
// line deleted too, the group's deletion waits for the member's line, so no word leaves the file. Followed, the
// advice saves.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a timeline of three steps, a group; its file's lines. */
async function timeline(): Promise<{ file: string; lines: string[] }> {
  const file = written("Fulling.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: fulling plan",
      "pieces · timeline",
      "  - heading: soak",
      "    text: tubs filled",
      "  - heading: beat",
      "    text: mallets ready",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return { file, lines: readFileSync(slidePath(file, 2), "utf8").split("\n") };
}

/** The lines with the first step's text box block written after the group at the top level; its anchor. */
function outdented(lines: readonly string[]): { lines: string[]; member: string } {
  const g = lines.findIndex((l) => / group "/u.test(l));
  const end = lines.findIndex((l, i) => i > g && !l.startsWith("  "));
  const m = lines.findIndex((l, i) => i > g && / text box · .* words /u.test(l));
  const k = lines.findIndex((l, i) => i > m && !l.startsWith("    "));
  const block = lines.slice(m, k).map((l) => l.slice(2));
  const rest = [...lines.slice(0, m), ...lines.slice(k)];
  const at = end - (k - m);
  return {
    lines: [...rest.slice(0, at), ...block, ...rest.slice(at)],
    member: /^\{([a-z0-9]+)\}/u.exec(block[0] ?? "")?.[1] ?? "",
  };
}

const said = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

it("names a member written out of its group, and the advice followed saves its words in a new piece", async () => {
  const { file, lines } = await timeline();
  const group = /^\{([a-z0-9]+)\} group "/mu.exec(lines.join("\n"))?.[1] ?? "";
  const { lines: out, member } = outdented(lines);
  writeFileSync(slidePath(file, 2), out.join("\n"));
  const saved = await ao("save", file);
  expect({ exit: saved.exit, said: said(saved.text) }).toEqual({
    exit: 1,
    said: [
      expect.stringContaining(
        `not written: {${member}} is a member of the group {${group}}: a save moves no piece out of its group or into one: write its lines back under the group's line {${group}}, as its other members, or delete them and write a new piece with its words where it goes`,
      ),
    ],
  });
  // Followed: the member's lines deleted, a new text box written with its words.
  const now = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const m = now.findIndex((l) => l.startsWith(`{${member}} `));
  const k = now.findIndex((l, i) => i > m && !l.startsWith("  "));
  writeFileSync(
    slidePath(file, 2),
    [...now.slice(0, m), "text box · x 0.60 y 5.40 w 6.00 h 1.00: soak", "  tubs filled", ...now.slice(k)].join("\n"),
  );
  const again = await ao("save", file);
  const after = readFileSync(slidePath(file, 2), "utf8");
  expect({
    exit: again.exit,
    said: said(again.text),
    member: after.includes(`{${member}}`),
    words: ["soak", "tubs filled", "beat", "mallets ready"].filter((w) => !after.includes(w)),
  }).toEqual({ exit: 0, said: [], member: false, words: [] });
});

it("keeps the group whose line is deleted while a member is written out of it, and every word", async () => {
  const { file, lines } = await timeline();
  const { lines: out } = outdented(lines);
  writeFileSync(slidePath(file, 2), out.filter((l) => !/ group "/u.test(l)).join("\n"));
  const saved = await ao("save", file);
  const after = readFileSync(slidePath(file, 2), "utf8");
  expect({
    exit: saved.exit,
    group: / group "/u.test(after),
    words: ["soak", "tubs filled", "beat", "mallets ready"].filter((w) => !after.includes(w)),
  }).toEqual({ exit: 1, group: true, words: [] });
});
