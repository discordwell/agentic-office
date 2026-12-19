// A title's line replaced by a new `title:` line with the title's paragraph line left under it: the title stays (its
// deletion waits for the new line), and the new line is named in the folder's words, what to write instead, not in
// the engine's ("fill: … expected …"); followed, the advice saves the new words as the title.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("names a new title line on a slide whose title stays in the folder's words, and the advice followed saves", async () => {
  const file = written("Ledgers.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${content}"`, "title: ledger pages", "content:", "  folio one", ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const before = readFileSync(path, "utf8");
  const title = /^\{([a-z0-9]+)\} title · /mu.exec(before)?.[1] ?? "";
  writeFileSync(path, before.replace(/^\{[a-z0-9]+\} title · .*$/mu, "title: ledger leaves"));
  const saved = await ao("save", file);
  expect({
    exit: saved.exit,
    said: saved.text.split("\n").filter((l) => /^- slides\/02-[a-z0-9]+\.md line 2: not written: /u.test(l)),
    engine: /fill:|expected its words/u.test(saved.text),
  }).toEqual({
    exit: 1,
    said: [
      expect.stringMatching(
        new RegExp(`: not written: this slide holds its title already, \\{${title}\\}: write the words on that line, and delete this one$`, "u"),
      ),
    ],
    engine: false,
  });
  // Followed: the title's paragraph line under the title's line with the new words, the new line deleted.
  const lines = readFileSync(path, "utf8").split("\n");
  const para = lines.find((l) => l.endsWith(" ledger pages")) ?? "";
  const kept = lines.filter((l) => l !== "title: ledger leaves" && l !== para);
  const at = kept.findIndex((l) => l.startsWith(`{${title}} title · `));
  writeFileSync(
    path,
    [...kept.slice(0, at + 1), para.replace("ledger pages", "ledger leaves"), ...kept.slice(at + 1)].join("\n"),
  );
  const again = await ao("save", file);
  const after = readFileSync(path, "utf8");
  expect({
    exit: again.exit,
    title: new RegExp(`^\\{${title}\\} title · .*\\n  \\{[a-z0-9]+\\} ledger leaves$`, "mu").test(after),
    pages: after.includes("ledger pages"),
  }).toEqual({ exit: 0, title: true, pages: false });
});
