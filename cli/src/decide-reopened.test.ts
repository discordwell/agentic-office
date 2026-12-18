// A pending change the author made in an earlier session on the file is decided by a ↳ line turned to reject or
// accept, though SOURCE_DATE_EPOCH dates every session's saves alike: a session's turn takes no date the file's own
// changes by the author already carry. A ↳ line a save cannot decide is put back pending, not to the line above it.
import { afterEach, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  removeCopies();
});

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const AUTHOR = "Tamsin Vell";
const KILN =
  p("The kiln fires at dusk.") + p("Glaze the pots first.") + p("Stack the shelves loosely.");
const words = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => /^\{/u.test(l))
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

it.each([
  ["reject", "alone", "The kiln fires at dusk."],
  ["reject", "beside a tracked edit", "The kiln fires at dusk."],
  ["accept", "alone", "The kiln fires at noon."],
] as const)(
  "%s of an earlier session's own change, %s, is written after the folder is closed and opened again",
  async (choice, beside, line) => {
    vi.stubEnv("SOURCE_DATE_EPOCH", "1796644800");
    const file = wordFile("Kiln log.docx", KILN);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("at dusk", "at noon")));
    expect((await runAo(["save", file, "--track", "--author", AUTHOR], {})).exit).toBe(0);
    await runAo(["close", file], {});
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) => {
        const turned = l.replace(/^(\s*↳ )pending /u, `$1${choice} `);
        return beside === "alone" ? turned : turned.replace("shelves loosely", "shelves tightly");
      }),
    );
    const s = await runAo(["save", file, "--track", "--author", AUTHOR], {});
    const first = /<w:p[ >][\s\S]*?<\/w:p>/u.exec(mainXml(file))?.[0] ?? "";
    expect(
      { exit: s.exit, line: words(file)[0], marked: /<w:(?:ins|del) /u.test(first) },
      s.text,
    ).toEqual({
      exit: 0,
      line,
      marked: false,
    });
  },
);

it("a ↳ line a save cannot decide is to be written back pending", async () => {
  const hers = 'w:author="Ottilie Grisewood" w:date="2026-12-01T09:00:00Z"';
  const file = wordFile(
    "Notes.docx",
    p("The hall opens at nine.") +
      `<w:p><w:r><w:t xml:space="preserve">Bring </w:t></w:r><w:moveFrom w:id="5" ${hers}><w:r><w:t xml:space="preserve">your own </w:t></w:r></w:moveFrom><w:r><w:t>cups.</w:t></w:r></w:p>`,
  );
  await runAo(["open", file], {});
  const pending = bodyLines(file).find((l) => /^\s*↳ pending /u.test(l)) ?? "";
  editBody(file, (ls) => ls.map((l) => (l === pending ? l.replace("pending", "accept") : l)));
  const s = await runAo(["save", file], {});
  expect(s.text).toContain(`write instead: ${pending.trim()}`);
});
