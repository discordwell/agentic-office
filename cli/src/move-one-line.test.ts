// A whole paragraph moved, as Word writes it, is one pending change in the folder: one ↳ line, under the paragraph
// where it now stands, and the guide's count says one. Turning that line decides the whole move: accept moves the
// paragraph, reject keeps it where it stood, and the receipt lists one change.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HERS = 'w:author="Ysolt Fennimore" w:date="2026-12-09T10:00:00Z"';
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string): string => `<w:p>${r(t)}</w:p>`;
const LINES = [
  "The orchard society meets on the first Thursday.",
  "Each member prunes two trees a season.",
  "The cider press is cleaned after every use.",
  "Ladders stay in the barn overnight.",
  "Visitors sign the book at the gate.",
];
const move = (side: "From" | "To", t: string, range: number, ids: number): string =>
  `<w:p><w:pPr><w:rPr><w:move${side} w:id="${ids}" ${HERS}/></w:rPr></w:pPr><w:move${side}RangeStart w:id="${range}" ${HERS} w:name="move1"/><w:move${side} w:id="${ids + 1}" ${HERS}>${r(t)}</w:move${side}></w:p><w:move${side}RangeEnd w:id="${range}"/>`;
/** "Ladders stay ..." moved up from between the third and the fifth paragraph to after the first. */
const MOVED = `${p(LINES[0] ?? "")}${move("To", LINES[3] ?? "", 7, 1)}${p(LINES[1] ?? "")}${p(LINES[2] ?? "")}${move("From", LINES[3] ?? "", 8, 3)}${p(LINES[4] ?? "")}`;

const texts = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => /^\{/u.test(l))
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

it("is one ↳ line under the paragraph where it lands, counted once", async () => {
  const file = wordFile("Pippin rota.docx", MOVED);
  await runAo(["open", file], {});
  const lines = bodyLines(file);
  const holds = readFileSync(join(`${file}.ao`, "README.md"), "utf8")
    .split("\n")
    .find((l) => l.startsWith("Holds:"));
  const under = lines.flatMap((l, k) => (/^\s*↳ /u.test(l) ? [lines[k - 1] ?? ""] : []));
  expect({ holds, under: under.map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, "")) }).toEqual({
    holds: "Holds: 1 pending change by Ysolt Fennimore",
    under: [LINES[3]],
  });
});

it.each([
  ["accept", [0, 3, 1, 2, 4]],
  ["reject", [0, 1, 2, 3, 4]],
] as const)("%s on its one line decides the whole move", async (choice, order) => {
  const file = wordFile("Pippin rota.docx", MOVED);
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*↳ )pending /u, `$1${choice} `)));
  const s = await runAo(["save", file], {});
  expect({ exit: s.exit, saved: /^Saved [^:]*: 1 change,/mu.test(s.text) }, s.text).toEqual({
    exit: 0,
    saved: true,
  });
  expect(texts(file).slice(0, 5)).toEqual(order.map((k) => LINES[k]));
  expect(mainXml(file)).not.toMatch(/<w:move(?:From|To)\b/u);
});
