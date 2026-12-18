// ao's review of a whole paragraph moved as Word writes it: the paragraph mark's w:moveFrom or w:moveTo in its w:pPr,
// the move range starting after that w:pPr and ending after the paragraph (LibreOffice ends it inside the paragraph,
// after its words). The mark is half of the move as its words are, so turning the move's lines to accept moves the
// paragraph and turning them to reject keeps it where it stood.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, copied, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BRIONY = 'w:author="Briony Quennell" w:date="2026-12-09T10:00:00Z"';
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string): string => `<w:p>${r(t)}</w:p>`;
const LINES = [
  "The Thistlemoor Allotment Society meets on the second Tuesday of each month.",
  "Each plot holder pays a rent of twelve pounds a season.",
  "The gates open at six and lock at sunset.",
  "Tools go back to the shed by the east fence.",
  "Children work only with a holder beside them.",
];
const plain = (...ks: number[]): string => ks.map((k) => p(LINES[k] ?? "")).join("");

/** A paragraph moved away or to its new place as Word writes it. */
function word(side: "From" | "To", t: string, range: number, ids: number): string {
  return `<w:p><w:pPr><w:rPr><w:move${side} w:id="${ids}" ${BRIONY}/></w:rPr></w:pPr><w:move${side}RangeStart w:id="${range}" ${BRIONY} w:name="move1"/><w:move${side} w:id="${ids + 1}" ${BRIONY}>${r(t)}</w:move${side}></w:p><w:move${side}RangeEnd w:id="${range}"/>`;
}

/** The same as LibreOffice writes it: the range ends inside the paragraph, after its words. */
function libre(side: "From" | "To", t: string, range: number, ids: number): string {
  return `<w:p><w:pPr><w:rPr><w:move${side} w:id="${ids}" ${BRIONY}></w:move${side}></w:rPr></w:pPr><w:move${side}RangeStart w:id="${range}" ${BRIONY} w:name="move1"/><w:move${side} w:id="${ids + 1}" ${BRIONY}>${r(t)}</w:move${side}><w:move${side}RangeEnd w:id="${range}"/></w:p>`;
}

const lines = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l.trim() !== "" && !/^\s*↳ |^\[/u.test(l))
    .map((l) => l.replace(/\{[^}]*\}\s*/gu, ""));

async function decided(file: string, choice: "accept" | "reject"): Promise<void> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*)↳ pending /u, `$1↳ ${choice} `)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
}

it.each([
  ["Word", word],
  ["LibreOffice", libre],
] as const)(
  "accepts a whole paragraph moved as %s writes it, moving it, and rejects it, keeping it where it stood",
  async (_, form) => {
    const moved = `${plain(0)}${form("To", LINES[3] ?? "", 7, 1)}${plain(1, 2)}${form("From", LINES[3] ?? "", 8, 3)}${plain(4)}`;
    const file = wordFile("Plots.docx", moved);
    const other = copied(file, "Plots again.docx");
    await decided(file, "accept");
    expect(lines(file)).toEqual([0, 3, 1, 2, 4].map((k) => LINES[k]));
    expect(mainXml(file)).not.toMatch(/<w:move(?:From|To)\b/u);
    await decided(other, "reject");
    expect(lines(other)).toEqual(LINES);
    expect(mainXml(other)).not.toMatch(/<w:move(?:From|To)\b/u);
  },
);
