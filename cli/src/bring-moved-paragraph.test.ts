// ao bring of a whole paragraph a reviewer moved, as Word writes it: the paragraph mark's w:moveFrom or w:moveTo in
// its w:pPr, the move range starting after that w:pPr and ending after the paragraph. It comes in as one move in that
// form under the reviewer's name and date: accepting it moves the paragraph, rejecting it gives the file back, and the
// file holds a move, no deletion and no insertion. Also the form with the range marks between paragraphs, two
// paragraphs in one move, words changed where the paragraph lands, a list item moved within its list, a paragraph
// moved into and out of a table cell, and a move one half of which clashes, left out whole.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BRIONY = 'w:author="Briony Quennell" w:date="2026-12-09T10:00:00Z"';
const LATER = 'w:author="Briony Quennell" w:date="2026-12-09T10:20:00Z"';
const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${r(t)}</w:p>`;
const LINES = [
  "The Thistlemoor Allotment Society meets on the second Tuesday of each month.",
  "Each plot holder pays a rent of twelve pounds a season.",
  "The gates open at six and lock at sunset.",
  "Hosepipes may be used only before nine in the morning.",
  "Bonfires are allowed in November alone.",
  "Tools go back to the shed by the east fence.",
  "The committee reports to the holders at the autumn meeting.",
  "Lost tools go to the hut beside the water butts.",
  "Children work only with a holder beside them.",
];
const line = (k: number): string => LINES[k] as string;
const plain = (...ks: number[]): string[] => ks.map((k) => p(line(k)));
let ids = 500;

/** Paragraphs moved away or to their new place as Word writes them: the range after the first w:pPr, its end after the last paragraph. */
function word(side: "From" | "To", texts: readonly string[], name: string, pPr = ""): string {
  const range = ++ids;
  return texts
    .map((t, k) => {
      const start =
        k === 0 ? `<w:move${side}RangeStart w:id="${range}" ${BRIONY} w:name="${name}"/>` : "";
      const end = k === texts.length - 1 ? `<w:move${side}RangeEnd w:id="${range}"/>` : "";
      return `<w:p><w:pPr>${pPr}<w:rPr><w:move${side} w:id="${++ids}" ${BRIONY}/></w:rPr></w:pPr>${start}<w:move${side} w:id="${++ids}" ${BRIONY}>${r(t)}</w:move${side}></w:p>${end}`;
    })
    .join("");
}

/** The same with the range marks between paragraphs, around the moved ones. */
function between(side: "From" | "To", texts: readonly string[], name: string): string {
  const range = ++ids;
  const paras = texts.map(
    (t) =>
      `<w:p><w:pPr><w:rPr><w:move${side} w:id="${++ids}" ${BRIONY}/></w:rPr></w:pPr><w:move${side} w:id="${++ids}" ${BRIONY}>${r(t)}</w:move${side}></w:p>`,
  );
  return `<w:move${side}RangeStart w:id="${range}" ${BRIONY} w:name="${name}"/>${paras.join("")}<w:move${side}RangeEnd w:id="${range}"/>`;
}

/** As LibreOffice writes it: the range ends inside the paragraph, after its words, and the mark has an end tag. */
function libre(side: "From" | "To", t: string, name: string): string {
  const range = ++ids;
  return `<w:p><w:pPr><w:rPr><w:move${side} w:id="${++ids}" ${BRIONY}></w:move${side}></w:rPr></w:pPr><w:move${side}RangeStart w:id="${range}" ${BRIONY} w:name="${name}"/><w:move${side} w:id="${++ids}" ${BRIONY}>${r(t)}</w:move${side}><w:move${side}RangeEnd w:id="${range}"/></w:p>`;
}

const lines = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l.trim() !== "" && !/^\s*↳ |^\[/u.test(l))
    .map((l) => l.replace(/\{[^}]*\}\s*/gu, ""));

/** The folder's lines of a file whose body is `body`, as ao open lays them out. */
async function linesOf(body: string): Promise<string[]> {
  const file = wordFile("Looked.docx", body);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return lines(file);
}

/** Every pending line of the folder turned to `choice`, and saved. */
async function decided(file: string, choice: "accept" | "reject"): Promise<void> {
  editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*)↳ pending /u, `$1↳ ${choice} `)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
}

/**
 * ao bring of a copy with `copy`'s body into a file with `file`'s; then Accept All gives the lines of a file with
 * `accepted`'s body, and Reject All the file's own. Returns the brought main part.
 */
async function broughtAndDecided(file: string, copy: string, accepted: string): Promise<string> {
  const before = await linesOf(file);
  const after = await linesOf(accepted);
  const merged = wordFile("Plots.docx", file);
  const said = await runAo(["bring", merged, wordFile("Plots (Briony).docx", copy)], {});
  expect(said.exit, said.text).toBe(0);
  expect(said.text).not.toContain("Not brought as it stood");
  const xml = mainXml(merged);
  await decided(merged, "accept");
  expect(lines(merged)).toEqual(after);
  expect(mainXml(merged)).not.toMatch(/<w:move(?:From|To)\b/u);
  expect((await runAo(["undo", merged], {})).exit).toBe(0);
  await decided(merged, "reject");
  expect(lines(merged)).toEqual(before);
  expect(mainXml(merged)).not.toMatch(/<w:move(?:From|To)\b/u);
  return xml;
}

/** The merged file holds the move in Word's form under the reviewer's name and date, each half with its range, one name. */
function wordForm(xml: string, paragraphs: number): void {
  for (const side of ["From", "To"]) {
    const mark = `<w:move${side} w:id="\\d+" ${BRIONY}(?:/>|></w:move${side}>)</w:rPr></w:pPr>`;
    expect(xml.match(new RegExp(`<w:rPr>${mark}`, "gu")), side).toHaveLength(paragraphs);
    const start = new RegExp(
      `${mark}<w:move${side}RangeStart w:id="(\\d+)" ${BRIONY} w:name="([^"]+)"/><w:move${side} w:id="\\d+" ${BRIONY}>`,
      "u",
    ).exec(xml);
    expect(start, side).not.toBeNull();
    expect(xml).toMatch(
      new RegExp(`</w:p><w:move${side}RangeEnd w:id="${start?.[1] ?? ""}"/>`, "u"),
    );
  }
  const names = [...xml.matchAll(/<w:move(?:From|To)RangeStart [^>]*w:name="([^"]+)"/gu)].map(
    (m) => m[1],
  );
  expect(names).toHaveLength(2);
  expect(names[0]).toBe(names[1]);
}

const FILE = plain(0, 1, 2, 3, 4, 5, 6, 7, 8).join("");

describe("ao bring of a whole moved paragraph", () => {
  it("brings a paragraph moved up as one move in Word's form, with no deletion or insertion", async () => {
    const copy = [
      ...plain(0),
      word("To", [line(5)], "move1"),
      ...plain(1, 2, 3, 4),
      word("From", [line(5)], "move1"),
      ...plain(6, 7, 8),
    ].join("");
    const xml = await broughtAndDecided(FILE, copy, plain(0, 5, 1, 2, 3, 4, 6, 7, 8).join(""));
    wordForm(xml, 1);
    expect(xml).not.toMatch(/<w:(?:del|ins) /u);
  });

  it("brings a paragraph moved down", async () => {
    const copy = [
      ...plain(0),
      word("From", [line(1)], "move7"),
      ...plain(2, 3, 4, 5, 6),
      word("To", [line(1)], "move7"),
      ...plain(7, 8),
    ].join("");
    const xml = await broughtAndDecided(FILE, copy, plain(0, 2, 3, 4, 5, 6, 1, 7, 8).join(""));
    wordForm(xml, 1);
    expect(xml).not.toMatch(/<w:(?:del|ins) /u);
  });

  it("brings two paragraphs moved together as one move", async () => {
    const two = [line(3), line(4)];
    const copy = [
      ...plain(0, 1, 2),
      word("From", two, "move3"),
      ...plain(5, 6, 7),
      word("To", two, "move3"),
      ...plain(8),
    ].join("");
    const xml = await broughtAndDecided(FILE, copy, plain(0, 1, 2, 5, 6, 7, 3, 4, 8).join(""));
    wordForm(xml, 2);
    expect(xml).not.toMatch(/<w:(?:del|ins) /u);
  });

  it("brings a move whose range marks stand between paragraphs, in Word's form", async () => {
    const copy = [
      ...plain(0),
      between("To", [line(5)], "move2"),
      ...plain(1, 2, 3, 4),
      between("From", [line(5)], "move2"),
      ...plain(6, 7, 8),
    ].join("");
    const xml = await broughtAndDecided(FILE, copy, plain(0, 5, 1, 2, 3, 4, 6, 7, 8).join(""));
    wordForm(xml, 1);
  });

  it("brings a move as LibreOffice writes it, its range ending inside the paragraph, in Word's form", async () => {
    const copy = [
      ...plain(0),
      libre("To", line(5), "move11"),
      ...plain(1, 2, 3, 4),
      libre("From", line(5), "move11"),
      ...plain(6, 7, 8),
    ].join("");
    const xml = await broughtAndDecided(FILE, copy, plain(0, 5, 1, 2, 3, 4, 6, 7, 8).join(""));
    wordForm(xml, 1);
    expect(xml).not.toMatch(/<w:(?:del|ins) /u);
  });

  it("brings words the reviewer changed where the paragraph landed with the move", async () => {
    const range = ++ids;
    const landed =
      `<w:p><w:pPr><w:rPr><w:moveTo w:id="${++ids}" ${BRIONY}/></w:rPr></w:pPr><w:moveToRangeStart w:id="${range}" ${BRIONY} w:name="move4"/>` +
      `<w:moveTo w:id="${++ids}" ${BRIONY}>${r("Tools go back to the ")}</w:moveTo>` +
      `<w:moveTo w:id="${++ids}" ${BRIONY}><w:del w:id="${++ids}" ${LATER}><w:r><w:delText>shed</w:delText></w:r></w:del></w:moveTo>` +
      `<w:ins w:id="${++ids}" ${LATER}>${r("store")}</w:ins>` +
      `<w:moveTo w:id="${++ids}" ${BRIONY}>${r(" by the east fence.")}</w:moveTo></w:p><w:moveToRangeEnd w:id="${range}"/>`;
    const copy = [
      ...plain(0),
      landed,
      ...plain(1, 2, 3, 4),
      word("From", [line(5)], "move4"),
      ...plain(6, 7, 8),
    ].join("");
    const accepted = [
      ...plain(0),
      p("Tools go back to the store by the east fence."),
      ...plain(1, 2, 3, 4, 6, 7, 8),
    ].join("");
    const xml = await broughtAndDecided(FILE, copy, accepted);
    expect(xml).toMatch(
      new RegExp(
        `<w:moveTo w:id="\\d+" ${BRIONY}><w:del w:id="\\d+" ${LATER}><w:r><w:delText xml:space="preserve">shed</w:delText></w:r></w:del></w:moveTo>`,
        "u",
      ),
    );
    expect(xml).toMatch(
      new RegExp(
        `<w:ins w:id="\\d+" ${LATER}><w:r><w:t xml:space="preserve">store</w:t></w:r></w:ins>`,
        "u",
      ),
    );
  });

  it("brings a list item moved within its list", async () => {
    const item =
      '<w:pStyle w:val="ListNumber"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>';
    const steps = ["Weed the beds.", "Turn the compost.", "Water the seedlings.", "Lock the gate."];
    const list = (order: readonly number[]): string[] => order.map((k) => p(steps[k] ?? "", item));
    const copy = [
      ...plain(0),
      ...list([0]),
      word("To", [steps[2] ?? ""], "move5", item),
      ...list([1]),
      word("From", [steps[2] ?? ""], "move5", item),
      ...list([3]),
    ].join("");
    const xml = await broughtAndDecided(
      [...plain(0), ...list([0, 1, 2, 3])].join(""),
      copy,
      [...plain(0), ...list([0, 2, 1, 3])].join(""),
    );
    wordForm(xml, 1);
    expect(xml.match(/<w:numId w:val="2"\/>/gu)).toHaveLength(5);
  });

  // Not checked in Word: the form ao expects Word to write for a paragraph moved into or out of a table cell is the
  // body's, inside the w:tc, the range ending after the moved paragraph within the cell.
  const cell = (...paras: string[]): string =>
    `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
  const table = (first: string): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(p("Plot"))}${cell(p("Rent"))}</w:tr><w:tr>${cell(first, p("North"))}${cell(p("Twelve pounds"))}</w:tr></w:tbl>`;
  const SHARED = "Shared with the pond plot.";

  it("brings a paragraph moved into a table cell", async () => {
    const body = (moved: string, into: string): string =>
      [...plain(0), moved, table(into), ...plain(2)].join("");
    const xml = await broughtAndDecided(
      body(p(line(1)), ""),
      body(word("From", [line(1)], "move6"), word("To", [line(1)], "move6")),
      body("", p(line(1))),
    );
    wordForm(xml, 1);
  });

  it("brings a paragraph moved out of a table cell", async () => {
    const body = (moved: string, out: string): string =>
      [...plain(0), table(moved), out, ...plain(2)].join("");
    const xml = await broughtAndDecided(
      body(p(SHARED), ""),
      body(word("From", [SHARED], "move8"), word("To", [SHARED], "move8")),
      body("", p(SHARED)),
    );
    wordForm(xml, 1);
  });
});

describe("ao bring of a move that cannot come whole", () => {
  it("leaves both halves out when one clashes with another copy's change, and names both", async () => {
    const OTTOLINE = 'w:author="Ottoline Fairbrass" w:date="2026-12-08T16:00:00Z"';
    const first = [
      ...plain(0, 1, 2, 3, 4),
      `<w:p>${r("Tools go back to the ")}<w:del w:id="40" ${OTTOLINE}><w:r><w:delText xml:space="preserve">shed </w:delText></w:r></w:del>${r("by the east fence.")}</w:p>`,
      ...plain(6, 7, 8),
    ].join("");
    const moved = [
      ...plain(0),
      word("To", [line(5)], "move10"),
      ...plain(1, 2, 3, 4),
      word("From", [line(5)], "move10"),
      ...plain(6, 7, 8),
    ].join("");
    const file = wordFile("Plots.docx", FILE);
    const said = await runAo(
      [
        "bring",
        file,
        wordFile("Plots (Ottoline).docx", first),
        wordFile("Plots (Briony).docx", moved),
      ],
      {},
    );
    expect(said.exit, said.text).toBe(0);
    const left = said.text
      .split("\n")
      .filter((l) => l.startsWith("- ") && l.includes("Briony Quennell"));
    expect(
      left.some((l) => l.startsWith('- Clash in "Tools go back to the shed by the east fence."')),
    ).toBe(true);
    expect(left.some((l) => l.includes("not brought either"))).toBe(true);
    const xml = mainXml(file);
    expect(xml).not.toMatch(/<w:move(?:From|To)/u);
    expect(xml).toMatch(new RegExp(`<w:del w:id="\\d+" ${OTTOLINE}>`, "u"));
  });
});
