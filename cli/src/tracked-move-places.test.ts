// A bookmark stays where it is when its paragraph is moved with changes tracked, and goes with the old place once the
// move is accepted. So a save that moves a clause marks its new place too and leads each reference to the clause, and
// the contents list's entry for it, there as a tracked change: accepted or rejected, each leads to the clause.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { begin, entriesOf, fld, para, run, table, withTocStyles } from "./testing/toc.ts";
import { noteRef, partText, wordMadeFile } from "./testing/word-notes.ts";
import { mainXml, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const HEADS = ["Moorings", "Oars", "Guests", "Lamps"] as const;
const code = (words: string): string =>
  `<w:r><w:instrText xml:space="preserve"> ${words} </w:instrText></w:r>`;
const field = (words: string, shown: string): string =>
  `${fld("begin")}${code(words)}${fld("separate")}${run(shown)}${fld("end")}`;
const line = (runs: string, style = ""): string =>
  `<w:p>${style === "" ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${runs}</w:p>`;
const entry = (words: string, k: number): string => {
  const link = `<w:hyperlink w:anchor="_Toc20${k}">${run(`${k + 1}. ${words}`)}<w:r><w:tab/></w:r>${field(`PAGEREF _Toc20${k} \\h`, "1")}</w:hyperlink>`;
  return line(`${k === 0 ? begin(' TOC \\o "1-3" \\h \\z \\u ') : ""}${link}`, "TOC1");
};
const mark = (id: number, name: string, inner: string): string =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;
const heading = (words: string, k: number): string =>
  line(mark(k, `_Toc20${k}`, mark(10 + k, `_Ref${k}`, run(words))), "DockHead");

/** Rules of a rowing club: a contents list, 1. Moorings to 4. Lamps, and `more`, which refers to 3. Guests. */
function clubRules(more: readonly string[]): string {
  const file = wordMadeFile(
    "Club rules.docx",
    [
      ...HEADS.map(entry),
      line(fld("end")),
      ...HEADS.flatMap((words, k) => [heading(words, k), para(`${words} are seen to by the club.`)]),
      ...more,
    ].join(""),
    {
      numbering: {
        abstracts:
          '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="DockHead"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
        nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
      },
      footnotes: [`Told in clause </w:t></w:r>${field("REF _Ref2 \\r \\h", "3")}<w:r><w:t>.`],
    },
  );
  withStyles(
    file,
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="DockHead"><w:name w:val="Dock Head"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
  );
  return withTocStyles(file);
}

const REFERS = [
  line(`${run("A guest signs in as clause ")}${field("REF _Ref2 \\r \\h", "3")}${run(" says, on page ")}${field("PAGEREF _Ref2 \\h", "1")}${run(".")}`),
  line(`${run("See ")}${field("REF _Ref2 \\h", "Guests")}${run(" and clause ")}${field("REF _Ref3 \\r \\h", "4")}${run(".")}${noteRef("footnote", 1)}`),
  table(line(`${run("Clause ")}${field("REF _Ref2 \\r \\h", "3")}`)),
];

/** The clause of these words, its heading and the line under it, moved above the first clause. */
const toTop =
  (words: string) =>
  (lines: string[]): string[] => {
    const at = lines.findIndex((l) => l.endsWith(`⟩ ${words}`));
    if (at < 0) return lines;
    const clause = lines.splice(at, 2);
    return lines.toSpliced(lines.findIndex((l) => l.endsWith(`⟩ ${HEADS[0]}`)), 0, ...clause);
  };

async function saved(file: string, edit: (lines: string[]) => string[]): Promise<{ exit: number; text: string }> {
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, edit);
  return runAo(["save", file], {});
}

/** A part once Word has taken every change or none: what goes with a paragraph moved away, its bookmarks too, is gone. */
function decided(xml: string, how: "accept" | "reject"): string {
  const [moved, gone] = how === "accept" ? ["w:moveFrom", "w:del"] : ["w:moveTo", "w:ins"];
  return xml
    .replace(/<w:p>(?:(?!<\/w:p>).)*<\/w:p>/gsu, (p) =>
      p.includes(`<${moved} `) || p.includes(`<w:rPr><${gone} `) ? "" : p,
    )
    .replace(new RegExp(`<${gone} [^>]*[^/]>.*?</${gone}>`, "gsu"), "")
    .replace(/<w:hyperlink [^>]*><\/w:hyperlink>/gu, "")
    .replace(/w:delInstrText/gu, "w:instrText");
}

/** Each code of `part` that leads to a bookmark, with the words of the body's paragraph it then leads to. */
function ledTo(file: string, how: "accept" | "reject", part?: string): string[] {
  const body = decided(mainXml(file), how);
  const paras = [...body.matchAll(/<w:p>(?:(?!<\/w:p>).)*<\/w:p>/gsu)].map((m) => m[0]);
  const at = (name: string): string => {
    const p = paras.find((x) => x.includes(`w:name="${name}"`)) ?? "nowhere";
    return p.replace(/<w:delText.*?<\/w:delText>|<[^>]*>/gsu, "");
  };
  const xml = part === undefined ? body : decided(partText(file, part), how);
  return [...xml.matchAll(/ (REF|PAGEREF|HYPERLINK \\l) "?(\w+)"? |w:anchor="(\w+)"/gu)].map(
    (m) => `${m[1]?.endsWith("REF") === true ? m[1] : "link"}: ${at(m[2] ?? m[3] ?? "")}`,
  );
}
const refersTo = (words: string): string[] => [`REF: ${words}`, `PAGEREF: ${words}`, `REF: ${words}`, "REF: Lamps", `REF: ${words}`];

/** What leads to a bookmark once every change is taken, or none: the contents list, then the references. */
function expectLed(file: string, heads: readonly string[], clause: string): void {
  const accepted = ledTo(file, "accept");
  const list = heads.flatMap((h) => [`link: ${h}`, `PAGEREF: ${h}`]);
  expect(accepted.slice(0, list.length)).toEqual(list);
  expect(accepted.slice(list.length)).toEqual(refersTo(clause));
  expect(ledTo(file, "reject").slice(-5)).toEqual(refersTo("Guests"));
  expect(ledTo(file, "accept", "/word/footnotes.xml")).toEqual([`REF: ${clause}`]);
  expect(ledTo(file, "reject", "/word/footnotes.xml")).toEqual(["REF: Guests"]);
}

describe("a clause moved with changes tracked", () => {
  it("is where each reference and its entry in the contents list lead, accepted or rejected", async () => {
    const file = clubRules(REFERS);
    const out = await saved(file, toTop("Guests"));
    expect(out.exit, out.text).toBe(0);
    expect(out.text).not.toContain("deleted ⟦");
    const lines = bodyLines(file).filter((l) => !/^\s*↳/u.test(l));
    expect(entriesOf(lines)).toEqual(["1. Guests⇥1", "2. Moorings⇥1", "3. Oars⇥1", "4. Lamps⇥1"]);
    expectLed(file, ["Guests", "Moorings", "Oars", "Lamps"], "Guests");
    expect(lines.find((l) => l.includes("A guest signs in"))).toMatch(/clause ⟦field REF[^⟧]*: "1"⟧ says/u);
    expect(partText(file, "/word/footnotes.xml")).toContain('<w:t xml:space="preserve">1</w:t>');
  });

  it("with its heading's words changed is where they lead too", async () => {
    const file = clubRules(REFERS);
    const out = await saved(file, (lines) => toTop("Guests")(lines).map((l) => l.replace(/⟩ Guests$/u, "⟩ Guests and friends")));
    expect(out.exit, out.text).toBe(0);
    expectLed(file, ["Guests and friends", "Moorings", "Oars", "Lamps"], "Guests and friends");
  });

  it("goes in a later save too, once an earlier one changed the numbers", async () => {
    const file = clubRules(REFERS);
    const first = await saved(file, (lines) => {
      const at = lines.findIndex((l) => l.endsWith("⟩ Oars"));
      return at < 0 ? lines : lines.toSpliced(at, 0, "# Keys", "Keys are kept by the club.");
    });
    expect(first.exit, first.text).toBe(0);
    editBody(file, toTop("Guests"));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    const accepted = ledTo(file, "accept");
    expect(accepted.filter((l) => !/Moorings|Oars|Lamps|Keys/u.test(l))).toEqual([
      "link: Guests",
      "PAGEREF: Guests",
      ...refersTo("Guests").filter((l) => l !== "REF: Lamps"),
    ]);
    expect(ledTo(file, "reject").slice(-5)).toEqual(refersTo("Guests"));
  });

  it("stays, and the clauses above it move, while a link leads to it that no tracked change leads elsewhere", async () => {
    const link = `<w:hyperlink w:anchor="_Ref2">${run("who may come")}</w:hyperlink>`;
    const file = clubRules([...REFERS.slice(0, 2), line(`${run("See ")}${link}${run(".")}`)]);
    const out = await saved(file, toTop("Guests"));
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toMatch(/moved "Moorings"/u);
    expect(out.text).not.toMatch(/moved "Guests"/u);
    for (const how of ["accept", "reject"] as const)
      expect(ledTo(file, how).slice(-5)).toEqual([...refersTo("Guests").slice(0, 4), "link: Guests"]);
    const lines = bodyLines(file).filter((l) => !/^\s*↳/u.test(l));
    expect(entriesOf(lines)).toEqual(["1. Guests⇥1", "2. Moorings⇥1", "3. Oars⇥1", "4. Lamps⇥1"]);
  });
});
