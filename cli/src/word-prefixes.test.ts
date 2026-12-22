// A save writes the same into a Word file whatever its parts call their namespaces: a library may write ns0 for
// Office's w, and may declare a prefix on the one element that uses it, so new markup carries or finds each name it
// needs. Each kind of save is done on a file in Office's prefixes and on its twin in others, and the two are read back
// in the same prefixes.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { officePrefixes, renamePrefixes, undeclared, type Naming } from "./testing/prefixes.ts";
import { drawing } from "./testing/toc.ts";
import { wordFile, wordFileWithParts, withComments, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, rPr = ""): string =>
  `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...inner: readonly string[]): string => `<w:p>${inner.join("")}</w:p>`;
const styled = (style: string, ...inner: readonly string[]): string =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${inner.join("")}</w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(run(text))}</w:tc>`;
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
const field = (code: string, shown: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const PICTURE =
  '<w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Picture 1" descr="A slope of young trees"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic></wp:inline></w:drawing></w:r>';
const CONTROL =
  '<w:sdt><w:sdtPr><w:alias w:val="Tenant"/><w:id w:val="41"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>Name of the tenant</w:t></w:r></w:sdtContent></w:sdt>';
const TICK =
  '<w:sdt><w:sdtPr><w:id w:val="42"/><w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>';
const MATH = "<m:oMath><m:r><m:t>a=2</m:t></m:r></m:oMath>";
const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
/** A style each file of a join has under one name and another look. */
const CLAUSE =
  '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Clause"><w:name w:val="Clause"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>';
const BODY = [
  styled("Heading1", '<w:bookmarkStart w:id="90" w:name="Orchard"/>', run("Orchard lease"), '<w:bookmarkEnd w:id="90"/>'),
  para(run("The lease runs for "), run("ten", "<w:rPr><w:b/></w:rPr>"), run(" years.")),
  para(run("The rent is due in spring."), '<w:r><w:footnoteReference w:id="1"/></w:r>'),
  para('<w:hyperlink w:anchor="Rent">', run("See the rent."), "</w:hyperlink>"),
  para(run("The hedge stays "), '<w:ins w:id="70" w:author="Wenna Polglaze" w:date="2026-12-01T09:00:00Z">', run("uncut "), "</w:ins>", run("in June.")),
  para('<w:commentRangeStart w:id="5"/>', run("The gate is shared."), '<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>'),
  para(run("The slope: "), PICTURE),
  para(run("Let to "), CONTROL),
  para(TICK, run(" Fenced")),
  para(run("The yield is "), MATH, run(".")),
  para(run("Printed on page "), field("PAGE", "1")),
  table(["Tree", "Rows"], ["Pear", "12"], ["Quince", "4"]),
  '<w:p><w:pPr><w:pStyle w:val="Clause"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>No sheep.</w:t></w:r></w:p>',
  para(run("Bound in green.")),
  para(run("Signed at the farm.")),
  `<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader1"/>${PAGE}</w:sectPr>`,
].join("");

function lease(): string {
  const file = wordFileWithParts(
    "Orchard lease.docx",
    BODY,
    [{ id: "rIdHeader1", file: "header1.xml", kind: "header", blocks: para(run("Orchard papers")) }],
    { notes: ["In the first week of April."], title: "Orchard lease", props: { author: "A. Writer" } },
  );
  withStyles(file, CLAUSE);
  withComments(
    file,
    `<w:comment w:id="5" w:author="Elowen Carnsew" w:date="2026-12-03T14:15:00Z" w:initials="EC">${para(run("With whom?"))}</w:comment>`,
  );
  return file;
}

const at = (file: string, path: string): string => join(`${file}.ao`, path);
const change = (file: string, path: string, from: RegExp | string, to: string): void => {
  const was = readFileSync(at(file, path), "utf8");
  const now = was.replace(from, to);
  expect(now, `${path} holds ${String(from)}`).not.toBe(was);
  writeFileSync(at(file, path), now);
};
const body =
  (from: RegExp | string, to: string) =>
  (file: string): void =>
    change(file, "body.md", from, to);
const under =
  (words: string, ...lines: string[]) =>
  (file: string): void =>
    editBody(file, inserted(words, ...lines));

const note =
  (line: string) =>
  (file: string): void =>
    writeFileSync(at(file, "notes.md"), `${readFileSync(at(file, "notes.md"), "utf8").trimEnd()}\n${line}\n`);

interface Save {
  readonly edits: readonly ((file: string) => void)[];
  readonly flags?: readonly string[];
}
const SAVES: Readonly<Record<string, Save>> = {
  "words, looks, lists, tables, notes, links and fields": {
    edits: [
      body("due in spring", "due in autumn"),
      body("(#Rent)", "(#Orchard)"),
      body("A slope of young trees", "A slope of pear trees"),
      body("⟦equation a=2⟧", "⟦equation a=3⟧"),
      body("| Pear ", "| [shaded E2EFDA] Pear "),
      body("Signed at the farm.", "[centered · 12 pt before] **Signed** at [the farm](https://example.org/farm).[^2]"),
      under("Printed on page", 'Bound on page ⟦field PAGE: "1"⟧', "Kept in a tin.[^e1]"),
      under("in June.", "# The trees", "A paragraph more.", "- pears", "- quinces", "  1. early", "  2. late"),
      under("  2. late", "", "| Month | Work |", "| May | Prune |", "", "⟦equation (a)/(b)⟧"),
      (file) => change(file, "notes.md", "first week", "second week"),
      note("[^2]: Before noon."),
      note("[^e1]: A blue one."),
    ],
  },
  "a form's fields filled and made, and the file locked to them": {
    edits: [
      body("Name of the tenant", "Corwen Varrick"),
      body("⟦check box ☐⟧", "⟦check box ☒⟧"),
      under("in June.", 'Name: ⟦control "Your name"⟧', "Kind: ⟦control · Pear, Quince⟧", "From: ⟦control · date⟧", "⟦check box ☐⟧ Agreed"),
      (file) => change(file, "styles.md", 'restrict editing "none"', 'restrict editing "forms only"'),
    ],
  },
  "the same kinds tracked": {
    edits: [
      body("due in spring", "due in autumn"),
      body("Signed at the farm.", "[centered] **Signed** at the farm."),
      body("Name of the tenant", "Corwen Varrick"),
      under("in June.", "A paragraph more.", "- pears", "- quinces", 'Name: ⟦control "Your name"⟧', "⟦check box ☐⟧ Agreed"),
      under("Quince |", "| Medlar | 2 |"),
      (file) => editBody(file, (ls) => ls.filter((l) => !l.includes("Bound in green."))),
    ],
    flags: ["--track"],
  },
  "comments, answers to them and a change accepted": {
    edits: [
      under("in June.", '↳ comment on "hedge": Which side?'),
      under("With whom?", "↳ reply #1: With the mill."),
      body(/↳ pending( [^\n]*uncut)/u, "↳ accept$1"),
      body("comment #1", "resolved #1"),
    ],
  },
  "a change of a reviewer's set aside in a comment": {
    edits: [body(/↳ pending( [^\n]*uncut)/u, "↳ comment$1")],
  },
  "a section, its header and page, a style and the title": {
    edits: [
      under("in June.", "⟦section break · next page⟧"),
      body("] ⟦end of the document⟧", " · own header] ⟦end of the document⟧"),
      body("[A4 portrait", "[A4 landscape"),
      (file) => change(file, "header-footer.md", "Orchard papers", "Orchard records"),
      (file) => change(file, "styles.md", "18 pt before", "30 pt before"),
      (file) => change(file, "styles.md", 'title "Orchard lease"', 'title "Orchard lease, signed"'),
    ],
  },
};

/** What the file's parts say, in Office's prefixes, with the ids and times a save makes anew left out. */
function parts(file: string): Record<string, string> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return Object.fromEntries(
    packageParts(opened.doc).flatMap(({ name, xml }) =>
      xml === null
        ? []
        : [
            [
              name,
              officePrefixes(xml.text)
                .replaceAll(/ xmlns:\w+="[^"]*"/gu, "")
                .replaceAll(/(date(?:Utc)?|modified)(="|[^>]*>)20[^"<]*/gu, "$1$2now")
                .replaceAll("<", "\n<")
                .replaceAll(/((?:para|durable)Id(?:Parent)?|itemID)="[^"]*"/gu, '$1="id"'),
            ],
          ],
    ),
  );
}

async function ran(...args: string[]): Promise<string> {
  const out = await runAo(args, {});
  expect(out.exit, out.text).toBe(0);
  expect(out.text).not.toMatch(/Not saved|Not written/u);
  return out.text;
}

const NAMINGS: readonly Naming[] = [
  "numbered on the root",
  "on each element",
  "with no prefix for the root's",
  "by each other's prefixes",
];

/** The parts of a lease once this save is in it, its namespaces named `naming`'s way before, or as Office names them. */
async function saved({ edits, flags = [] }: Save, naming: Naming | null): Promise<Record<string, string>> {
  const file = lease();
  if (naming !== null) renamePrefixes(file, naming);
  await ran("open", file, ...flags);
  for (const edit of edits) edit(file);
  await ran("save", file);
  expect(undeclared(file)).toEqual([]);
  return parts(file);
}

/** The parts of a letter once two copies are brought into it: words changed and added, a comment, a clash. */
async function brought(naming: Naming | null): Promise<Record<string, string>> {
  const change = (who: string, was: string, now: string): string => {
    const by = `w:author="${who}" w:date="2026-12-01T09:00:00Z"`;
    return `<w:del w:id="71" ${by}><w:r><w:delText xml:space="preserve">${was}</w:delText></w:r></w:del><w:ins w:id="72" ${by}>${run(now)}</w:ins>`;
  };
  const gate = run("The gate is shared.");
  const letter = (name: string, rent: string, shared: string, at: string): string =>
    wordFile(name, para(run("The rent is due in "), rent, run(".")) + para(shared) + para(run(`Signed at the ${at}.`)));
  const file = letter("Letter.docx", run("spring"), gate, "farm");
  const asked = `<w:commentRangeStart w:id="0"/>${gate}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`;
  const one = letter("Letter (Wenna).docx", change("Wenna Polglaze", "spring", "autumn"), asked, "farm");
  withComments(
    one,
    `<w:comment w:id="0" w:author="Wenna Polglaze" w:date="2026-12-03T14:15:00Z" w:initials="WP">${para(run("With whom?"))}</w:comment>`,
  );
  const two = letter("Letter (Corwen).docx", change("Corwen Varrick", "spring", "May"), gate, "mill");
  if (naming !== null) for (const f of [file, one]) renamePrefixes(f, naming);
  await ran("bring", file, one, two);
  expect(undeclared(file)).toEqual([]);
  return parts(file);
}

/** Two joins' parts: the lease first and another file after it, and the other way round. */
async function joined(naming: Naming | null): Promise<Record<string, string>[]> {
  const file = lease();
  if (naming !== null) renamePrefixes(file, naming);
  const more = wordFile("Rules.docx", styled("Heading1", run("Rules")) + styled("Clause", run("Shut the gate.")));
  withStyles(more, CLAUSE.replace('w:val="20"', 'w:val="30"'));
  const made = [];
  for (const [name, ...from] of [["a.docx", file, more], ["b.docx", more, file]] as const) {
    const whole = join(dirname(more), name);
    await ran("new", whole, "--from", ...from);
    expect(undeclared(whole)).toEqual([]);
    made.push(parts(whole));
  }
  return made;
}

describe("a Word file whose parts name their namespaces another way", () => {
  it.each(Object.entries(SAVES))("takes %s as one in Office's own prefixes does", async (_, save) => {
    const plain = await saved(save, null);
    for (const naming of NAMINGS) expect(await saved(save, naming), naming).toEqual(plain);
  });

  it("takes more comments, notes and lists in the parts a save made as one in Office's own prefixes does", async () => {
    const twice = async (naming: Naming | null): Promise<Record<string, string>> => {
      const file = lease();
      await ran("open", file);
      under("in June.", '↳ comment on "hedge": Which side?', "- pears")(file);
      body("Signed at the farm.", "Signed at the farm.[^e1]")(file);
      note("[^e1]: Before noon.")(file);
      await ran("save", file, "--close");
      if (naming !== null) renamePrefixes(file, naming);
      await ran("open", file);
      under("Which side?", "↳ reply #2: The south side.")(file);
      body("comment #1", "resolved #1")(file);
      under("Bound in green.", '↳ comment on "green": Or in red?', "", "1. early")(file);
      body("Bound in green.", "Bound in green.[^e2]")(file);
      note("[^e2]: At the mill.")(file);
      await ran("save", file);
      expect(undeclared(file)).toEqual([]);
      return parts(file);
    };
    const plain = await twice(null);
    for (const naming of NAMINGS) expect(await twice(naming), naming).toEqual(plain);
  });

  it.each(NAMINGS)("is tracked where its Track Changes setting is on, and its drawing says what it leaves out, %s", async (naming) => {
    const file = lease();
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
    if (!opened.ok) throw new Error(opened.refusal.detail);
    const settings = packageParts(opened.doc).find((p) => p.name === "/word/settings.xml");
    const text = (settings?.xml?.text ?? "").replace("<w:defaultTabStop", "<w:trackRevisions/><w:defaultTabStop");
    const on = replaceParts(opened.doc, [{ part: "/word/settings.xml" as PartName, text }]);
    if (!on.ok) throw new Error(on.refusal.detail);
    writeFileSync(file, savePackage(on.doc));
    renamePrefixes(file, naming);
    const look = await runAo(["look", file], drawing([["Orchard lease"]]));
    expect(look.text).toMatch(/^Not drawn: the file's .*pending change.*Wenna Polglaze/mu);
    await ran("open", file);
    body("ten", "twelve")(file);
    await ran("save", file);
    expect(parts(file)["/word/document.xml"]).toMatch(/<w:ins [^>]*w:author="Agent"[^>]*>(?:(?!<\/w:ins>).)*twelve/su);
  });

  it("takes in the changes and comments of its copies as one in Office's own prefixes does", async () => {
    const plain = await brought(null);
    expect(Object.keys(plain)).toContain("/word/comments.xml");
    for (const naming of NAMINGS) expect(await brought(naming), naming).toEqual(plain);
  });

  it("joins with another as one in Office's own prefixes does, before it and after it", async () => {
    const plain = await joined(null);
    for (const naming of NAMINGS) expect(await joined(naming), naming).toEqual(plain);
  });
});
