// Faults of joins and cuts that cost somebody words, a comment or a section: each has its test here. The rules themselves
// are in join*.test.ts, join/laws.test.ts and cut/.
import { expect, test } from "vitest";
import { compare, cut, type Edit, type JoinOptions, type Versions, type WordChange, type WordJoined, join } from "./index.ts";
import { changed, compared, linesOf, named, NOW, texts } from "./testing/calls.ts";
import { cutOf, joined as joinedCut } from "./testing/cuts.ts";
import { commented, field, HEADING, ITEM, marked, noteMark, para, partOf, replaced, run, table, tracked, word } from "./testing/word.ts";

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Ann Teal", now: NOW, tracked: false, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`joined as a ${r.format}`);
  return r;
}
const brief = (changes: readonly WordChange[]): unknown[] => changes.map((c) => [c.kind, c.was, c.now]);
const lines = (...some: readonly string[]): Uint8Array => word(some.map((l) => para(run(l))).join(""));
const [LOFT, NEEDLES, TAR] = ["The loft is swept weekly.", "The needles are kept dry.", "The tar is kept outside."] as const;

test("the same words changed by both are a clash that prefer settles for all that stands near them", async () => {
  const [theirs, now] = [lines("The barn swept daily."), lines("The shed swept weekly.")];
  const from = lines("The loft swept weekly.");
  const r = await joined({ base: from, theirs, now });
  expect(await texts(r.file)).toEqual(["The shed swept weekly."]);
  expect(r.clashes).toMatchObject([{ base: "The loft swept weekly.", theirs: "The barn swept daily.", now: "The shed swept weekly.", stands: "now", line: await named(r.file, "shed") }]);
  const other = await joined({ base: from, theirs, now }, { prefer: "theirs" });
  expect(await texts(other.file)).toEqual(["The barn swept daily."]);
  expect(other.clashes).toMatchObject([{ stands: "theirs" }]);
});

test("a sum that one side changed stands, though the other typed on in that line at the same time and a figure is between", async () => {
  const clause = "The tenant shall pay £500 within 30 days of each notice.";
  for (const typed of [`${clause.slice(0, -1)} in writing.`, `${clause} Late payment costs 5 pounds.`]) {
    const r = await joined({ base: lines(LOFT, clause, TAR), theirs: lines(LOFT, typed, TAR), now: lines(LOFT, clause.replace("£500", "£560"), TAR) }, { prefer: "theirs" });
    expect([(await texts(r.file))[1], r.clashes]).toEqual([typed.replace("£500", "£560"), []]);
  }
});

const [SWEPT, KEPT, SHUT] = ["The loft is swept weekly. The needles are kept dry by the door.", TAR, "The gate is shut at dusk."] as const;
const [HEAD, TAIL] = ["The loft is swept weekly. ", "The needles are kept dry by the door."] as const;
type Line = readonly [id: number, text: string];
/** `named`: with the names that Word gives paragraphs. */
const file = (named: boolean, some: readonly Line[]): Uint8Array => word(some.map(([id, text]) => para(run(text), named ? { id: `1B00000${id}` } : {})).join(""));
interface Case {
  readonly says: string;
  readonly base: readonly Line[];
  readonly theirs: readonly Line[];
  readonly now: readonly Line[];
  readonly reads: readonly string[];
}
const BASE: readonly Line[] = [[1, SWEPT], [2, KEPT], [3, SHUT]];
const CASES: readonly Case[] = [
  { says: "a line typed in front of the first, and Backspace that makes the next two one", base: [[1, HEAD], [2, TAIL], [3, SHUT]], theirs: [[7, KEPT], [1, HEAD + TAIL], [3, SHUT]], now: [[1, HEAD], [2, TAIL], [3, "The gate is shut at nine."]], reads: [KEPT, HEAD + TAIL, "The gate is shut at nine."] },
  { says: "Enter, and another line changed", base: BASE, theirs: [[1, HEAD], [7, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT], [2, KEPT], [3, "The gate is shut at nine."]], reads: [HEAD, TAIL, KEPT, "The gate is shut at nine."] },
  { says: "Enter, where the second half keeps the name", base: BASE, theirs: [[7, HEAD], [1, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT], [2, KEPT], [3, "The gate is shut at nine."]], reads: [HEAD, TAIL, KEPT, "The gate is shut at nine."] },
  { says: "Enter, and a word of the first half changed", base: BASE, theirs: [[1, HEAD], [7, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT.replace("loft", "barn")], [2, KEPT], [3, SHUT]], reads: ["The barn is swept weekly. ", TAIL, KEPT, SHUT] },
  { says: "Enter, and a word of the second half changed", base: BASE, theirs: [[1, HEAD], [7, TAIL], [2, KEPT], [3, SHUT]], now: [[1, SWEPT.replace("door", "stove")], [2, KEPT], [3, SHUT]], reads: [HEAD, "The needles are kept dry by the stove.", KEPT, SHUT] },
  { says: "Enter in the first of two lines that read alike", base: [[1, SWEPT], [2, SWEPT], [3, SHUT]], theirs: [[1, HEAD], [7, TAIL], [2, SWEPT], [3, SHUT]], now: [[1, SWEPT], [2, SWEPT], [3, SHUT]], reads: [HEAD, TAIL, SWEPT, SHUT] },
  { says: "Enter in the second of two lines that read alike", base: [[1, SWEPT], [2, SWEPT], [3, SHUT]], theirs: [[1, SWEPT], [2, HEAD], [7, TAIL], [3, SHUT]], now: [[1, SWEPT], [2, SWEPT], [3, SHUT]], reads: [SWEPT, HEAD, TAIL, SHUT] },
  { says: "Backspace, and another line changed", base: BASE, theirs: [[1, `${SWEPT} ${KEPT}`], [3, SHUT]], now: [[1, SWEPT], [2, KEPT], [3, "The gate is shut at nine."]], reads: [`${SWEPT} ${KEPT}`, "The gate is shut at nine."] },
  { says: "Backspace, and a word of the first line changed", base: BASE, theirs: [[1, `${SWEPT} ${KEPT}`], [3, SHUT]], now: [[1, SWEPT.replace("loft", "barn")], [2, KEPT], [3, SHUT]], reads: [`${SWEPT.replace("loft", "barn")} ${KEPT}`, SHUT] },
];


test("a line cut in two, or two made one, keeps each word once beside what the other side did there, and is as it was when taken back", async () => {
  for (const { says, base, theirs, now, reads } of CASES)
    for (const how of [true, false]) {
      const v = { base: file(how, base), theirs: file(how, theirs), now: file(how, now) };
      const r = await joined(v);
      expect([await texts(r.file), r.clashes], says).toEqual([reads, []]);
      expect(r.changes.map((c) => c.kind), says).not.toContain("moved");
      const back = await joined({ base: r.file, theirs: v.now, now: r.file });
      const left = await compare(v.now, back.file);
      expect(left.ok && left.changes, says).toEqual([]);
    }
});

test("a comment that one side put on a line or a row keeps it where the other took it out, and is told with the clash", async () => {
  const file = (line: string, cell: string, more = {}): Uint8Array => word(para(line) + para(run(NEEDLES)) + table([["Tern", "9"], [cell, "4"]]), more);
  const from = file(run(LOFT), "Skiff");
  const asked = word(para(commented(3, run(LOFT))) + para(run(NEEDLES)) + table([["Tern", "9"], ["Skiff", "4"]]).replace(run("4"), commented(4, run("4"))), { comments: { 3: "Who does it?", 4: "Since when?" } });
  const without = word(para(run(NEEDLES)) + table([["Tern", "9"]]));
  for (const prefer of ["now", "theirs"] as const)
    for (const [theirs, now, stands] of [[asked, without, "theirs"], [without, asked, "now"]] as const) {
      const r = await joined({ base: from, theirs, now }, { prefer, tracked: false });
      expect((await linesOf(r.file)).filter((l) => !l.text.includes("⟦table")).map((l) => [l.text, l.comments.map((c) => c.text)])).toEqual([[LOFT, ["Who does it?"]], [NEEDLES, []], ["| Tern | 9 |", []], ["| Skiff | 4 |", ["Since when?"]]]);
      expect(r.clashes.map((c) => [c.stands, c.comments]).sort()).toEqual([[stands, ["Since when?"]], [stands, ["Who does it?"]]]);
    }
  const [only] = (await compared(from, asked)).changes.map((c) => c.id);
  const one = await joined({ base: from, theirs: asked, now: without }, { only: [only ?? ""], tracked: false });
  expect((await linesOf(one.file)).flatMap((l) => l.comments.map((c) => [l.text, c.text]))).toEqual([[LOFT, "Who does it?"]]);
});

test("the end of a section that is taken out of a cut goes from the whole file, with a first page of its own too, and comes back as it was", async () => {
  const paper = '<w:pgSz w:w="12240" w:h="15840"/>';
  const [paragraph, end] = [/<w:p(?: [^>]*)?><w:pPr><w:sectPr>(?:(?!<\/w:p>).)*<\/w:p>/u, /<w:sectPr>(?:(?!<\/w:sectPr>).)*<\/w:sectPr>(?=<\/w:pPr>)/u];
  for (const props of [paper, `${paper}<w:titlePg/>`])
    for (const out of [paragraph, end]) {
      const from = word(para(run("One.")) + para(run("Two.")) + para("", { props: `<w:sectPr>${props}</w:sectPr>`, id: "11110003" }) + para(run("Three.")) + para(run("Four.")));
      const all = await linesOf(from);
      const at = all.findIndex((l) => l.text === "Two.");
      const base = await cut(from, all.slice(at, at + 3).map((l) => l.line));
      if (!base.ok) throw new Error(JSON.stringify(base.refused));
      const gone = await joinedCut({ base, theirs: replaced(base.file, "/word/document.xml", (xml) => xml.replace(out, "")), now: from }, { tracked: false });
      expect([partOf(gone.file).match(/<w:sectPr/gu)?.length, gone.changes[0]?.kind]).toEqual([1, "removed"]);
      expect(partOf((await joinedCut({ base: gone.cut, theirs: base.file, now: gone.file }, { tracked: false })).file)).toBe(partOf(from));
    }
});

test("a row brings its whole table into a cut, which an editor needs", async () => {
  const rows = [["Berth", "Length"], ["Tern", "9 m"], ["Heron", "7 m"]];
  const some = await cutOf(word(para(run(LOFT)) + table(rows) + para(run(TAR))), "Heron |");
  expect((await texts(some.file)).slice(1, 4)).toEqual(rows.map((r) => `| ${r.join(" | ")} |`));
  expect(some.places.blocks).toMatchObject([{ at: 1, count: 6 }]);
});

const plainly = (xml: string): string => xml.replace(/ xml:space="preserve"| w14:paraId="[^"]*"|(?<=<w:bookmark\w+) w:id="\d+"/gu, "").replace(/<\/w:t><\/w:r><w:r><w:t>/gu, "");

test("an edit taken back gives the file as it was: its words and looks, tracked changes, and what comments and bookmarks stand on", async () => {
  const words = "We asked three firms, and Heron offered the best cover.";
  const file = word(
    para(run("Cover for the boats"), { props: HEADING, id: "1A2B3C4D" }) +
      para(run("We asked three firms, and ") + marked("_Ref7", 7, commented(3, run("Heron offered the best"))) + run(" cover."), { id: "2A2B3C4D" }) +
      para(run("The ") + tracked("ins", 9, "new ") + run("needles are kept dry."), { id: "3A2B3C4D" }) +
      table([["Boat", "Berth"], ["Tern", "9"]]),
    { comments: { 3: "At which price?" } },
  );
  const [head, line, needles, row] = [await named(file, "Cover for"), await named(file, "three firms"), await named(file, "needles"), await named(file, "Tern")];
  const edits: readonly Edit[][] = [
    [{ line: head, text: "# **Cover for the boats**" }],
    [{ line, text: "Heron offered the best." }],
    [{ line, text: "" }],
    [{ line, text: words.replace("three firms, and Heron", "Heron") }, { line: needles, text: "The new needles are kept in a tin." }],
    [{ remove: line }, { after: row, text: "The oars are oiled." }],
    [{ remove: row }],
  ];
  for (const some of edits)
    for (const how of [true, false]) {
      const { file: after } = await changed(file, some, { tracked: how });
      const back = await joined({ base: after, theirs: file, now: after }, { tracked: false });
      expect(brief((await compared(file, back.file)).changes)).toEqual([]);
      expect(plainly(partOf(back.file))).toBe(plainly(partOf(file)));
    }
});

test("where both sides put the first footnote in, each stands once, and a join taken back leaves the other one as it was", async () => {
  const noted = (on: string, text: string): Uint8Array => word([LOFT, NEEDLES].map((l) => para(run(l) + (l === on ? noteMark(1) : ""))).join(""), { footnotes: { 1: text } });
  const [theirs, now] = [noted(LOFT, "By the cox."), noted(NEEDLES, "In a tin.")];
  const r = await joined({ base: lines(LOFT, NEEDLES), theirs, now });
  expect(await texts(r.file)).toEqual([`${LOFT}[^1]`, `${NEEDLES}[^2]`, "[^1]: By the cox.", "[^2]: In a tin."]);
  const back = await joined({ base: theirs, theirs: lines(LOFT, NEEDLES), now: r.file });
  expect(await texts(back.file)).toEqual(await texts(now));
});

test("a reference follows its clause directly, or tracked under the caller's name", async () => {
  const see = para(run("See ") + field("REF _Ref1 \\r \\h", "1") + run("."));
  const keys = para(marked("_Ref1", 1, run("Keys")), { props: ITEM });
  const [base, theirs] = [word(keys + see), word(para(run("Ropes"), { props: ITEM }) + keys + see)];
  for (const how of [true, false]) {
    const r = await joined({ base, theirs, now: base }, { tracked: how });
    expect((await texts(r.file)).at(-1)).toBe('See ⟦field REF: "2"⟧.');
    expect(new Set([...partOf(r.file).matchAll(/w:author="([^"]*)"/gu)].map((m) => m[1]))).toEqual(new Set(how ? ["Ann Teal"] : []));
  }
});
