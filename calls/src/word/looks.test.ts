// How a line of a Word file looks: the look a new one takes, the words in [ ] that set one, and the marks among its words.
import { expect, it } from "vitest";
import { HEADING, para, run, table, word } from "../testing/word.ts";
import { file, itemOf, lines, p, saved, under, written } from "../testing/word-folder.ts";

const face = (text: string, look: string): string => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const GEORGIA = '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="20"/>';
const body = (text: string): string => para(face(text, GEORGIA), { props: '<w:spacing w:after="120"/><w:jc w:val="both"/>' });
const LOOK = "[Georgia 10 pt · 6 pt after · justified]";
const letter = file(
  para(face("A cover", '<w:sz w:val="56"/>'), { props: '<w:spacing w:before="2400"/><w:jc w:val="center"/>' }),
  p("Head", HEADING),
  ...["One.", "Two.", "Three."].map(body),
  para(face("By hand.", '<w:i/>'), { props: '<w:ind w:left="1440"/>' }),
);
const plain = file(p("One."), p("Two."));
const added = async (from: Uint8Array, at: string, ...typed: readonly string[]): Promise<string[]> => {
  const was = new Set(await lines(from));
  return (await saved(from, under(at, ...typed))).lines.filter((l) => !was.has(l));
};
/** The paragraphs of a saved file's text, as markup. */
const paragraphs = (xml: string): string[] => xml.match(/<w:p[ >].*?<\/w:p>/gsu) ?? [];

it("a new line looks as the text's lines do, and not as a cover's or as one set apart by hand beside it", async () => {
  expect(await added(letter, "Two.", "New.")).toEqual([`${LOOK} New.`]);
  expect(await added(letter, "By hand.", "New.")).toEqual([`${LOOK} New.`]);
  expect(await added(letter, "By hand.", "# Next", "New.")).toEqual(["# Next", `${LOOK} New.`]);
  expect(await added(letter, "A cover", "New.")).toEqual([`${LOOK} New.`]);
});

it("what a new line's [ ] asks stands over the look it would take", async () => {
  expect(await added(letter, "Two.", "[centered · 12 pt after] New.", "[Arial 9 pt] Small.")).toEqual(["[Georgia 10 pt · 12 pt after · centered] New.", "[Arial 9 pt · 6 pt after · justified] Small."]);
});

const WORDS = [
  "12 pt before", "3 pt after", "line 1.5", "indent 36 pt", "right indent 18 pt", "first line 18 pt", "hanging 18 pt", "tabs 72 pt, 432 pt right dotted",
  "keep with next", "keep lines together", "page break before", "centered", "right-aligned", "justified", "boxed", "boxed in 1F3864", "top rule", "bottom rule in C00000", "left bar", "shaded D9E2F3",
  "Arial 9 pt", "colour C00000", "lang de-DE",
];
it("each look word in a line's [ ] sets that look, on a new line and on one that stands, and goes as it came", async () => {
  const from = file(...WORDS.map((_, k) => p(`Line ${k}.`)));
  const s = await saved(from, (all) => all.flatMap((l, k) => (k < WORDS.length ? [l.replace("Line", `[${WORDS[k]}] Line`), `[${WORDS[k]}] New.`, "Between."] : [l])));
  expect(s.lines).toEqual(WORDS.flatMap((look, k) => [`[${look}] Line ${k}.`, `[${look}] New.`, "Between."]));
  expect((await saved(s.file, written([/\[[^\]]*\] /u, ""]))).lines).toEqual(WORDS.flatMap((_, k) => [`Line ${k}.`, "New.", "Between."]));
  expect(paragraphs(s.xml()).filter((x) => x.includes("<w:pageBreakBefore/>"))).toHaveLength(2);
});

it("the marks among a line's words are the words' looks", async () => {
  const marked = "**Bold *and slanted***, <u>under</u>, ~~struck~~, [red]{colour C00000}, [large]{Arial 20 pt}, x^2^ and H~2~O.";
  const s = await saved(plain, (all) => under("Two.", marked)(written(["One.", marked])(all)));
  expect(s.lines).toEqual([marked, "Two.", marked]);
  expect((await saved(s.file, written([marked, "Bold and slanted."]))).lines[0]).toBe("Bold and slanted.");
});

it("a marked line reads back as it was written, whatever words of it stood there before", async () => {
  const [old, fresh] = [["amber", "basin", "cedar", "dune", "ember"], ["maple", "nectar", "orchid", "pebble"]];
  let seed = 7;
  const pick = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
  const pairs = Array.from({ length: 24 }, (_, k): [string, string] => {
    const words = Array.from({ length: 7 }, () => old[pick(5)] ?? "");
    const now = words.flatMap((w) => [...(pick(2) === 0 ? [w] : []), ...(pick(2) === 0 ? [fresh[pick(4)] ?? ""] : [])]);
    const from = pick(Math.max(now.length - 1, 1));
    const [open, close] = [["**", "**"], ["*", "*"], ["~~", "~~"], ["<u>", "</u>"]][pick(4)] ?? [];
    return [`${words.join(" ")} line ${k}.`, [...now.slice(0, from), `${open}${[...now.slice(from), "end"].join(" ")}.${close}`].join(" ")];
  });
  const from = file(...pairs.map(([was]) => p(was)));
  for (const tracked of [false, true]) {
    const s = await saved(from, (all) => all.map((l, k) => l.replace(/(?<=\} ).*/u, pairs[k]?.[1] ?? "$&")), { tracked });
    expect(s.lines.filter((l) => !l.trimStart().startsWith("↳"))).toEqual(pairs.map(([, now]) => now));
  }
});

it("words typed on after a marked span look as the side of it that they are written on", async () => {
  const from = file(para(`${run("See ")}${face("OAK", "<w:caps/>")}${run(" now, ")}${face("then", "<w:b/>")}${run(" go.")}`));
  const s = await saved(from, written(["OAK now", "OAK tree now"], ["**then**", "**then on**"]));
  expect(s.lines).toEqual(["See OAK tree now, **then on** go."]);
  expect(s.xml()).toMatch(/<w:caps\/><\/w:rPr><w:t xml:space="preserve">OAK<\/w:t>/u);
});

it("a sign that would be read is typed as text with a backslash, and shown with one", async () => {
  const typed = ["\\# No head.", "\\- No item.", "\\[Quote] No style.", "Five \\*stars\\* of \\~\\~six\\~\\~."];
  const s = await saved(plain, under("Two.", ...typed));
  expect(paragraphs(s.xml()).slice(2).map((x) => x.replace(/<[^>]*>/gu, ""))).toEqual(["# No head.", "- No item.", "[Quote] No style.", "Five *stars* of ~~six~~."]);
  expect((await saved(s.file, (all) => all.map((l) => l.replace("No ", "None "))))["lines"].slice(2, 5)).toEqual(["\\# None head.", "\\- None item.", "\\[Quote] None style."]);
});

const CLAUSE = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Clause"><w:name w:val="Clause"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr></w:style>';
const styled = word([p("One.", '<w:jc w:val="right"/>'), p("Two.", '<w:pStyle w:val="Clause"/>'), p("Three."), p("Four.")].join(""), { styles: CLAUSE });
it("a line that takes a style and drops its own look has the style's, and one that asks against its style keeps that", async () => {
  const s = await saved(styled, written(["[right-aligned] One.", "[Clause] One."], ["[Clause] Two.", "[Clause · left-aligned · not kept with next] Two."]));
  expect(paragraphs(s.xml())[0]).not.toContain("<w:jc");
  const again = await lines(s.file);
  expect(again.slice(0, 2).map((l) => l.replace("[Clause] One.", "One."))).toEqual(["One.", "[Clause · not kept with next · left-aligned] Two."]);
});

it("a style of Word's own that the file lacks comes with the first line that takes it, in the text's font and colour", async () => {
  const s = await saved(plain, under("Two.", "[Caption] Under a picture", "#### Fourth"));
  expect(s.lines.slice(2)).toEqual(["[Caption] Under a picture", "#### Fourth"]);
  expect(s.notes.filter((n) => n === "style_first_use")).toHaveLength(2);
  const style = /<w:style [^>]*w:styleId="Heading4".*?<\/w:style>/su.exec(s.xml("/word/styles.xml"))?.[0] ?? "";
  expect(style).toContain('<w:basedOn w:val="Normal"/>');
  expect(style).not.toMatch(/w:color|w:rFonts|w:spacing [^>]*w:val/u);
});

it("a heading style that the save adds takes the look of the lines a person had set apart by hand", async () => {
  const bold = (text: string): string => para(face(text, '<w:b/><w:color w:val="1F3864"/>'));
  const s = await saved(file(bold("Terms"), p("Words."), bold("Fees"), p("More.")), written([/\} .*Terms.*/u, "} #### Terms"], [/\} .*Fees.*/u, "} #### Fees"]));
  const style = /<w:style [^>]*w:styleId="Heading4".*?<\/w:style>/su.exec(s.xml("/word/styles.xml"))?.[0];
  expect(style).toContain("<w:b/>");
  expect(style).toContain('w:val="1F3864"');
  expect(s.lines).toEqual(["#### Terms", "Words.", "#### Fees", "More."]);
});

it("an empty line with a look is an empty paragraph, whose size words typed in it do not take, and one without a look is none", async () => {
  const s = await saved(plain, under("One.", "[24 pt after]", "", "[Arial 4 pt]", "Next.", ""));
  expect(s.lines).toEqual(["One.", "[24 pt after]", "[Arial 4 pt]", "Next.", "Two."]);
  expect(paragraphs(s.xml())).toHaveLength(5);
  expect((await saved(s.file, written(["[Arial 4 pt]", "Words."]))).lines).toEqual(["One.", "[24 pt after]", "Words.", "Next.", "Two."]);
});

it("a line that asks for a style the file lacks, a size past Word's, a tab stop typed another way or a look over no words is refused alone", async () => {
  for (const typed of ["[Nonsense] and words", "[Arial 5000 pt] Big", "[tabs 72 pt lined] Tab", "Words{colour 808080}"]) {
    const s = await saved(plain, (all) => under("One.", typed)(written(["Two.", "Three."])(all)));
    expect([s.problems.length, s.lines], typed).toEqual([1, ["One.", "Three."]]);
  }
  expect((await saved(plain, under("One.", "[Nonsense] and words"))).problems[0]?.instead).toMatch(/\\\[Nonsense\] and words/u);
});

it("a look taken off a numbered line, or put on it, goes with its number", async () => {
  const red = '<w:color w:val="C00000"/>';
  const from = file(para(face("Rent", red), { props: `${itemOf(2)}<w:rPr>${red}</w:rPr>` }), p("Rates", itemOf(2)), p("End."));
  const s = await saved(from, written(["[colour C00000] - ⟨1.⟩", "- ⟨1.⟩"], ["- ⟨2.⟩", "[colour 1F3864] - ⟨2.⟩"]));
  const marks = paragraphs(s.xml()).map((x) => /<w:pPr>.*?<w:rPr>(.*?)<\/w:rPr><\/w:pPr>/su.exec(x)?.[1] ?? "");
  expect(marks.slice(0, 2)).toEqual(["", '<w:color w:val="1F3864"/>']);
});

it("a number in another size than its words says so on its line, and the word taken off takes it off", async () => {
  const from = file(p("Rent", `${itemOf(2)}<w:rPr><w:sz w:val="28"/></w:rPr>`), p("End."));
  expect((await lines(from))[0]).toBe("[number 14 pt] - ⟨1.⟩ Rent");
  expect((await saved(from, written(["[number 14 pt] ", ""]))).xml()).not.toContain('<w:sz w:val="28"/>');
});

it("a line between two that share a frame stands in it, and one after them does not", async () => {
  const frame = '<w:framePr w:w="3000" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="1000" w:y="1000"/>';
  const s = await saved(file(p("Ann Teal", frame), p("Lane 4", frame), p("Words.")), (all) => under("Lane 4", "After")(under("Ann", "Between")(all)));
  expect(paragraphs(s.xml()).map((x) => x.includes("framePr"))).toEqual([true, true, true, false, false]);
});

it("a tab's underline and highlight are its own, shown where the words beside it have none", async () => {
  const from = file(para(`${run("Name")}<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:tab/></w:r>`, { props: '<w:tabs><w:tab w:val="left" w:pos="4320"/></w:tabs>' }));
  const s = await saved(from, under("Name", "[tabs 216 pt] Day<u>⇥</u>"));
  expect(s.lines).toEqual(["[tabs 216 pt] Name<u>⇥</u>", "[tabs 216 pt] Day<u>⇥</u>"]);
  expect((await saved(s.file, written(["Name<u>⇥</u>", "Name⇥"]))).lines[0]).toBe("[tabs 216 pt] Name⇥");
});

const curly = file(p("“Quoted” it’s 1990–2000 and a\u00a0b…"), p("Other."));
it("typed quotes are written as the text has them, and a look-alike typed plain leaves the sign that stood there", async () => {
  const s = await saved(curly, written([/“.*/u, '"Quoted" it\'s 1990–2000 and a b... now'], ["Other.", 'Other "new" don\'t.']));
  expect(s.lines).toEqual(["“Quoted” it’s 1990–2000 and a⍽b… now", "Other “new” don’t."]);
  expect(s.notes).toEqual(["quotes_typed", "folded"]);
  const straight = await saved(file(p('A "plain" word that isn\'t curly.')), under("plain", 'One "more" isn\'t.'));
  expect(straight.lines[1]).toBe('One "more" isn\'t.');
});

it("a dash, a quote or a no-break space typed for another beside other words is an edit, and is written", async () => {
  const s = await saved(curly, written(["1990–2000", "1990—2001"], ["Other.", "Other⍽one."]));
  expect(s.lines).toEqual(["“Quoted” it’s 1990—2001 and a⍽b…", "Other⍽one."]);
});

it("code keeps its straight quotes", async () => {
  const s = await saved(curly, under("Other", '[Set \\"name\\"]{Courier New 10 pt} as in **"bold"**.'.replaceAll('\\"', '"')));
  expect(s.lines[2]).toBe('[Set "name"]{Courier New 10 pt} as in **“bold”**.');
});

it("a line taken out goes, and the last under a table is emptied, as Word keeps one there", async () => {
  expect((await saved(plain, (all) => all.filter((l) => !l.includes("Two.")))).lines).toEqual(["One."]);
  const s = await saved(file(table([["a", "b"]]), p("Last.")), (all) => all.filter((l) => !l.includes("Last.")));
  expect(paragraphs(s.xml()).at(-1)?.replace(/<[^>]*>/gu, "")).toBe("");
  expect(s.report).toMatchObject({ lines: [{ k: "deleted", text: "Last.", emptied: true }] });
});
