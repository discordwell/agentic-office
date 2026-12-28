// Where nobody but `theirs` changed anything, the file reads, looks and is marked as `theirs`, line by line: Enter,
// Backspace, and Undo, which hands in the file as it was before.
import { expect, test } from "vitest";
import { cut, join, type CutFile, type WordJoined } from "./index.ts";
import { decided, named, NOW } from "./testing/calls.ts";
import { cutOf, joined as joinedCut } from "./testing/cuts.ts";
import { commented, field, HEADING, ITEM, marked, para, partOf, replaced, run, word } from "./testing/word.ts";

const [LOFT, TAR, GATE, KEYS] = ["The loft is swept weekly.", "The tar is kept outside.", "The gate is shut at dusk.", "Bring the keys."] as const;
const [CENTRE, LAND] = ['<w:jc w:val="center"/>', '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>'];
const [START, END] = ['<w:bookmarkStart w:id="7" w:name="Tar"/>', '<w:bookmarkEnd w:id="7"/>'];
const line = (id: number, runs: string, props = ""): string => para(runs, { id: `1B00000${id}`, props });
const [first, last] = [line(1, run(LOFT)), line(9, run(KEYS))];
const two = (above: string, below: string): string => first + line(2, run(TAR), above) + line(3, run(GATE), below) + last;
const one = (props: string): string => first + line(2, run(TAR) + run(GATE), props) + last;

/** Each line with its style, its number, where it stands, the section that it ends, and the marks in it. */
const seen = (file: Uint8Array): string[] =>
  (partOf(file).replace(/<w:sectPr>(?:(?!<w:sectPr>).)*<\/w:body>.*/su, "").match(/<w:p(?: [^>]*)?\/>|<w:p[ >].*?<\/w:p>/gsu) ?? []).map((p) => {
    const props = /<w:pPr>(.*?)<\/w:pPr>/su.exec(p)?.[1] ?? "";
    const looks = [["Heading1", "# "], ["<w:numPr>", "1. "], ["<w:jc ", ">< "], ["<w:sectPr>", "§ "]].map(([has = "", as]) => (props.includes(has) ? as : "")).join("");
    const words = p.replace(/<w:pPr>.*?<\/w:pPr>/su, "").replace(/<w:bookmarkStart[^>]*>/gu, "[").replace(/<w:bookmarkEnd[^>]*>/gu, "]").replace(/<w:commentRangeStart[^>]*>/gu, "{").replace(/<w:commentRangeEnd[^>]*>/gu, "}").replace(/<w:permStart[^>]*>/gu, "(").replace(/<w:permEnd[^>]*>/gu, ")");
    return looks + words.replace(/<[^>]*>/gu, "");
  });
async function joined(base: Uint8Array, theirs: Uint8Array, tracked = false): Promise<WordJoined> {
  const r = await join({ base, theirs, now: base }, { author: "Ann Teal", now: NOW, tracked });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r;
}

const ASKED = { comments: { 1: "Which gate?" } };
/** What somebody does, as the file is before it and after each step. */
const STEPS: Readonly<Record<string, readonly string[]>> = {
  "a line joined to a heading, and taken back": [two(HEADING, ""), one(HEADING), two(HEADING, "")],
  "a heading joined to a line, and taken back": [two("", HEADING), one(""), two("", HEADING)],
  "an item joined to a line, and taken back": [two("", ITEM), one(""), two("", ITEM)],
  "a line joined to a centred one, and taken back": [two(CENTRE, ""), one(CENTRE), two(CENTRE, "")],
  "the last line of a section joined to the one before it, and taken back": [two("", LAND), one(LAND), two("", LAND)],
  "the first line of a section joined to the last one of another, and taken back": [two(LAND, ""), one(LAND), two(LAND, "")],
  "Enter at the end of the last line of a section, and taken back": [first + line(2, run(TAR), LAND) + last, first + line(2, run(TAR)) + line(4, "", LAND) + last, first + line(2, run(TAR), LAND) + last],
  "Backspace that takes the end of a section from an empty line to the next one": [first + line(2, "", LAND) + line(3, run(GATE)) + last, first + line(2, "") + line(3, run(GATE), LAND) + last],
  "Enter in a line with a bookmark, and the next line joined to its end": [first + line(2, START + run(TAR) + END) + line(3, run(GATE)) + last, first + line(2, START + run("The tar")) + line(4, run(" is kept outside.") + END + run(GATE)) + last],
  "Enter at the end of a bookmark, which goes along": [first + line(2, START + run(TAR) + END) + last, first + line(2, START + run(TAR)) + line(4, END + run("Tar, not pitch.")) + last],
  "a line of one short word with a bookmark joined to another": [first + line(2, run(TAR)) + line(3, marked("Tar", 7, run("Tar"))) + last, first + line(2, run(TAR) + marked("Tar", 7, run("Tar"))) + last],
  "Enter in front of a line, whose name the empty line takes, and the next one joined to it": [two("", HEADING), first + line(2, "") + para(run(TAR) + run(GATE)) + last],
  "a line taken out beside a bold one, and taken back": [first + line(2, `<w:r><w:rPr><w:b/></w:rPr><w:t>${TAR}</w:t></w:r>`) + line(3, field("PAGE", "3")) + last, first + line(2, `<w:r><w:rPr><w:b/></w:rPr><w:t>${TAR}</w:t></w:r>`) + last, first + line(2, `<w:r><w:rPr><w:b/></w:rPr><w:t>${TAR}</w:t></w:r>`) + line(3, field("PAGE", "3")) + last],
  "a line joined to another, in a range that some may edit": [first + line(2, run(TAR)) + line(3, `<w:permStart w:id="12" w:edGrp="everyone"/>${run(GATE)}`) + line(9, `${run(KEYS)}<w:permEnd w:id="12"/>`), first + line(2, run(TAR) + `<w:permStart w:id="12" w:edGrp="everyone"/>${run(GATE)}`) + line(9, `${run(KEYS)}<w:permEnd w:id="12"/>`)],
  "all words of a line deleted but for the bookmark that begins in it, and a line typed behind it": [first + line(2, run("Tar ") + START) + line(3, run(GATE) + END) + last, first + line(2, run(" ") + START) + line(4, run(KEYS)) + line(3, run(GATE) + END) + last],
  "a comment over lines that were made one, and taken back": [first + line(2, run("The ") + '<w:commentRangeStart w:id="1"/>' + run("tar.")) + line(3, run("The gate") + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>' + run(" is shut.")) + last, para('<w:commentRangeStart w:id="1"/>' + run(LOFT) + run("The ") + run("tar."), { id: "1B000001" }) + line(3, run("The gate") + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>' + run(" is shut.")) + last, first + line(2, run("The ") + '<w:commentRangeStart w:id="1"/>' + run("tar.")) + line(3, run("The gate") + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>' + run(" is shut.")) + last],
  "Backspace that takes the front of a comment into the empty line that ends a section": [first + line(2, "", LAND) + line(3, '<w:commentRangeStart w:id="1"/>') + line(4, run(GATE) + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>') + last, first + line(2, '<w:commentRangeStart w:id="1"/>', LAND) + line(4, run(GATE) + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>') + last],
  "Enter behind the space that follows a comment": [first + line(2, commented(1, run("The tar")) + run(" stays.")) + last, first + line(2, commented(1, run("The tar")) + run(" ")) + line(4, run("stays.")) + last],
  "Enter, and a comment on the second half, and taken back": [first + line(2, run(TAR)) + last, first + line(2, run("The tar ")) + line(4, commented(1, run("is kept outside."))) + last, first + line(2, run(TAR)) + last],
};
test.each(Object.entries(STEPS))("%s", async (_, bodies) => {
  const files = bodies.map((body) => word(body, body.includes("w:commentReference") ? ASKED : {}));
  let now = files[0] as Uint8Array;
  for (const theirs of files.slice(1)) {
    const r = await joined(now, theirs);
    expect([seen(r.file), r.differs]).toEqual([seen(theirs), []]);
    const ids = partOf(r.file).match(/w14:paraId="\w+"/gu) ?? [];
    expect(new Set(ids).size).toBe(ids.length);
    now = r.file;
  }
});

test("a line that theirs left as it was keeps its markup, though the lines round it were changed as one and an editor dropped what it does not know", async () => {
  const own = line(3, run(GATE), '<w:widowControl w:val="0"/><w:snapToGrid w:val="0"/>');
  const base = word(first + line(2, run(TAR), LAND) + own + last);
  const r = await joined(base, word(first + line(2, run(TAR)) + line(3, run(GATE)) + line(9, run(KEYS), LAND)));
  expect(partOf(r.file)).toContain(own);
  expect(seen(r.file)).toEqual([LOFT, TAR, GATE, `§ ${KEYS}`]);
});

test("of two lines with a floating picture alone that are made one both pictures stay", async () => {
  const picture = (id: number): string =>
    `<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="9" cy="9"/><wp:wrapNone/><wp:docPr id="${id}" name="Boat"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic></wp:anchor></w:drawing></w:r>`;
  const [base, theirs] = [word(first + line(2, picture(1)) + line(3, picture(2)) + last), word(first + line(2, picture(1) + picture(2)) + last)];
  const { file } = await joined(base, theirs);
  expect(partOf(file).match(/<w:p[ >].*?<\/w:p>/gsu)?.map((p) => p.split("<w:drawing>").length - 1)).toEqual([0, 2, 0]);
});

test("a line that comes back has its own style where another has the same name but for its capitals", async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="Tender"><w:name w:val="Tender"/></w:style><w:style w:type="paragraph" w:styleId="tender0"><w:name w:val="tender"/></w:style>';
  const [base, theirs] = [one(""), two("", '<w:pStyle w:val="tender0"/>')].map((body) => word(body, { styles })) as [Uint8Array, Uint8Array];
  expect(partOf((await joined(base, theirs)).file)).toContain('<w:pStyle w:val="tender0"/>');
});

test("the end of a section that both sides moved, each to another line, stays once where now has it, and a clash says so", async () => {
  const body = (...some: readonly string[]): Uint8Array => word(first + some.join("") + last);
  const [above, below] = [line(2, run(TAR)), line(3, run(GATE), LAND)];
  const base = body(above, below);
  const split = body(above, line(3, run("The gate ")), line(5, run("is shut at dusk."), LAND));
  const after = body(above, line(3, run(GATE)), line(4, "", LAND));
  const made = body(line(2, run(TAR) + run(GATE), LAND));
  const reworded = body(above, line(3, run("The gate is shut at nine."), LAND));
  const at = async (theirs: Uint8Array, now: Uint8Array): Promise<unknown> => {
    const r = await join({ base, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false });
    return r.ok ? [seen(r.file).slice(1, -1), r.clashes.map((c) => c.stands)] : r.refused;
  };
  expect(await at(split, made)).toEqual([[`${TAR}The gate `, "§ is shut at dusk."], ["now"]]);
  expect(await at(after, split)).toEqual([[TAR, "The gate ", "§ is shut at dusk.", ""], ["now"]]);
  expect(await at(after, reworded)).toEqual([[TAR, "The gate is shut at nine.", "§ "], []]);
});

test("a parted line follows what the other side did to its look, and what comes over does not say what its style says", async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="Rule"><w:name w:val="Rule"/><w:pPr><w:spacing w:before="60" w:after="160" w:line="259" w:lineRule="auto"/><w:contextualSpacing/></w:pPr></w:style>';
  const [rule, twice] = ['<w:pStyle w:val="Rule"/>', '<w:pStyle w:val="Rule"/><w:spacing w:after="160" w:line="259" w:lineRule="auto"/><w:contextualSpacing/>'];
  const file = (...some: readonly string[]): Uint8Array => word(first + some.join("") + last, { styles });
  const base = file(line(2, run(TAR), rule));
  const grey = file(line(2, run(TAR), `${rule}${CENTRE}`));
  const theirs = file(line(2, run("The tar "), rule), line(4, run("is kept outside."), twice));
  const props = async (now: Uint8Array): Promise<(string | undefined)[]> => {
    const r = await join({ base, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false });
    if (!r.ok) throw new Error(JSON.stringify(r.refused));
    return [...partOf(r.file).matchAll(/<w:pPr>(.*?)<\/w:pPr>/gsu)].map((m) => m[1]).slice(0, 2);
  };
  expect(await props(base)).toEqual([rule, rule]);
  expect(await props(grey)).toEqual([`${rule}${CENTRE}`, `${rule}${CENTRE}`]);
});

test("where both sides part and join the same lines, no word stands twice, none is lost unsaid, and a bookmark goes with its words", async () => {
  const [near, far] = ["The tar is kept outside ", "tomorrow. "] as const;
  const file = (...some: readonly string[]): Uint8Array => word(first + some.join("") + last);
  const at = async (base: Uint8Array, theirs: Uint8Array, now: Uint8Array): Promise<[string[], unknown[]]> => {
    const r = await join({ base, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false });
    if (!r.ok) throw new Error(JSON.stringify(r.refused));
    return [seen(r.file).slice(1, -1), r.clashes.map((c) => c.theirs)];
  };
  const lines = file(line(2, run(near + far)), line(3, run(GATE)));
  expect(await at(lines, file(line(5, run(near)), line(2, run(far)), line(3, run(GATE))), file(line(2, run(near + far + GATE))))).toEqual([[near, far + GATE], []]);
  expect(await at(lines, file(line(2, run(near + far + GATE))), file(line(3, run(near + far + GATE))))).toEqual([[near + far + GATE], []]);
  expect(await at(file(line(2, run("Paint boats before winter"))), file(line(2, run("Paint boats ")), line(3, run("before early winter"))), file(line(2, run("Paint sheds before winter"))))).toEqual([["Paint sheds before winter"], ["Paint boats \nbefore early winter"]]);
  // Words that nobody took out stand, also those of a short line that was joined to one the other side changed.
  expect(await at(file(line(2, run(TAR)), line(3, run("Tuesday"))), file(line(2, run(`${TAR}Tuesday`))), file(line(2, run("The tar is kept in.")), line(3, run("Tuesday"))))).toEqual([["The tar is kept in.Tuesday"], []]);
  const held = marked("Gate", 7, run(GATE));
  expect(await at(file(line(2, run(TAR)), line(3, held)), file(line(2, run(TAR) + held)), file(line(2, run(TAR)), line(4, run("Nobody else has a key.")), line(3, held)))).toEqual([[`${TAR}[${GATE}]`, "Nobody else has a key."], []]);
});

test("a heading or an item that is made plain keeps what the line says itself from then on", async () => {
  const indent = '<w:ind w:left="720" w:hanging="360"/>';
  for (const [was, is] of [[HEADING, "<w:keepNext/>"], [ITEM, indent]] as const)
    expect(partOf((await joined(word(first + line(2, run(TAR), was) + last), word(first + line(2, run(TAR), is) + last))).file)).toContain(`<w:pPr>${is}</w:pPr>`);
});

test("of an Enter or a Backspace no half is taken: both changes are named, or neither comes and a note names the other", async () => {
  const [whole, parted] = [word(first + line(2, run("Paint the boats before winter.")) + last), word(first + line(2, run("Paint the boats ")) + line(3, run("before winter.")) + last)];
  for (const [base, theirs] of [[whole, parted], [parted, whole]] as const) {
    const all = (await joined(base, theirs)).changes.map((c) => c.id);
    expect(all).toHaveLength(2);
    const only = async (ids: readonly string[]): Promise<WordJoined> => {
      const r = await join({ base, theirs, now: base }, { author: "Ann Teal", now: NOW, tracked: false, only: ids });
      if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
      return r;
    };
    for (const id of all) {
      const r = await only([id]);
      expect([seen(r.file), r.notes.map((n) => n.code)]).toEqual([seen(base), ["not_alone"]]);
    }
    expect(seen((await only(all)).file)).toEqual(seen(theirs));
  }
});

test("a parted line ends its section in the half where the side has it that parted it, whatever the other side wrote there", async () => {
  const pitch = TAR.replace("tar", "pitch");
  for (const [above, below] of [[LAND, ""], ["", LAND]] as const) {
    const parted = (tar: string): Uint8Array => word(first + line(2, run(tar), above) + line(4, run(GATE), below) + last);
    const base = word(one(LAND));
    const reworded = word(first + line(2, run(pitch) + run(GATE), LAND) + last);
    for (const [theirs, now] of [[parted(TAR), reworded], [reworded, parted(TAR)]] as const) {
      const r = await join({ base, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false });
      expect(r.ok && [seen(r.file), r.clashes]).toEqual([seen(parted(pitch)), []]);
    }
    // The end of a section is no tracked change: it stays where a rejection leaves it, and none goes with a line's end.
    const { file } = await joined(base, parted(TAR), true);
    expect(seen(await decided(file, "reject"))).toEqual(seen(base));
  }
});

test("Backspace at the end of a section and Undo, each saved through a cut by a program that writes the file its own way, leave the section where it was", async () => {
  const own = (file: Uint8Array): Uint8Array => replaced(file, "/word/document.xml", (xml) => xml.replaceAll(' xml:space="preserve"', ""));
  const lines = async (file: Uint8Array, ...words: readonly string[]): Promise<string[]> => Promise.all(words.map((w) => named(file, w)));
  // Undo can take a blank line back in the same save: there are as many lines then as there were.
  const ways = [false, true].flatMap((beside) => ["", line(5, "")].map((blank) => ({ beside, blank })));
  for (const { beside, blank } of ways)
    for (const [above, below] of [[LAND, ""], ["", LAND]] as const) {
      let now = word(two(above, below));
      const small = await cut(now, await lines(now, "tar", "gate"), { beside });
      if (!small.ok) throw new Error(JSON.stringify(small.refused));
      let base: CutFile = small;
      const paragraphs = /(?:<w:p [^>]*w14:paraId="1B00000[235]".*?<\/w:p>)+/su;
      for (const body of [line(2, run(TAR) + run(GATE), LAND) + blank, line(2, run(TAR), above) + line(3, run(GATE), below)]) {
        const shown = own(base.file);
        const theirs = own(replaced(shown, "/word/document.xml", (xml) => xml.replace(paragraphs, body)));
        const r = await joinedCut({ base: { ...base, shown }, theirs, now });
        expect([seen(r.cut.file), r.clashes]).toEqual([seen(theirs), []]);
        [now, base] = [r.file, r.cut];
      }
      expect(seen(now)).toEqual(seen(word(two(above, below))));
    }
});

test("a section stands though the line that theirs ends it in does not come over, as now joined the lines round that", async () => {
  const [base, theirs, now] = [
    first + line(3, run(GATE), LAND) + last,
    first + line(3, run(GATE)) + line(4, "", LAND) + last,
    first + line(3, run(GATE) + run(KEYS), LAND),
  ].map((body) => word(body)) as [Uint8Array, Uint8Array, Uint8Array];
  const r = await join({ base, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false });
  expect(r.ok && seen(r.file).join().split("§").length).toBe(2);
});

test("a line typed behind one that the other side parted stands behind both parts", async () => {
  const lines = (...some: readonly string[]): Uint8Array => word(some.map((l, k) => line(k + 1, run(l))).join(""));
  const r = await join({ base: lines(LOFT, GATE), theirs: lines(LOFT, KEYS, GATE), now: lines("The loft is ", "swept weekly.", GATE) }, { author: "Ann Teal", now: NOW, tracked: false });
  expect(r.ok && seen(r.file)).toEqual(["The loft is ", "swept weekly.", KEYS, GATE]);
});

test("a heading that is joined to a line through a cut, and taken back, is a heading in the whole file", async () => {
  const file = word(two("", HEADING));
  const base = await cutOf(file, "tar", "gate");
  const theirs = replaced(base.file, "/word/document.xml", (xml) => xml.replace(/<w:p [^>]*1B000002.*<\/w:p>/su, line(2, run(TAR) + run(GATE))));
  const r = await joinedCut({ base, theirs, now: file });
  const back = await joinedCut({ base: r.cut, theirs: base.file, now: r.file });
  expect([seen(r.file), seen(back.file)]).toEqual([seen(word(one(""))), seen(file)]);
});

test("Backspace between two lines waits as the end of the first one struck, and is the one or the other file once decided", async () => {
  const { file: ended } = await joined(word(two(LAND, "")), word(one(LAND)), true);
  expect(seen(await decided(ended, "accept"))).toEqual(seen(word(one(LAND))));
  for (const [above, below] of [["", ""], [HEADING, ""], ["", HEADING]] as const) {
    const [now, theirs] = [word(two(above, below)), word(one(above))];
    const { file } = await joined(now, theirs, true);
    expect(partOf(file)).not.toContain("<w:delText");
    expect([seen(await decided(file, "accept")), seen(await decided(file, "reject"))]).toEqual([seen(theirs), seen(now)]);
  }
});

test("Backspace waits in a cell, between words with no space, and beside an Enter at the very end, and is the one or the other file once decided", async () => {
  const cell = (...some: readonly string[]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${some.join("")}</w:tc></w:tr></w:tbl>`;
  const [a, b] = [line(2, run("The tar is kept outside")), line(3, run("the gate is shut"))];
  const both = line(2, run("The tar is kept outside") + run("the gate is shut"));
  for (const [now, theirs] of [[first + cell(a, b) + last, first + cell(both) + last], [first + a + b, first + both + line(4, "")]] as const) {
    const [N, T] = [word(now), word(theirs)];
    const { file } = await joined(N, T, true);
    expect(seen(await decided(file, "accept"))).toEqual(seen(T));
    expect(seen(await decided(file, "reject")).filter((l) => l !== "")).toEqual(seen(N));
  }
});

test("a formula alone in a line stays when the end of that line, struck, is accepted", async () => {
  const formula = (words: string): string => `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>${words}</m:t></m:r></m:oMath>`;
  const [now, theirs] = [word(first + line(2, formula("a+b")) + line(3, formula("c-d")) + last), word(first + line(2, formula("a+b") + formula("c-d")) + last)];
  const { file } = await joined(now, theirs, true);
  expect([seen(await decided(file, "accept")), seen(await decided(file, "reject"))]).toEqual([seen(theirs), seen(now)]);
});

test("a reference is struck from its beginning to its end, though Word's spelling mark parts what it shows", async () => {
  const [begin, code, middle, end] = ["begin", "", "separate", "end"].map((type) => `<w:r>${type === "" ? "<w:instrText> REF Tar \\\\r \\\\h </w:instrText>" : `<w:fldChar w:fldCharType="${type}"/>`}</w:r>`) as [string, string, string, string];
  const shows = (shown: string): string => begin + code + middle + shown + end;
  const [plain, marks] = [shows(run("(i)")), shows(run("(") + '<w:proofErr w:type="spellStart"/>' + run("i") + '<w:proofErr w:type="spellEnd"/>' + run(")"))];
  const out = `<w:del w:id="7" w:author="Bea" w:date="2026-01-02T03:04:00Z">${plain.replace("w:instrText> REF Tar \\\\r \\\\h </w:instrText", "w:delInstrText> REF Tar \\\\r \\\\h </w:delInstrText").replaceAll("w:t>", "w:delText>").replaceAll("<w:t ", "<w:delText ")}</w:del>`;
  const [base, theirs, now] = [plain, out, marks].map((field) => word(first + line(2, run("See ") + field + run(".")) + last)) as [Uint8Array, Uint8Array, Uint8Array];
  const r = await join({ base, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  expect(partOf(await decided(r.file, "accept"))).not.toContain("w:fldChar");
  expect(partOf(r.file).replace(/<w:del .*?<\/w:del>/gsu, "")).not.toContain("w:fldChar");
});

test("a line that theirs made has the look that theirs gives it, whatever now did to the line it came out of", async () => {
  const base = word(first + line(2, run(TAR)) + last);
  const [centred, parted] = [word(first + line(2, run(TAR), CENTRE) + last), word(first + line(2, run("The tar ")) + line(4, run("is kept outside."), HEADING) + last)];
  const r = await join({ base, theirs: parted, now: centred }, { author: "Ann Teal", now: NOW, tracked: false });
  expect(r.ok && seen(r.file)).toEqual([LOFT, ">< The tar ", "# is kept outside.", KEYS]);
});

test("words typed in a letter that has no section and no names for its lines go in, whole and through a cut", async () => {
  // The markup has no "=" behind the first line: a join that reads a text as attributes never ends there.
  const letter = (first: string): Uint8Array => replaced(word(para(run(first)) + para(run(GATE))), "/word/document.xml", (xml) => xml.replace(/<w:sectPr>.*<\/w:sectPr>/su, "").replaceAll(' xml:space="preserve"', ""));
  const [base, theirs] = [letter(TAR), letter(`${TAR} And the rope.`)];
  expect(partOf(base).slice(partOf(base).indexOf(TAR))).not.toContain("=");
  expect(seen((await joined(base, theirs)).file)).toEqual([`${TAR} And the rope.`, GATE]);
  const small = await cutOf(base, TAR);
  const typed = replaced(small.file, "/word/document.xml", (xml) => xml.replace(TAR, `${TAR} And the rope.`));
  expect(seen((await joinedCut({ base: small, theirs: typed, now: base })).file)).toEqual([`${TAR} And the rope.`, GATE]);
});

test("words that wait struck come over with another look, though nothing else in their line has changed", async () => {
  const struck = (...runs: readonly string[]): string => `<w:del w:id="7" w:author="Bea" w:date="2026-01-02T03:04:00Z">${runs.map((r) => r.replaceAll("w:t", "w:delText")).join("")}</w:del>`;
  const bold = (runs: string): string => runs.replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>");
  const letter = (words: string, end = " by hand."): Uint8Array => word(first + line(2, run("The tar is kept ") + words + run(end)) + last);
  const [plain, partly] = [struck(run("outside now")), struck(run("outside "), bold(run("now")))];
  expect(partOf((await joined(letter(plain), letter(partly))).file)).toBe(partOf(letter(partly)));
  // Where `now` has other words beside them, both stand; and the same words in more runs are no change.
  const r = await join({ base: letter(plain), theirs: letter(partly), now: letter(plain, " by two hands.") }, { author: "Ann Teal", now: NOW, tracked: false });
  expect(r.ok && partOf(r.file)).toBe(partOf(letter(partly, " by two hands.")));
  expect((await joined(letter(plain), letter(struck(run("outside "), run("now"))))).file).toEqual(letter(plain));
});

test("what was put in at the end of another line and is taken back stands where it stood, and the lines between stay as the file has them", async () => {
  const [AIM, QUAY, DAY, DEAR] = ["The renewal of the mooring, number QK-440-17", "Low Quay", "3 May 2027", "Dear friends"];
  /** `isKept`: as Word saves it, with another mark of the save in each line, and saying of every text that its blanks stay. */
  const words = (text: string, mark: string, isKept: boolean, look = ""): string => `<w:r${isKept ? ` w:rsidR="00D9${mark}"` : ""}>${look}<w:t${isKept ? ' xml:space="preserve"' : ""}>${text}</w:t></w:r>`;
  const BOLD = "<w:rPr><w:b/></w:rPr>";
  const letter = (isBack: boolean, { isKept = false, isNamed = false, isCut = false, dear = DEAR, looks = {} }: { isKept?: boolean; isNamed?: boolean; isCut?: boolean; dear?: string; looks?: Record<string, string> }): string[] => {
    const aim = isNamed ? START + words(AIM, "E792", isKept) + END : words(AIM, "E792", isKept);
    const of = (text: string, mark: string): string => para(words(text, mark, isKept, looks[text]));
    return [of("The boatyard", "D5A4"), para(words("Berth nine", "E792", isKept, looks["Berth nine"]) + (isBack ? "" : aim)), of(QUAY, "A69F"), ...(isCut ? [] : [of(DAY, "A69F")]), of(dear, "A69F"), para(isBack ? aim : ""), of("Thank you.", "C1B0")];
  };
  const read = (file: Uint8Array): string[] => partOf(file).match(/<w:p>.*?<\/w:p>/gsu) ?? [];
  const others = [{}, { looks: { [DEAR]: BOLD } }, { looks: { [QUAY]: BOLD, "Berth nine": BOLD } }, { dear: "Dear neighbours" }];
  for (const isKept of [false, true])
    for (const isNamed of [false, true])
      for (const tracked of [false, true])
        for (const other of others) {
          const file = word(letter(false, { isKept, isNamed }).join(""));
          const lines = letter(false, { isKept, isNamed, ...other });
          const now = word(lines.join(""));
          const [whole, small] = [false, true].map((isCut) => ({ base: word(letter(false, { isNamed, isCut }).join("")), theirs: word(letter(true, { isNamed, isCut }).join("")) })) as [Record<"base" | "theirs", Uint8Array>, Record<"base" | "theirs", Uint8Array>];
          const base = await cut(file, [0, 1, 2, 4, 5, 6].map((at) => ({ at })));
          if (!base.ok) throw new Error(JSON.stringify(base.refused));
          const direct = await join({ ...whole, now }, { author: "Ann Teal", now: NOW, tracked });
          if (!direct.ok || direct.format !== "word") throw new Error(JSON.stringify(direct));
          const through = await joinedCut({ base: { file: base.file, places: base.places, shown: small.base }, theirs: small.theirs, now }, { tracked });
          for (const { file: made, clashes } of [direct, through]) {
            const came = read(made);
            const says = came.map((p) => p.replace(/<w:del .*?<\/w:del>/gsu, "").replace(/<[^>]*>/gu, ""));
            expect([says, clashes]).toEqual([["The boatyard", "Berth nine", QUAY, DAY, other.dear ?? DEAR, AIM, "Thank you."], []]);
            for (const k of [0, 2, 3, 4, 6]) expect(came[k]).toBe(lines[k]);
            if (isNamed && !tracked) expect(came[5]).toMatch(/^<w:p><w:bookmarkStart .*renewal.*<w:bookmarkEnd [^>]*><\/w:p>$/su);
          }
        }
});

test("a bookmark goes with its words to another line and back, however many lines stand between, and the line that gets them keeps its look", async () => {
  const AIM = START + run("The renewal of the mooring, number QK-440-17") + END;
  const bold = (runs: string): string => runs.replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>");
  for (const between of [0, 2, 5])
    for (const isUp of [true, false])
      for (const isBlank of [true, false]) {
        const letter = (isAway: boolean, look = (runs: string): string => runs): string[] => {
          const [home, other] = [isAway ? (isBlank ? [line(2, "")] : []) : [line(2, AIM)], line(3, look(run(TAR)) + (isAway ? AIM : ""))];
          const middle = Array.from({ length: between }, (_, k) => para(run(`Line ${k + 1} stands here.`), { id: `1C00000${k}` }));
          return [first, ...(isUp ? [other, ...middle, ...home] : [...home, ...middle, other]), last];
        };
        for (const isAway of [true, false]) {
          const [base, theirs] = [letter(!isAway), letter(isAway)].map((some) => word(some.join(""))) as [Uint8Array, Uint8Array];
          for (const look of [undefined, bold]) {
            const r = await join({ base, theirs, now: word(letter(!isAway, look).join("")) }, { author: "Ann Teal", now: NOW, tracked: false });
            if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
            expect(seen(r.file)).toEqual(seen(theirs));
            expect(partOf(r.file).includes(bold(run(TAR)))).toBe(look !== undefined);
          }
        }
      }
});
