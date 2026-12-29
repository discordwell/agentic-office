// Comments and bookmarks when two people work on the lines they stand on: `join` keeps each once, whole and on words,
// with what anybody wrote in it, whoever moved, cut or took out a line.
import { expect, test } from "vitest";
import { join, type Edit, type JoinOptions, type Versions, type WordJoined } from "./index.ts";
import { changed, decided, linesOf, named, NOW, texts } from "./testing/calls.ts";
import { commented, edited, HEADING, marked, para, partOf, run, table, word } from "./testing/word.ts";

async function joined(v: Versions, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join(v, { author: "Ann Teal", now: NOW, tracked: false, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "word") throw new Error(`joined as a ${r.format}`);
  return r;
}
const did = async (file: Uint8Array, ...edits: readonly Edit[]): Promise<Uint8Array> => (await changed(file, edits, { author: "Tove Berg", tracked: false })).file;
const said = async (file: Uint8Array): Promise<unknown> => (await linesOf(file)).flatMap((l) => l.comments.map((c) => [c.text, c.on, c.settled, ...c.answers.map((a) => a.text)]));
const [start, end] = commented(5, "|").split("|") as [string, string];

test("of two comments that say the same on one line, what happens to one leaves the other", async () => {
  const from = word(para(run("Sow ") + commented(1, run("peas")) + run(" beside the ") + commented(2, run("beans")) + run(".")), { comments: { 1: "Which kind?", 2: "Which kind?" } });
  const [first, second] = (await linesOf(from))[0]?.comments ?? [];
  const off = await did(from, { uncomment: first?.id ?? "" });
  const answered = await did(from, { answer: second?.id ?? "", text: "Runner beans." });
  const settled = await did(from, { settle: second?.id ?? "" });
  for (const [a, b, left] of [[off, answered, ["Which kind?", "beans", false, "Runner beans."]], [off, settled, ["Which kind?", "beans", true]]] as const)
    for (const [theirs, now] of [[a, b], [b, a]] as const) {
      const r = await joined({ base: from, theirs, now });
      expect(await said(r.file)).toEqual([left]);
      expect(r.clashes).toEqual([]);
    }
});

test("a short line that one side moved is known by its comment, which the other side answered", async () => {
  const from = word(para(run("The beds are dug.")) + para(commented(1, run("Sow beans."))) + para(run("Water them each evening.")), { comments: { 1: "Which kind?" } });
  const [line] = (await linesOf(from)).filter((l) => l.comments.length > 0);
  const moved = await did(from, { move: line?.line ?? "", after: await named(from, "Water") });
  const answered = await did(from, { answer: line?.comments[0]?.id ?? "", text: "Runner beans." });
  for (const [theirs, now] of [[moved, answered], [answered, moved]] as const) {
    const r = await joined({ base: from, theirs, now });
    expect(await texts(r.file)).toEqual(["The beds are dug.", "Water them each evening.", "Sow beans."]);
    expect(await said(r.file)).toEqual([["Which kind?", "Sow beans.", false, "Runner beans."]]);
  }
});

test("a comment over three lines stays whole and on words, whichever of them each side moves or takes out", async () => {
  const [oars, sails, ropes] = ["The oars go to the loft.", "The sails are dried first.", "The ropes are coiled last."] as const;
  const from = word(para(run("What is done in autumn.")) + para(start + run(oars)) + para(run(sails)) + para(run(ropes) + end) + para(run("The gate is shut.")), { comments: { 5: "All three?" } });
  const ways = await Promise.all(
    ["oars", "sails", "ropes"].flatMap((w) => [
      (async () => ({ gone: w, file: await did(from, { remove: await named(from, w) }) }))(),
      (async () => ({ gone: "", file: await did(from, { move: await named(from, w), after: await named(from, "What is") }) }))(),
      (async () => ({ gone: "", file: await did(from, { move: await named(from, w), after: await named(from, "The gate") }) }))(),
    ]),
  );
  for (const theirs of ways)
    for (const now of ways)
      for (const tracked of [false, true]) {
        const { file } = await joined({ base: from, theirs: theirs.file, now: now.file }, { tracked });
        const xml = partOf(file);
        const at = ["RangeStart", "RangeEnd", "Reference"].map((m) => [...xml.matchAll(new RegExp(`<w:comment${m} `, "gu"))].map((x) => x.index));
        expect(at.map((some) => some.length)).toEqual([1, 1, 1]);
        const [[open = 0] = [], [to = 0] = [], [mark = 0] = []] = at;
        expect(open < to && open < mark).toBe(true);
        expect(xml.slice(open, to).replace(/<[^>]*>/gu, "").trim()).not.toBe("");
      }
});

test("a line that goes with a comment of its own and the end of another comes back with both", async () => {
  const from = word(para(start + run("The rent is due.")) + para(run("Water is free.") + end + commented(1, run("Pets are not allowed."))) + para(run("Yours sincerely,")), { comments: { 1: "Dogs too?", 5: "Is all of this right?" } });
  const out = await joined({ base: from, theirs: await did(from, { remove: await named(from, "Water") }), now: from });
  expect(await said(out.file)).toEqual([["Is all of this right?", "The rent is due.", false]]);
  const back = await joined({ base: out.file, theirs: from, now: out.file });
  expect(await said(back.file)).toEqual(await said(from));
});

test("a line that comes back stands between the two lines it stood between, whatever became of their words", async () => {
  const [stone, friday, plans, yours] = ["Dear Mr Stone,", "Please pay it by Friday.", "Bring the plans along.", "Yours, Dana"] as const;
  for (const names of [true, false]) {
    const from = word([stone, friday, plans, yours].map((l, k) => para(run(l), names ? { id: `1B00000${k + 1}` } : {})).join(""));
    const at = (w: string): Promise<string> => named(from, w);
    const asked = await did(from, { comment: await at("plans"), text: "Which ones?" });
    const typed = await did(from, { line: await at("plans"), text: "Bring the new plans along." });
    const out = { remove: await at("plans") };
    const [next, before] = [{ line: await at("Yours"), text: "Ever yours, Dana" }, { line: await at("Friday"), text: "Please pay it by Monday." }];
    const ways: readonly (readonly [readonly Edit[], readonly [string, string]])[] = [
      [[out, next], [friday, "Ever yours, Dana"]],
      [[out, next, before], ["Please pay it by Monday.", "Ever yours, Dana"]],
      ...(names ? [[[out, { line: await at("Friday"), text: "Nobody smokes here." }, next], ["Nobody smokes here.", "Ever yours, Dana"]] as const] : []),
    ];
    for (const [edits, [above, below]] of ways)
      for (const [back, line] of [[asked, plans], [typed, "Bring the new plans along."]] as const) {
        const other = await did(from, ...edits);
        for (const [theirs, now] of [[back, other], [other, back]] as const) expect(await texts((await joined({ base: from, theirs, now })).file)).toEqual([stone, above, line, below]);
      }
  }
});

test("a tracked move of a line leaves its comment and its bookmark once, accepted or rejected", async () => {
  const text = "The rent is due on Monday.";
  const from = word(para(run("The letter begins here.")) + para(commented(1, run("The rent")) + marked("_Ref9", 9, run(" is due on Monday."))) + para(run("Yours sincerely,")), { comments: { 1: "Per month?" } });
  const theirs = await did(from, { move: await named(from, "rent"), after: await named(from, "Yours") });
  const r = await joined({ base: from, theirs, now: from }, { tracked: true });
  for (const [how, order] of [["accept", ["The letter begins here.", "Yours sincerely,", text]], ["reject", ["The letter begins here.", text, "Yours sincerely,"]]] as const) {
    const file = await decided(r.file, how);
    expect(await texts(file)).toEqual(order);
    expect(await said(file)).toEqual([["Per month?", "The rent", false]]);
    expect(partOf(file).split('w:name="_Ref9"')).toHaveLength(2);
  }
});

test("a new line stands behind the line before it, and of a line cut in two either half can have its name", async () => {
  const [whole, other, last] = ["The Importer shall name somebody who answers in writing.", "The Importer shall send the goods back in writing.", "The Exporter pays."] as const;
  const p = (text: string, id?: string): string => para(run(text), id === undefined ? {} : { id });
  const now = word(p(other, "1B000001") + p(whole, "1B000002") + p(last, "1B000003"));
  const halves = ["The Importer shall name somebody who answers in", "writing."] as const;
  for (const second of [true, false]) {
    const theirs = word(p(halves[0], second ? undefined : "1B000002") + p(halves[1], second ? "1B000002" : undefined));
    expect(await texts((await joined({ base: word(p(whole, "1B000002")), theirs, now })).file)).toEqual([other, ...halves, last]);
  }
  const more = word(p(whole, "1B000002") + p("A list goes with it."));
  expect(await texts((await joined({ base: word(p(whole, "1B000002")), theirs: more, now })).file)).toEqual([other, whole, "A list goes with it.", last]);
});

test("a line that one side moved takes along every part that the other cut it in, tracked or not", async () => {
  const [swept, tar, boats] = ["The loft is swept every Monday for £40 by its older members.", "Fresh tar stands outside near our fence.", "Boats return before dusk."].map((x) => para(run(x))) as [string, string, string];
  for (const [cut, tracked] of [["The loft| is swept every Monday for £40 by its older members.", false], ["The loft is swept every Monday| for £40 by its older members.", false], ["The loft is swept every Monday| for £40 by its older members.", true]].map(([x, how]) => [String(x).split("|"), how === true] as const)) {
    const now = word(cut.map((x) => para(run(x))).join("") + tar + boats);
    const r = await joined({ base: word(swept + tar + boats), theirs: word(tar + boats + swept), now }, { tracked });
    expect(await texts(await decided(r.file, "accept"))).toEqual(["Fresh tar stands outside near our fence.", "Boats return before dusk.", ...cut]);
    if (tracked) expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(now));
  }
});

test("a mark inside a word that nobody wrote, as of Word's spell checker, is in nobody's way", async () => {
  const styled = (text: string): string => run(text).replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>");
  const from = word(para(run("Due on 1 September 2025 at noon.")));
  const inside = ['<w:proofErr w:type="spellStart"/>', "<w:r><w:lastRenderedPageBreak/></w:r>", "<w:r><w:softHyphen/></w:r>", marked("_Ref4", 4, "")];
  const ways: readonly (readonly [Uint8Array, string])[] = [
    [word(para(run("Due on 1 September ") + styled("2025") + run(" at noon."))), "Due on 1 September **2025** at noon."],
    [word(para(run("Due on 1 September at noon."))), "Due on 1 September at noon."],
    [word(para(run("Due on 1 September 2026 at noon."))), "Due on 1 September 2026 at noon."],
    [word(para(run("Due on 1 September 2025 NEW at noon."))), "Due on 1 September 2025 NEW at noon."],
    [word(para("")), ""],
  ];
  for (const mark of inside)
    for (const [theirs, reads] of ways)
      for (const tracked of [false, true]) {
        const r = await joined({ base: from, theirs, now: word(para(run("Due on 1 September 202") + mark + run("5 at noon."))) }, { tracked });
        expect((await texts(await decided(r.file, "accept"))).map((t) => t.replaceAll("\u00ad", "").replaceAll("****", ""))).toEqual([reads]);
        expect(r.clashes).toEqual([]);
      }
});

test("what one side does to a part of a word on which the other put a comment comes over", async () => {
  const theirs = word(para(run("The fee is ") + run("50").replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>") + run("0 a month.")));
  const r = await joined({ base: word(para(run("The fee is 500 a month."))), theirs, now: word(para(run("The fee is ") + commented(1, run("50")) + run("0 a month.")), { comments: { 1: "Fifty?" } }) });
  expect(await texts(r.file)).toEqual(["The fee is **50**0 a month."]);
  expect(await said(r.file)).toEqual([["Fifty?", "50", false]]);
  expect(r.clashes).toEqual([]);
});

test("Enter within a word, waiting as a tracked change, marks the end that it put in and nothing else", async () => {
  const from = word(para(run("The fee is 500 a month."), { id: "1B000002" }) + para(run("The term is a year.")));
  const mark = '<w:rPr><w:ins w:id="9" w:author="Lena" w:date="2027-03-02T09:00:00Z"/></w:rPr>';
  const theirs = word(para(run("The fee is 5"), { id: "1B000002", props: mark }) + para(run("00 a month.")) + para(run("The term is a year.")));
  for (const tracked of [false, true]) {
    const r = await joined({ base: from, theirs, now: from }, { tracked });
    expect(partOf(r.file).match(/<w:ins /gu)).toHaveLength(1);
    expect(await texts(await decided(r.file, "accept"))).toEqual(["The fee is 5", "00 a month.", "The term is a year."]);
    expect(await texts(await decided(r.file, "reject"))).toEqual(["The fee is 500 a month.", "The term is a year."]);
  }
});

test("of two tabs to places of the line the one goes that theirs took out", async () => {
  const tab = (to: string): string => `<w:r><w:ptab w:relativeTo="margin" w:alignment="${to}" w:leader="none"/></w:r>`;
  const line = (...tabs: readonly string[]): Uint8Array => word(para(run("Bakery") + tabs.map(tab).join("") + run("Page")));
  const r = await joined({ base: line("center", "right"), theirs: line("right"), now: line("center", "right") });
  expect([...partOf(r.file).matchAll(/w:alignment="(\w+)"/gu)].map((m) => m[1])).toEqual(["right"]);
});

test("a sign is the same however a file spells it, so what one side took out goes", async () => {
  const from = word(para(run("The Buyer's name")) + table([["it's", "4"], ['the "Buyer"', "6"]]) + para(run("The end.")));
  const spelt = edited(from, "/word/document.xml", (xml) => xml.replace(/>([^<]*)</gu, (_, text: string) => `>${text.replaceAll("'", "&apos;").replaceAll('"', "&#x22;")}<`).replace(/ (w:\w+)="([^"']*)"/gu, " $1='$2'"));
  for (const [base, now] of [[from, spelt], [spelt, from]] as const) {
    const r = await joined({ base, theirs: word(para(run("The end."))), now });
    expect(await texts(r.file)).toEqual(["The end."]);
    expect(r.clashes).toEqual([]);
  }
});

test("a line whose words all go keeps its bookmarks, each start before its end, and its words come back into them", async () => {
  const [open4, open5] = ['<w:bookmarkStart w:id="4" w:name="_Toc4"/>', '<w:bookmarkStart w:id="5" w:name="_Ref5"/>'];
  const [close4, close5] = ['<w:bookmarkEnd w:id="4"/>', '<w:bookmarkEnd w:id="5"/>'];
  const marksIn = (file: Uint8Array): string[] => [...partOf(file).matchAll(/<w:bookmark(Start|End) w:id="(\d+)"|<w:t(?: [^>]*)?>(Roses)/gu)].map((m) => m[3] ?? `${m[1]} ${m[2]}`);
  for (const [open, close] of [[open5, close5], [open4 + open5, close4 + close5], [open4 + open5, close5 + close4]] as const)
    for (const tracked of [false, true]) {
      const file = word(para(run("The beds.")) + para(open + run("Roses grow by the wall.") + close) + para(run("See you.")));
      const emptied = await joined({ base: file, theirs: word(para(run("The beds.")) + para(open + close) + para(run("See you."))), now: file }, { tracked });
      const starts = marksIn(emptied.file).filter((m) => m !== "Roses");
      expect(starts.map((m) => m.split(" ")[0])).toEqual([...open.matchAll(/Start/gu)].map(() => "Start").concat([...close.matchAll(/End/gu)].map(() => "End")));
      const back = await joined({ base: emptied.file, theirs: file, now: emptied.file }, { tracked: false });
      expect(await texts(back.file)).toEqual(await texts(file));
      if (!tracked) expect(marksIn(back.file).indexOf("Roses")).toBe([...open.matchAll(/Start/gu)].length);
    }
});

test("a line whose words all go keeps the marks that stood round them, each beginning before it ends", async () => {
  const round: readonly ((inner: string) => string)[] = [(x) => marked("_Ref4", 4, x), (x) => marked("_Ref4", 4, marked("_Ref5", 5, x)), (x) => marked("_Ref4", 4, commented(1, x))];
  for (const marks of round) {
    const file = (words: string): Uint8Array => word(para(run("The harbour")) + para(marks(words === "" ? "" : run(words)), { props: HEADING }) + para(run("As said above.")), { comments: { 1: "Who?" } });
    const from = file("The quay");
    for (const tracked of [false, true]) {
      const r = await joined({ base: from, theirs: file(""), now: from }, { tracked });
      const made = await decided(r.file, "accept");
      expect(await texts(made)).toHaveLength(3);
      const xml = partOf(made);
      for (const id of [4, ...(xml.includes("_Ref5") ? [5] : [])]) expect(xml.indexOf(`<w:bookmarkStart w:id="${id}"`)).toBeLessThan(xml.indexOf(`<w:bookmarkEnd w:id="${id}"`));
      expect(r.clashes).toEqual([]);
    }
  }
});

test("a new comment on words that the other side wrote anew has its marks in their order", async () => {
  const from = word(para(run("Before the north side of the quay.")));
  const theirs = word(para(run("Before ") + commented(1, run("the north side")) + run(" of the quay.")), { comments: { 1: "Which one?" } });
  for (const now of ["Before it.", "Before the south end of the quay."]) {
    const r = await joined({ base: from, theirs, now: word(para(run(now))) });
    expect(await said(r.file)).toMatchObject([["Which one?", expect.anything(), false]]);
    const at = ["RangeStart", "RangeEnd", "Reference"].map((m) => partOf(r.file).indexOf(`<w:comment${m} `));
    expect(at).toEqual(at.toSorted((x, y) => x - y));
  }
});

test("a line that one side struck, pending, is struck with the comment on it that the other side put there meanwhile", async () => {
  const text = "The fee is 500 a month.";
  const struck = '<w:del w:id="9" w:author="Lena" w:date="2027-03-02T09:00:00Z"><w:r><w:delText>The fee is 500 a month.</w:delText></w:r></w:del>';
  const end = run("The term is a year.");
  const now = word(para(commented(1, run(text))) + para(end), { comments: { 1: "Is it?" } });
  const r = await joined({ base: word(para(run(text)) + para(end)), theirs: word(para(struck) + para(end)), now }, { prefer: "theirs" });
  expect(r.clashes).toEqual([]);
  expect([...partOf(r.file).matchAll(/<w:delText[^>]*>([^<]*)</gu)].map((m) => m[1]).join("")).toBe(text);
  expect((await linesOf(await decided(r.file, "reject"))).map((l) => [l.text, l.comments.map((c) => c.on)])).toEqual([[text, [text]], ["The term is a year.", []]]);
});

test("a cell is the same one whether or not a control stands round it in one of the files", async () => {
  const plain = word(table([["Lead", "Enter the result"], ["Tin", "None"]]));
  const typed = (file: Uint8Array): Uint8Array => edited(file, "/word/document.xml", (xml) => xml.replace("Enter the result", "Enter the result: none"));
  const boxed = edited(plain, "/word/document.xml", (xml) => xml.replace(/<w:tc>(?:(?!<\/w:tc>).)*Enter the result.*?<\/w:tc>/su, (cell) => `<w:sdt><w:sdtPr><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>${cell}</w:sdtContent></w:sdt>`));
  for (const [base, now] of [[plain, boxed], [boxed, plain], [boxed, boxed]] as const) {
    const { file, clashes } = await joined({ base, theirs: typed(base), now });
    expect(partOf(file).match(/<w:tc>/gu)).toHaveLength(4);
    expect(partOf(file).split("<w:sdt>")).toHaveLength(now === boxed ? 2 : 1);
    expect(partOf(file).replace(/<[^>]*>/gu, "")).toContain("Enter the result: none");
    expect(clashes).toEqual([]);
  }
});
