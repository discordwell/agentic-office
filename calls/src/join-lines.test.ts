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
  for (const [i, theirs] of ways.entries())
    for (const [k, now] of ways.entries()) {
      const { file } = await joined({ base: from, theirs: theirs.file, now: now.file }, { tracked: (i + k) % 2 === 1 });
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
