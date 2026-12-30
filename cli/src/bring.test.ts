// ao bring: what others did to copies of a Word file comes into it, each change and comment under its own author and
// date, and where two of them meet both are there or told. What was set aside in a comment can be made the change it says.
import { readFileSync } from "node:fs";
import { afterEach, expect, test } from "vitest";
import { decided, texts } from "../../calls/src/testing/calls.ts";
import { each } from "../../calls/src/testing/each.ts";
import { commented, edited, noteMark, para, partOf, run, table, tracked, word, type Made } from "../../calls/src/testing/word.ts";
import { bare } from "../../calls/src/testing/word-folder.ts";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LINES = {
  fee: "Members pay a fee of forty pounds a year.",
  oars: "Oars are kept in the rack by the north wall.",
  guests: "Guests may row once a season.",
  opens: "The boathouse opens at seven and closes at dusk.",
} as const;
type Line = keyof typeof LINES;
/** The rules, or a copy of them in which somebody made some lines something else, or none. */
function rules(at: Partial<Record<Line, string>> = {}, who = "Isolde Varnham", made: Made = {}): Uint8Array {
  const as = (xml: string): string => xml.replaceAll("Tove Berg", who).replaceAll("2027-03-02", who.startsWith("Isolde") ? "2027-03-01" : "2027-03-02");
  const file = edited(word((Object.keys(LINES) as Line[]).map((k) => at[k] ?? para(run(LINES[k]))).join(""), made), "/word/document.xml", as);
  return made.comments === undefined ? file : edited(file, "/word/comments.xml", as);
}
/** A line with words struck, or put in, or both in their place, waiting. */
function waiting(line: Line, was: string, now: string, id = 1): string {
  const [before = "", after = ""] = LINES[line].split(was);
  return para(run(before) + tracked("del", id, was) + (now === "" ? "" : tracked("ins", id + 1, now)) + run(after));
}
const putIn = (line: Line, behind: string, now: string, id = 1): string => {
  const at = LINES[line].indexOf(behind) + behind.length;
  return para(run(LINES[line].slice(0, at)) + tracked("ins", id, now) + run(LINES[line].slice(at)));
};

interface Brought {
  readonly path: string;
  readonly exit: number;
  readonly said: string;
}
async function bring(mine: Uint8Array, copies: Readonly<Record<string, Uint8Array>>, ...more: string[]): Promise<Brought> {
  const path = written("Rules.docx", mine);
  const r = await runAo(["bring", path, ...Object.entries(copies).map(([name, bytes]) => written(`${name}.docx`, bytes)), ...more], {});
  return { path, exit: r.exit, said: r.text };
}
const bytesOf = (path: string): Uint8Array => new Uint8Array(readFileSync(path));
/** The changes that wait in a file, whose they are and since when. */
const waits = (file: Uint8Array): string[] =>
  [...partOf(file).matchAll(/<w:(ins|del|moveFrom|moveTo) [^>]*w:author="([^"]*)" w:date="([^T]*)[^>]*[^/]>(.*?)<\/w:\1>/gsu)].map(([, kind, who, day, xml = ""]) => `${kind} ${who} ${day}: ${xml.replace(/<[^>]*>/gu, "")}`);
const said = (path: string): string[] => bodyLines(path).filter((l) => l.includes("↳ comment")).map((l) => bare(l.trim()));
const [ISOLDE, TOBIN] = ["Isolde Varnham 2027-03-01", "Tobin Oakhurst 2027-03-02"];
const SIXTY = rules({ fee: waiting("fee", "forty", "sixty") }, "Tobin Oakhurst");

test("each change and comment of a copy comes in under its author and day; refused it is the file as it was, accepted everybody's words", async () => {
  const mine = rules();
  const isolde = rules({ fee: waiting("fee", "forty", "fifty"), guests: "" , oars: para(commented(1, run(LINES.oars))) }, "Isolde Varnham", { comments: { 1: "Which rack?" } });
  const row = para(tracked("ins", 5, "Dogs stay ashore.")).replace("<w:p>", '<w:p><w:pPr><w:rPr><w:ins w:id="6" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/></w:rPr></w:pPr>');
  const tobin = rules({ oars: para(run(LINES.oars)) + row, opens: waiting("opens", "at dusk", "at nine") }, "Tobin Oakhurst");
  const b = await bring(mine, { Isolde: isolde, Tobin: tobin });
  expect([b.exit, waits(bytesOf(b.path))]).toEqual([0, [`del ${ISOLDE}: forty`, `ins ${ISOLDE}: fifty`, `ins ${TOBIN}: Dogs stay ashore.`, `del ${TOBIN}: at dusk`, `ins ${TOBIN}: at nine`]]);
  expect(said(b.path)).toEqual([`↳ comment #1 by Isolde Varnham on "${LINES.oars}": Which rack?`]);
  // A line that a copy lacks, with no change that says so, stays and is named.
  expect(b.said).toContain(LINES.guests);
  expect(await texts(await decided(bytesOf(b.path), "reject"))).toEqual(Object.values(LINES));
  expect(await texts(await decided(bytesOf(b.path), "accept"))).toEqual([LINES.fee.replace("forty", "fifty"), LINES.oars, "Dogs stay ashore.", LINES.guests, LINES.opens.replace("at dusk", "at nine")]);
  expect(await runAo(["undo", b.path], {})).toMatchObject({ exit: 0 });
  expect(bytesOf(b.path)).toEqual(mine);
});

test("where two copies meet both sides are there or told: the same change once, others beside each other, or one in a comment that says it", async () => {
  const meet: readonly (readonly [says: string, line: Line, theirs: readonly [string, string], waits: readonly string[], told: readonly [comment: string | null, words: string]])[] = [
    ["the same change", "oars", [waiting("oars", " by the north wall", ""), waiting("oars", " by the north wall", "")], [`del ${ISOLDE}:  by the north wall`], [null, "made the same change as Isolde Varnham"]],
    ["other words for the same", "fee", [waiting("fee", "forty", "fifty"), waiting("fee", "forty", "sixty")], [`del ${ISOLDE}: forty`, `ins ${ISOLDE}: fifty`, `ins ${TOBIN}: sixty`], [null, "both insertions are pending side by side"]],
    ["deletions that overlap", "oars", [waiting("oars", "in the rack ", ""), waiting("oars", "rack by the north ", "")], [`del ${ISOLDE}: in the rack `], ['Tobin Oakhurst suggested: delete "rack by the north "', "Clash in"]],
    ["a deletion and another's words for them", "oars", [waiting("oars", "rack by the north ", ""), waiting("oars", "north", "south")], [`del ${ISOLDE}: rack by the north `], ['Tobin Oakhurst suggested: replace "north" with "south"', "Clash in"]],
    ["two insertions at one place", "guests", [putIn("guests", "Guests", " of members"), putIn("guests", "Guests", " over ten")], [`ins ${ISOLDE}:  of members`, `ins ${TOBIN}:  over ten`], [null, ""]],
  ];
  await each(meet, async (_, line, [first, second], waitsNow, [comment, told]) => {
    const b = await bring(rules(), { Isolde: rules({ [line]: first }), Tobin: rules({ [line]: second }, "Tobin Oakhurst") });
    expect([b.exit, waits(bytesOf(b.path))]).toEqual([0, waitsNow]);
    expect(said(b.path)).toEqual(comment === null ? [] : [expect.stringContaining(comment)]);
    expect(b.said).toContain(told);
    expect(await texts(await decided(bytesOf(b.path), "reject"))).toEqual(Object.values(LINES));
  });
});

test("what was done without tracking, to a change that waits in the file already or in a page's head is not brought and is named", async () => {
  const mine = rules({ opens: putIn("opens", "seven", " sharp") }, "Perrin Ashgrove");
  const copy = rules({ fee: para(run(LINES.fee.replace("forty", "eighty"))), opens: para(run("The boathouse opens at seven") + tracked("del", 4, " and closes at dusk") + run(".")), guests: para(run(LINES.guests) + noteMark(1)) }, "Isolde Varnham", { footnotes: { 1: "With a member." }, header: para(tracked("ins", 9, "Draft")) });
  const b = await bring(mine, { Isolde: copy });
  expect(b.exit).toBe(0);
  expect(b.said).toContain(`changed "${LINES.fee}" without tracking, to "${LINES.fee.replace("forty", "eighty")}": left as the file has it`);
  expect(partOf(bytesOf(b.path))).not.toContain("eighty");
  expect(waits(bytesOf(b.path))).toContain("ins Perrin Ashgrove 2027-03-02:  sharp");
  expect(b.said).toMatch(/header/u);
});

test("a row that a copy put in or struck comes as a row, and a paragraph that it moved as one move", async () => {
  const mark = (kind: string, id: number): string => `<w:${kind} w:id="${id}" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/>`;
  const rows = table([["Boat", "Berth"], ["Tern", "4"], ["Wren", "7"]]);
  const [head = "", tern = "", wren = ""] = rows.match(/<w:tr>.*?<\/w:tr>/gsu) ?? [];
  const changed = rows.replace(tern, tern.replace("<w:tr>", `<w:tr><w:trPr>${mark("del", 1)}</w:trPr>`).replaceAll(/<w:r>(<w:t.*?)<\/w:r>/gu, (_, t: string) => `<w:del w:id="2" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"><w:r>${t.replaceAll("w:t", "w:delText")}</w:r></w:del>`))
    .replace(wren, wren + head.replace("<w:tr>", `<w:tr><w:trPr>${mark("ins", 3)}</w:trPr>`).replace(run("Boat"), tracked("ins", 4, "Gull")).replace(run("Berth"), tracked("ins", 5, "9")));
  const b = await bring(rules({ guests: rows }), { Tobin: rules({ guests: changed }, "Tobin Oakhurst") });
  expect([b.exit, b.said.includes("Not brought as it stood")]).toEqual([0, false]);
  expect((await texts(await decided(bytesOf(b.path), "accept"))).filter((t) => t.startsWith("|"))).toEqual(["| Boat | Berth |", "| Wren | 7 |", "| Gull | 9 |"]);
  const half = (side: "From" | "To", id: number): string => {
    const at = `w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"`;
    return `<w:p><w:pPr><w:rPr><w:move${side} w:id="${id}" ${at}/></w:rPr></w:pPr><w:move${side}RangeStart w:id="${id + 1}" w:name="move1" ${at}/><w:move${side} w:id="${id + 2}" ${at}>${run(LINES.guests)}</w:move${side}><w:move${side}RangeEnd w:id="${id + 1}"/></w:p>`;
  };
  const moved = rules({ fee: half("To", 20) + para(run(LINES.fee)), guests: half("From", 10) }, "Tobin Oakhurst");
  const m = await bring(rules(), { Tobin: moved });
  expect(waits(bytesOf(m.path))).toEqual([`moveTo ${TOBIN}: ${LINES.guests}`, `moveFrom ${TOBIN}: ${LINES.guests}`]);
  expect(await texts(await decided(bytesOf(m.path), "accept"))).toEqual([LINES.guests, LINES.fee, LINES.oars, LINES.opens]);
  expect(await texts(await decided(bytesOf(m.path), "reject"))).toEqual(Object.values(LINES));
});

test("a comment comes once with its words, also on words that another copy strikes and in a file that is brought again", async () => {
  const asked = rules({ oars: para(run("Oars are kept in the rack ") + commented(1, run("by the north wall")) + run(".")) }, "Tobin Oakhurst", { comments: { 1: "Is it dry there?" } });
  const b = await bring(rules(), { Isolde: rules({ oars: waiting("oars", " by the north wall", "") }), Tobin: asked });
  expect(said(b.path)).toEqual([expect.stringMatching(/by Tobin Oakhurst on "by the north wall".*: Is it dry there\?$/u)]);
  const again = await runAo(["bring", b.path, written("Tobin.docx", asked)], {});
  expect([again.exit, said(b.path).length]).toEqual([0, 1]);
});

test("words given bring the changes that have them and nothing else, and words of none are said", async () => {
  const copy = rules({ fee: waiting("fee", "forty", "fifty"), opens: waiting("opens", "dusk", "nine", 3) });
  const b = await bring(rules(), { Isolde: copy }, "--only", "nine");
  expect(waits(bytesOf(b.path))).toEqual([`del ${ISOLDE}: dusk`, `ins ${ISOLDE}: nine`]);
  const none = await bring(rules(), { Isolde: copy }, "--only", "canoe");
  expect([none.said.includes('"canoe"'), bytesOf(none.path)]).toEqual([true, rules()]);
});

test("a change set aside in a comment becomes that person's change, or is made at once, and one that waits becomes a comment", async () => {
  const clash = async (): Promise<string> => (await bring(rules(), { Isolde: rules({ oars: waiting("oars", "in the rack ", "") }), Tobin: rules({ oars: waiting("oars", "rack by the north ", "") }, "Tobin Oakhurst") })).path;
  const turned = async (path: string, of: string, from: string, to: string): Promise<string> => {
    editBody(path, (all) => all.map((l) => (l.includes("↳") && l.includes(of) ? l.replace(`↳ ${from}`, `↳ ${to}`) : l)));
    const s = await runAo(["save", path], {});
    expect(s.exit, s.text).toBe(0);
    return s.text;
  };
  const theirs = await clash();
  await turned(theirs, "Tobin Oakhurst suggested", "comment", "pending");
  // The other side of the same words is refused with it.
  expect([waits(bytesOf(theirs)), said(theirs)]).toEqual([[`del ${TOBIN}: rack by the north `], []]);
  const made = await clash();
  await turned(made, "Tobin Oakhurst suggested", "comment", "accept");
  expect([waits(bytesOf(made)), (await texts(bytesOf(made)))[1]]).toEqual([[], "Oars are kept in the wall."]);
  const neither = await clash();
  await turned(neither, "deletion by Isolde Varnham", "pending", "comment");
  expect([waits(bytesOf(neither)), said(neither).length, (await texts(bytesOf(neither)))[1]]).toEqual([[], 2, LINES.oars]);
});

test("a turned line is made in a save of its own, and what a person wrote that reads like a change is no such comment", async () => {
  const b = await bring(rules(), { Tobin: SIXTY });
  editBody(b.path, (all) => all.map((l) => (l.includes("↳ pending") ? l.replace("↳ pending", "↳ comment") : l.replace("once a season", "twice a season"))));
  const first = await runAo(["save", b.path], {});
  expect([first.exit, (await texts(bytesOf(b.path)))[2], waits(bytesOf(b.path)).length]).toEqual([1, "Guests may row twice a season.", 2]);
  expect(await runAo(["save", b.path], {})).toMatchObject({ exit: 0 });
  expect([waits(bytesOf(b.path)), said(b.path)]).toEqual([[], [expect.stringContaining('Tobin Oakhurst suggested: replace "forty" with "sixty"')]]);
  const own = written("Own.docx", rules({ fee: para(commented(1, run(LINES.fee))) }, "Tobin Oakhurst", { comments: { 1: 'Isolde Varnham suggested: replace "forty" with "ten"' } }));
  await runAo(["open", own], {});
  editBody(own, (all) => all.map((l) => l.replace("↳ comment", "↳ pending")));
  const no = await runAo(["save", own], {});
  expect([no.exit, bytesOf(own)]).toEqual([1, rules({ fee: para(commented(1, run(LINES.fee))) }, "Tobin Oakhurst", { comments: { 1: 'Isolde Varnham suggested: replace "forty" with "ten"' } })]);
});

test("nothing is brought over edits that no save took, from a file of another kind, or onto itself", async () => {
  const path = written("Rules.docx", rules());
  const copy = written("Tobin.docx", SIXTY);
  await runAo(["open", path], {});
  editBody(path, (all) => all.map((l) => l.replace("forty", "ten")));
  const r = await runAo(["bring", path, copy], {});
  expect([r.exit, r.text.startsWith("Not brought"), bytesOf(path)]).toEqual([1, true, rules()]);
  for (const other of [path, written("List.xlsx", SIXTY), "gone.docx"]) expect((await runAo(["bring", path, other], {})).exit).toBe(2);
});
