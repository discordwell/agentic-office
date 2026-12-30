// A reviewer's pending changes decided on their ↳ lines: each kind in the form Word writes it, together with what else
// the same save edits, moves or takes out in those lines, and what a save cannot tell and leaves with its reason.
import { describe, expect, it, test } from "vitest";
import { each } from "../testing/each.ts";
import { marks, turned, words } from "../testing/word-marks.ts";
import { file, itemOf, laidOut, p, saved, under, type WordSaved } from "../testing/word-folder.ts";
import { para, partOf, run, tracked } from "../testing/word.ts";

type Lines = (lines: string[]) => readonly string[];
type Choice = "accept" | "reject";
const BY = 'w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"';
const ins = (id: number, text: string): string => tracked("ins", id, text);
const del = (id: number, text: string): string => tracked("del", id, text);
const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);
/** One edit after the other, on the lines that are no ↳ lines but where it is a decision. */
const both = (...edits: readonly Lines[]): Lines => (all) => edits.reduce<readonly string[]>((ls, e) => e([...ls]), all);
const typed = (was: string, now: string): Lines => (all) => all.map((l) => (isUnder(l) ? l : l.replace(was, now)));
const without = (text: string): Lines => (all) => all.filter((l) => isUnder(l) || !l.includes(text));
const about = (choice: Choice, ...texts: readonly string[]): Lines => (all) =>
  all.map((l) => (isUnder(l) && texts.some((t) => l.includes(t)) ? l.replace("pending", choice) : l));
const cell = (inner: string, pr = ""): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`;
const rows = (...of: readonly string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${of.join("")}</w:tbl>`;
const row = (a: string, b: string, pr = ""): string => `<w:tr>${pr === "" ? "" : `<w:trPr>${pr}</w:trPr>`}${cell(p(a))}${cell(p(b))}</w:tr>`;
const mark = (kind: string, id: number): string => `<w:rPr><w:${kind} w:id="${id}" ${BY}/></w:rPr>`;
const half = (way: "From" | "To", id: number, text: string): string =>
  `<w:move${way}RangeStart w:id="${id}" ${BY} w:name="move1"/><w:move${way} w:id="${id + 1}" ${BY}>${run(text)}</w:move${way}><w:move${way}RangeEnd w:id="${id}"/>`;
const [TOP, END] = [p("Mill rules."), p("Ask the miller.")];

describe("each kind of a reviewer's change goes in or goes back by the word on its ↳ line", () => {
  const plain = (...of: readonly string[]): string[] => ["Mill rules.", ...of, "Ask the miller."];
  const kinds: readonly (readonly [string, string, readonly string[], readonly string[]])[] = [
    ["words put in", para(run("Bring gloves") + ins(5, " and a saw") + run(".")), plain("Bring gloves and a saw."), plain("Bring gloves.")],
    ["words struck", para(run("Bring gloves") + del(5, " and a saw") + run(".")), plain("Bring gloves."), plain("Bring gloves and a saw.")],
    ["words in another look", para(`<w:r><w:rPr><w:b/><w:rPrChange w:id="5" ${BY}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Bring gloves.</w:t></w:r>`), plain("**Bring gloves.**"), plain("*Bring gloves.*")],
    ["a paragraph in another style", para(run("Tools"), { props: `<w:pStyle w:val="Heading2"/><w:pPrChange w:id="5" ${BY}><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:pPrChange>` }), plain("## Tools"), plain("# Tools")],
    ["a paragraph numbered", para(run("Tools"), { props: `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/><w:ins w:id="5" ${BY}/></w:numPr>` }), plain("- ⟨1.⟩ Tools"), plain("Tools")],
    ["a new paragraph", para(ins(5, "Bring gloves."), { props: mark("ins", 6) }), plain("Bring gloves."), plain()],
    ["a paragraph struck", para(del(5, "Bring gloves."), { props: mark("del", 6) }), plain(), plain("Bring gloves.")],
    ["a paragraph moved", para(half("From", 5, "Bring gloves."), { props: mark("moveFrom", 9) }) + p("Pay here.") + para(half("To", 7, "Bring gloves."), { props: mark("moveTo", 10) }), plain("Pay here.", "Bring gloves."), plain("Bring gloves.", "Pay here.")],
    ["a new row", rows(row("Oats", "3"), row("Rye", "4", `<w:ins w:id="5" ${BY}/>`)), plain("| Oats | 3 |", "| Rye | 4 |"), plain("| Oats | 3 |")],
    ["a row struck", rows(row("Oats", "3"), row("Rye", "4", `<w:del w:id="5" ${BY}/>`)), plain("| Oats | 3 |"), plain("| Oats | 3 |", "| Rye | 4 |")],
    ["a cell joined to the one above", rows(`<w:tr>${cell(p("Oats"), `<w:cellMerge w:id="5" ${BY} w:vMerge="rest"/>`)}${cell(p("3"))}</w:tr>`, `<w:tr>${cell(p("Rye"), `<w:cellMerge w:id="6" ${BY} w:vMerge="cont"/>`)}${cell(p("4"))}</w:tr>`), plain("| Oats ¶ Rye | 3 |", "| ⟨merged above⟩ | 4 |"), plain("| Oats | 3 |", "| Rye | 4 |")],
  ];
  it("each kind of change, taken or refused, leaves the words that Word leaves", () =>
    each(kinds, async (_, held, accepted, rejected) => {
      const made = file(TOP, held, END);
      for (const [choice, now] of [["accept", accepted], ["reject", rejected]] as const) {
        const s = await saved(made, turned(choice));
        expect([s.problems, marks(s.xml()), await words(s.file)]).toEqual([[], [], now]);
      }
    }));
});

test("one line at the text's end decides all of a person's changes, and leaves another's and those told otherwise", async () => {
  const many = Array.from({ length: 12 }, (_, k) => para(run(`Rule ${k + 1}`) + ins(20 + k, ` of ${k + 30}`)));
  const made = file(...many, para(run("Sign") + ins(50, " here").replace("Tove Berg", "Karl Wren")));
  const all = [...(await laidOut(made)).get("body.md")?.split("\n") ?? []].filter((l) => /↳ pending\b.*Tove Berg/u.test(l));
  expect([all.length, all.at(-1)]).toEqual([13, expect.stringMatching(/all .*12/u)]);
  const s = await saved(made, both(about("reject", '" of 33"'), (ls) => ls.map((l) => (l === all.at(-1) ? l.replace("pending", "accept") : l))));
  const now = await words(s.file);
  expect([now[2], now[3], now[4]]).toEqual(["Rule 3 of 32", "Rule 4", "Rule 5 of 34"]);
  expect(marks(s.xml())).toEqual(["ins"]);
});

/** The file saved so, directly and tracked, with every pending change of the reviewer's gone in both; its lines once what is left is accepted. */
async function twice(made: Uint8Array, edit: Lines): Promise<string[]> {
  const read: string[][] = [];
  for (const track of [false, true]) {
    const s = await saved(made, edit, { tracked: track });
    expect([s.problems, partOf(s.file).includes("Tove Berg")]).toEqual([[], false]);
    read.push((await words((await saved(s.file, turned("accept"))).file)).filter((l) => l !== ""));
  }
  expect(read[1]).toEqual(read[0]);
  return read[0] ?? [];
}

describe("a decision stands beside what else the save does to the line", () => {
  const TWICE = para(run("Feed the goats and ") + ins(7, "the ") + run("geese."));
  const cases: readonly (readonly [string, string, Lines, readonly string[]])[] = [
    ["the line taken out, though the words put in stand in it twice", TWICE, both(turned("reject"), without("Feed the")), []],
    ["the line rewritten", TWICE, both(turned("reject"), typed("Feed the goats and the geese", "Count the geese")), ["Count the geese."]],
    ["the accepted words taken out by hand", para(run("Open at seven.") + ins(7, " Wait outside.")), both(turned("accept"), typed(" Wait outside.", "")), ["Open at seven."]],
    ["the cell emptied", rows(`<w:tr>${cell(p("Keys") + TWICE)}${cell(p("4"))}</w:tr>`), both(turned("accept"), (all) => all.map((l) => l.replace(/\| Keys.*geese\. \|/u, "|  |"))), ["|  | 4 |"]],
    ["the row taken out", rows(row("Oats", "3"), `<w:tr>${cell(TWICE)}${cell(p("4"))}</w:tr>`), both(turned("reject"), without("Feed the")), ["| Oats | 3 |"]],
    ["the line moved, its rejected words still in it", para(run("Bring gloves") + ins(7, " and a saw") + run(".")) + p("Pay here."), both(turned("reject"), (all) => [...all.slice(0, 1), ...all.slice(3, 4), ...all.slice(1, 3), ...all.slice(4)]), ["Pay here.", "Bring gloves."]],
    ["a new line under it", para(run("Bring gloves") + del(7, " and a saw") + run(".")), both(turned("reject"), (all) => under("↳", "Pay here.")(all)), ["Bring gloves and a saw.", "Pay here."]],
    ["the struck paragraph written again", para(del(7, "Pay here."), { props: mark("del", 8) }) + p("Ring."), both(turned("reject"), (all) => all.flatMap((l) => (l.includes("Ring.") ? ["Pay here.", l] : [l]))), ["Pay here.", "Ring."]],
    ["two parted lines written as one", para(run("Pay here. "), { props: mark("ins", 7) }) + p("Ring."), both(turned("reject"), without("Ring."), typed("Pay here.", "Pay here. Ring.")), ["Pay here. Ring."]],
  ];
  it("a decision and an edit of the same line in one save both hold", () =>
    each(cases, async (_, held, edit, now) => {
      expect(await twice(file(TOP, held, END), edit)).toEqual(["Mill rules.", ...now, "Ask the miller."]);
    }));
});

describe("what a save cannot tell waits with its reason, and the rest of the save is written", () => {
  const waits = async (held: string, edit: Lines, tracked = false): Promise<WordSaved> => {
    const made = file(TOP, held, END);
    const s = await saved(made, both(edit, typed("Ask the miller", "Ask the baker")), { tracked });
    expect(s.problems.length).toBeGreaterThan(0);
    const kept = (await words(s.file)).slice(1, -1);
    expect(kept).toEqual((await words(made)).slice(1, -1));
    expect((await words(s.file)).at(-1)).toBe("Ask the baker.");
    return s;
  };
  const STRUCK = para(run("Bring gloves") + del(7, " and a saw") + run(" on Friday."));
  const PUT = para(run("Bring gloves") + ins(7, " and a saw") + run(" on Friday."));
  it("other words typed where a rejected deletion's words come back", async () => {
    await waits(STRUCK, both(turned("reject"), typed("gloves", "gloves and an axe")));
  });
  it("a struck line written again in other words, or a line under one that comes back", async () => {
    const line = para(del(7, "Pay at the hut."), { props: mark("del", 8) }) + p("Ring.");
    const over = (...of: string[]): Lines => both(turned("reject"), (all) => all.flatMap((l) => (l.includes("Ring.") ? [...of, l] : [l])));
    await waits(line, over("Pay at the small hut."));
    expect((await saved(file(TOP, line, END), over("Pay at the hut.", "Bring coins only."))).problems).toHaveLength(1);
  });
  it("a line moved directly with a change in it undecided, and one whose struck words the old place would keep", async () => {
    const down: Lines = (all) => [...all.slice(0, 1), ...all.slice(3, 5), ...all.slice(1, 3), ...all.slice(5)];
    const two = p("The old wheel turns slowly.") + p("Pay at the hut.");
    await waits(STRUCK + two, down);
    await waits(STRUCK + two, both(turned("reject"), down));
    await waits(PUT + two, down);
  });
  it("somebody else's pending words cleared by a direct save; a tracked one strikes them inside her insertion", async () => {
    await waits(PUT, typed("Bring gloves and a saw on Friday.", "Bring boots."));
    const s = await saved(file(TOP, PUT, END), typed(" and a saw", ""), { tracked: true });
    expect([s.problems, marks(s.xml())]).toEqual([[], ["ins", "del"]]);
    expect(s.xml()).toMatch(/<w:ins w:id="7"[^>]*Tove Berg[^>]*><w:del [^>]*Ann Teal/u);
  });
});

test("a line that has its ↳ line run into it, or runs into one, is read as both where one is unchanged, and else waits", async () => {
  const made = file(TOP, para(run("Bring gloves") + ins(7, " and a saw") + run(".")), p("Pay here."), END);
  const joined = (edit: Lines): Lines => (all) => {
    const now = edit([...all]);
    const k = now.findIndex(isUnder);
    return [...now.slice(0, k), `${now[k] ?? ""}${now[k + 1] ?? ""}`, ...now.slice(k + 2)];
  };
  const same = await saved(made, both(joined((l) => l), typed("Mill", "New mill")));
  expect([await words(same.file), marks(same.xml())]).toEqual([["New mill rules.", "Bring gloves and a saw.", "Pay here.", "Ask the miller."], ["ins"]]);
  const one = await saved(made, joined(typed("Pay here", "Pay there")));
  expect((await words(one.file))[2]).toBe("Pay there.");
  const two = await saved(made, joined(both(turned("accept"), typed("Pay here", "Pay there"))));
  expect([two.problems.length > 0, (await words(two.file))[2], marks(two.xml())]).toEqual([true, "Pay here.", ["ins"]]);
});

test("a reviewer's row and the lines about it stay theirs beside a new row, and one that is deleted under tracking is struck in her insertion", async () => {
  const made = file(TOP, rows(row("Oats", "3"), row("Rye", "4", `<w:ins w:id="5" ${BY}/>`)), END);
  const more = await saved(made, under("| Rye |", "| Spelt | 5 |"), { tracked: true });
  expect(marks(more.xml()).filter((m) => m.startsWith("row"))).toEqual(["row ins", "row ins"]);
  expect(partOf((await saved(more.file, turned("reject", "your "))).file)).toBe(partOf(made));
  const gone = await saved(made, (all) => all.filter((l) => !l.includes("| Rye |")), { tracked: true });
  expect(marks(gone.xml()).filter((m) => m.startsWith("row"))).toEqual(["row ins", "row del"]);
});

test("words changed under a reviewer's change of look stay under it, and its reject takes the look off them all", async () => {
  const look = `<w:rPr><w:b/><w:rPrChange w:id="5" ${BY}><w:rPr/></w:rPrChange></w:rPr>`;
  const made = file(TOP, para(run("Pay ") + `<w:r>${look}<w:t>before the dusk bell</w:t></w:r>` + run(" at the hut.")), END);
  for (const track of [false, true]) {
    const s = await saved(made, typed("dusk", "evening"), { tracked: track });
    expect((await words(s.file))[1]).toBe("Pay **before the evening bell** at the hut.");
    const back = await saved(s.file, turned("reject", "Tove Berg"));
    expect((await words(back.file))[1]).toBe("Pay before the evening bell at the hut.");
  }
});

test("a list's item that a reviewer moved up counts as it reads, and a decision takes the numbers along", async () => {
  const item = (text: string, more = ""): string => para(text.startsWith("<") ? text : run(text), { props: itemOf(2) + more });
  const made = file(item("Oats"), item(ins(5, "Rye"), mark("ins", 6)), item("Spelt"));
  expect((await words((await saved(made, turned("reject"))).file))).toEqual(["- ⟨1.⟩ Oats", "- ⟨2.⟩ Spelt"]);
  expect((await words((await saved(made, turned("accept"))).file))).toEqual(["- ⟨1.⟩ Oats", "- ⟨2.⟩ Rye", "- ⟨3.⟩ Spelt"]);
});
