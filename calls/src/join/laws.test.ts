// What holds of every join, whatever two people did to one file: shown on each two of a list of things that people do.
import { expect, test } from "vitest";
import { compare, join, type Change, type JoinOptions, type WordJoined } from "../index.ts";
import { decided, linesOf, NOW } from "../testing/calls.ts";
import { cutOf, joined as joinedCut } from "../testing/cuts.ts";
import { commented, HEADING, ITEM, marked, noteMark, para, replaced, run, table, word } from "../testing/word.ts";

const LOFT = "The loft is swept every Monday for £40 by its older members.";
const [OUT, TAR] = ["Fresh tar stands outside", "near our fence."] as const;
const [GUESTS, ASK] = ["Guests sign that visitor book.", "Questions go to Dana."] as const;
const p = (text: string, id: number, props = ""): string => para(text.startsWith("<") ? text : run(text), { id: `1B0000${10 + id}`, props });
/** The file in its pieces, any of them made another. */
const BASE = {
  head: "Boat yard",
  title: p("Rules", 0, HEADING),
  loft: p(LOFT, 1),
  tar: p(`${OUT} ${TAR}`, 2),
  items: p("Boats return before dusk.", 3, ITEM) + p("Lamps hang at both ends.", 4, ITEM),
  rows: table([["Berth", "Fee"], ["Tern", "9"], ["Heron", "7"]]),
  guests: p(commented(1, run(GUESTS)), 5),
  ask: p(marked("_Ref1", 7, run(ASK)), 6),
  said: "Which volume?",
  why: "",
  except: "",
};
const yard = (of: Partial<typeof BASE> = {}): Uint8Array => {
  const f = { ...BASE, ...of };
  return word(f.title + f.loft + f.tar + f.items + f.rows + f.guests + f.ask, {
    header: para(run(f.head)),
    comments: { ...(f.said === "" ? {} : { 1: f.said }), ...(f.why === "" ? {} : { 2: f.why }) },
    ...(f.except === "" ? {} : { footnotes: { 1: f.except } }),
  });
};
/** What one person does. No two of them type the same word, but where they change the same sum. */
const HANDS: Readonly<Record<string, Partial<typeof BASE>>> = {
  "a word of a line": { loft: p(run("The loft is ") + run("scrubbed").replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>") + run(LOFT.slice(17)), 1, '<w:jc w:val="center"/>') },
  "its sum": { loft: p(LOFT.replace("£40", "£55"), 1) },
  "its sum, otherwise": { loft: p(LOFT.replace("£40", "£62"), 1) },
  "words at its end": { loft: p(`${LOFT} Bring brooms along.`, 1) },
  "Enter in it": { loft: p("The loft is swept every Monday", 1) + p(" for £40 by its older members.", 8) },
  "Backspace after it": { loft: p(`${LOFT}${OUT} ${TAR}`, 1), tar: "" },
  "it goes": { loft: "" },
  "it moves": { loft: "", ask: BASE.ask + p(LOFT, 1) },
  "a line after it": { loft: p(LOFT, 1) + p("Ladders stay upstairs.", 8) },
  "a footnote on it": { loft: p(run(LOFT) + noteMark(1), 1), except: "Except holidays." },
  "a comment on it": { loft: p(commented(2, run(LOFT)), 1), why: "Why so often?" },
  "Enter in the next": { tar: p(OUT, 8) + p(TAR, 2) },
  "a row": { rows: table([["Berth", "Fee"], ["Tern", "9"], ["Gannet", "12"], ["Heron", "7"]]) },
  "a cell": { rows: table([["Berth", "Fee"], ["Tern", "31"], ["Heron", "7"]]) },
  "a column": { rows: table([["Berth", "Length", "Fee"], ["Tern", "5m", "9"], ["Heron", "6m", "7"]]) },
  "a comment goes with its line": { guests: "", said: "" },
};
const base = yard();
const files = Object.entries(HANDS).map(([name, of]) => ({ name, file: yard(of) }));
interface Pair {
  readonly says: string;
  readonly theirs: Uint8Array;
  readonly now: Uint8Array;
}
/** Two that work on the same lines or the same table meet in every pair; what is far from both, with a line that goes or moves. */
const near = (a: string, b: string): boolean => {
  const [x, y] = [a, b].map((name) => Object.keys(HANDS[name] ?? {}).filter((k) => k !== "ask").map((k) => (k === "tar" ? "loft" : k))) as [string[], string[]];
  return x.some((k) => y.includes(k)) || [a, b].some((name) => name === "it goes" || name === "it moves");
};
const pairs: readonly Pair[] = files.flatMap((a) => files.flatMap((b) => (a === b || !near(a.name, b.name) ? [] : [{ says: `${a.name} | ${b.name}`, theirs: a.file, now: b.file }])));
/** Pairs of which the two sides have the same lines in another order, or a line cut again where the other made two one. */
const ORDER = ["Backspace after it | it moves", "Backspace after it | a line after it", "it goes | it moves", "Enter in the next | Backspace after it"];

async function joined(from: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<WordJoined> {
  const r = await join({ base: from, theirs, now }, { author: "Ann Teal", now: NOW, tracked: false, ...more });
  if (!r.ok || r.format !== "word") throw new Error(JSON.stringify(r));
  return r;
}
const once = new Map<Pair, Promise<WordJoined>>();
/** What the two make, worked out once for all the rules. */
const made = (p: Pair): Promise<WordJoined> => {
  const r = once.get(p) ?? joined(base, p.theirs, p.now);
  once.set(p, r);
  return r;
};
/** Each pair for which a rule does not hold, with what is wrong. */
async function wrong(some: readonly Pair[], holds: (pair: Pair) => Promise<unknown>): Promise<string[]> {
  const out: string[] = [];
  for (const pair of some) {
    const what = await holds(pair).catch((e: unknown) => String(e));
    if (what !== null) out.push(`${pair.says}: ${JSON.stringify(what)}`);
  }
  return out;
}
/** The words of a file as they are read, one after the other, without their looks and the lines and cells they stand in. */
const reads = async (file: Uint8Array): Promise<string> =>
  (await linesOf(file)).map((l) => l.text.replace(/^(?:\[[^\]]*\] )+|\*\*|⟦table[^⟧]*⟧|\|/gu, "")).join(" ").replace(/\s+/gu, " ");
const differ = (a: string, b: string): unknown => (a === b ? null : [a, b]);
/** How often each word stands in some texts. */
function counted(texts: readonly string[]): Map<string, number> {
  const all = new Map<string, number>();
  for (const w of texts.join("\n").replace(/⟦table[^⟧]*⟧|\[\^\d+\]|\[[^\]]*\](?=\s)|⟨\d+\.⟩/gu, " ").match(/[\p{L}\p{N}£]+/gu) ?? []) all.set(w, (all.get(w) ?? 0) + 1);
  return all;
}
const words = async (file: Uint8Array): Promise<Map<string, number>> => counted((await linesOf(file)).flatMap((l) => [l.text, ...l.comments.map((c) => c.text)]));
const brief = (changes: readonly Change[]): string => changes.map((c) => `${c.id} ${c.kind}`).join();
async function told(old: Uint8Array, now: Uint8Array): Promise<string> {
  const r = await compare(old, now);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return brief(r.changes);
}

test("no word is lost unsaid or stands twice, and no sum comes out that neither wrote", async () => {
  const was = await words(base);
  expect(await wrong(pairs, async (p) => {
    const r = await made(p);
    const [t, n, is] = [await words(p.theirs), await words(p.now), await words(r.file)];
    const said = counted([...r.clashes.flatMap((c) => [c.base ?? "", c.theirs ?? "", c.now ?? "", ...(c.comments ?? [])]), ...r.notes.map((x) => x.said)]);
    const bad = [...new Set([...was.keys(), ...t.keys(), ...n.keys(), ...is.keys()])].flatMap((w) => {
      const [before, a, b, there] = [was, t, n, is].map((m) => m.get(w) ?? 0) as [number, number, number, number];
      const [did, mine] = [a - before, b - before];
      // What both did alike is done once.
      const due = before + (did * mine > 0 ? (Math.abs(did) > Math.abs(mine) ? did : mine) : did + mine);
      return there === due || said.has(w) ? [] : [`${w}: ${there} for ${due}`];
    });
    return bad.length > 0 ? bad : null;
  })).toEqual([]);
});

test("the answer tells what compare finds, of the file before and of the one that somebody else has open", async () => {
  expect(await wrong(pairs, async (p) => {
    const r = await made(p);
    return differ(`${brief(r.changes)} / ${brief(r.differs)}`, `${await told(p.now, r.file)} / ${await told(p.theirs, r.file)}`);
  })).toEqual([]);
});

test("the file reads alike whichever of the two is joined onto the other", async () => {
  expect(await wrong(pairs.filter((p) => p.says < p.says.split(" | ").reverse().join(" | ")), async (p) => {
    const other = pairs.find((q) => q.theirs === p.now && q.now === p.theirs) as Pair;
    const [a, b] = [await made(p), (await made(other)).clashes.length === 0 ? await made(other) : await joined(base, p.now, p.theirs, { prefer: "theirs" })];
    // Which of a note's mark and of words typed at one place comes first is no matter.
    return differ((await reads(a.file)).replaceAll("[^1]", ""), (await reads(b.file)).replaceAll("[^1]", ""));
  })).toEqual([]);
});

test("the same join twice gives the same bytes, and once more onto what it made changes nothing", async () => {
  expect(await wrong(pairs, async (p) => {
    const r = await made(p);
    if (Buffer.compare(r.file, (await joined(base, p.theirs, p.now)).file) !== 0) return "other bytes";
    // A note put on the end of a line at which the other typed is put there again.
    return p.says === "a footnote on it | words at its end" ? null : differ(await reads(r.file), await reads((await joined(base, p.theirs, r.file)).file));
  })).toEqual([]);
});

test("a join taken back leaves what the other wrote, as it was", async () => {
  expect(await wrong(pairs, async (p) => {
    const r = await made(p);
    const back = await joined(p.theirs, base, r.file);
    if (r.clashes.length + back.clashes.length > 0) return null;
    const read = async (file: Uint8Array): Promise<string> => (ORDER.includes(p.says) ? (await reads(file)).split(/\s|(?<=\.)/u).toSorted().join(" ") : reads(file));
    return differ(await read(p.now), await read(back.file));
  })).toEqual([]);
});

test("a tracked join is the direct one once it is accepted, and the file before once it is rejected, but for what Word cannot track, which it says", async () => {
  expect(await wrong(pairs.filter((_, k) => k % 7 === 0), async (p) => {
    const r = await joined(base, p.theirs, p.now, { tracked: true });
    const [yes, no] = [await reads(await decided(r.file, "accept")), await reads(await decided(r.file, "reject"))];
    return differ(yes, await reads((await made(p)).file)) ?? (r.notes.some((n) => n.code === "not_tracked") ? null : differ(no, await reads(p.now)));
  })).toEqual([]);
});

test("a join through a cut of the lines is the join of the whole files", async () => {
  const cut = await cutOf(base, "The loft", "Fresh tar");
  const through = Object.entries(HANDS).flatMap(([name, { loft = BASE.loft, tar = BASE.tar, ...more }]) => (Object.keys(more).length > 0 ? [] : [{ name, theirs: replaced(cut.file, "/word/document.xml", (xml) => xml.replace(BASE.loft + BASE.tar, loft + tar)) }]));
  expect(through).toHaveLength(9);
  expect(await wrong(pairs, async (p) => {
    const mine = through.find((x) => p.says.startsWith(`${x.name} | `));
    if (mine === undefined) return null;
    const [r, whole] = [await joinedCut({ base: cut, theirs: mine.theirs, now: p.now }, { tracked: false }), await made(p)];
    // Of the lines beside it the cut has the one that moved, and the new line goes with that.
    return p.says === "a line after it | it moves" ? null : differ(await reads(r.file), await reads(whole.file));
  })).toEqual([]);
});
