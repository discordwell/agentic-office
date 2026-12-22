// What is left of the deck a session was given in the deck it made of it, where that is about something else now
// (another-deck.ts): a slide that is still the old one's, a line that names its people, its dates or its contacts or
// says a sentence or a figure of it, a table's cells, its speaker notes, its pictures and charts, the old description
// under a new picture, and the file's title and author. A person who opens the new deck reads them as this one's. A
// line another file of the session holds is this deck's too, and a line that only names a part (Agenda, Thank you, a
// table's header) serves both.
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
import { dirname, join } from "node:path";
import { readJson, readUndos, writeJson, type Paths } from "@agentic-office/host/state";
import { besideFiles } from "../dates-given.ts";
import { seedOf } from "../look.ts";
import type { StillFault } from "../still-faults.ts";
import { isAnother, marksIn } from "./another-deck.ts";
import { deckSaid, DeckSaidSchema, keyOf, type DeckSaid, type Image } from "./deck-said.ts";
import { readBase, type DeckBase, type SlideBase } from "./folder.ts";

const OLD = "the deck this one was made from";
/** A line of this many words says something of its deck, whatever it names. */
const SENTENCE = 8;
const NOTE = 4;
const CONTACT = /@|https?:|www\.|\+\d[\d ()-]{6,}/u;
const YEAR = /\b(?:19|20)\d\d\b/u;
/** A figure two decks do not share by chance: with a sign of money, a decimal or three digits. */
const FIGURE = /\p{Sc}|\d[.,]\d|\d{3}/u;
const QUOTED = 60;
/** The places a fault names; the rest are counted. */
const NAMED = 4;

const quote = (s: string): string => `"${s.length > QUOTED ? `${s.slice(0, QUOTED - 1).trimEnd()}…` : s}"`;
const listed = (xs: readonly string[]): string => (xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);
const some = (xs: readonly string[]): string => (xs.length <= NAMED ? listed(xs) : `${xs.slice(0, NAMED).join(", ")} and ${xs.length - NAMED} more`);
const slidesSaid = (ns: readonly number[]): string => `slide${ns.length === 1 ? "" : "s"} ${some([...new Set(ns)].map(String))}`;

/** The old deck as the session was first given it, read once and kept in the folder's state. */
function oldOf(p: Paths, seed: { readonly version: string; readonly bytes: Uint8Array }): DeckSaid | null {
  const path = join(p.state, "deck-given.json");
  const kept = readJson(path, DeckSaidSchema);
  if (kept !== null) return kept;
  const said = deckSaid(seed.bytes);
  if (said !== null) writeJson(path, said);
  return said;
}

interface Place {
  readonly slide: SlideBase;
  /** The slide's file and line that holds it: `slides/03-x.md line 5`. */
  readonly at: string;
}

/** Where a slide's file holds the words, by its first line with them, else by its first piece of that kind. */
function placeOf(base: DeckBase, slide: SlideBase, words: string, kind = ""): Place {
  const key = ` ${keyOf(words)} `;
  const lines = (base.files[slide.file] ?? "").split("\n").map((l) => l.replace(/\{[a-z0-9]+\}/gu, " "));
  const held = lines.findIndex((l) => ` ${keyOf(l)} `.includes(key));
  const n = held >= 0 || kind === "" ? held : lines.findIndex((l) => l.trim().startsWith(kind));
  return { slide, at: n < 0 ? slide.file : `${slide.file} line ${n + 1}` };
}

/** What the session's other files say, their words alone, one space apart. */
export interface Given {
  readonly text: string;
}
const holds = (given: Given, words: string): boolean => given.text.includes(` ${keyOf(words)} `);

/** The old deck's lines that say something of it, by their words. */
function tellingIn(old: DeckSaid, now: DeckSaid, given: Given): (line: string) => boolean {
  const lines = new Set(old.slides.flatMap((s) => s.lines.map(keyOf)));
  const own = now.slides.flatMap((s) => s.lines.filter((l) => !lines.has(keyOf(l))));
  const ownMarks = marksIn(own);
  const names = [...marksIn(old.slides.flatMap((s) => s.lines))].filter((m) => /\p{Lu}/u.test(m) && !ownMarks.has(m) && !own.some((l) => l.includes(m)) && !holds(given, m));
  const all = old.slides.flatMap((s) => s.lines).join(" ").match(/\p{L}{3,}/gu) ?? [];
  // A language that writes every noun with a capital marks no name by it.
  const nouns = all.filter((w) => /^\p{Lu}/u.test(w)).length * 3 > all.length;
  return (line) => {
    const key = keyOf(line);
    if (!lines.has(key) || holds(given, line)) return false;
    if (CONTACT.test(line) || YEAR.test(line) || FIGURE.test(line) || key.split(" ").length >= SENTENCE) return true;
    return !nouns && names.some((m) => line.includes(m));
  };
}

/** A slide of fewer lines is named by the one that says something of the old deck: "Questions" over a contact line. */
const WHOLE = 3;

/** The slides that are the old deck's as they were: every line is, and they say something of it. */
const untouched = (old: DeckSaid, now: DeckSaid, telling: (line: string) => boolean): Set<number> => {
  const was = new Set(old.slides.map((s) => s.lines.map(keyOf).join("\n")));
  return new Set(
    now.slides.flatMap((s, i) => (s.lines.length >= WHOLE && s.lines.some(telling) && was.has(s.lines.map(keyOf).join("\n")) ? [i] : [])),
  );
};

type Told = Omit<StillFault, "rank" | "named">;

function wholeSlides(base: DeckBase, now: DeckSaid, whole: ReadonlySet<number>): Told[] {
  if (whole.size === 0) return [];
  const at = [...whole].flatMap((i) => base.slides[i] ?? []);
  const first = now.slides[[...whole][0] ?? 0]?.lines[0] ?? "";
  return [
    {
      key: "old slides",
      at: `${slidesSaid(at.map((s) => s.number))}, ${quote(first)}`,
      seen: `still ${at.length === 1 ? "a slide" : "slides"} of ${OLD}, no word of ${at.length === 1 ? "it" : "them"} changed`,
      fix: `Write this deck's own words in ${some(at.map((s) => s.file))}, or delete ${at.length === 1 ? "the file, which deletes the slide" : "the files, which deletes the slides"}`,
    },
  ];
}

function linesLeft(base: DeckBase, now: DeckSaid, whole: ReadonlySet<number>, telling: (line: string) => boolean): Told[] {
  const found = new Map<string, { line: string; at: Place[] }>();
  now.slides.forEach((s, i) => {
    const slide = base.slides[i];
    if (slide === undefined || whole.has(i)) return;
    const cells = new Set(s.tables.flat());
    for (const line of s.lines) {
      if (cells.has(line) || !telling(line)) continue;
      const f = found.get(keyOf(line)) ?? { line, at: [] };
      f.at.push(placeOf(base, slide, line));
      found.set(keyOf(line), f);
    }
  });
  return [...found].map(([key, { line, at }]) => ({
    key: `old words ${key}`,
    at: `${slidesSaid(at.map((x) => x.slide.number))}, ${quote(line)}`,
    seen: `words of ${OLD}`,
    fix: `Write this deck's own in ${some(at.map((x) => x.at))}, or delete ${at.length === 1 ? "the line" : "the lines"}`,
  }));
}

function tablesLeft(base: DeckBase, now: DeckSaid, whole: ReadonlySet<number>, telling: (line: string) => boolean): Told[] {
  return now.slides.flatMap((s, i) => {
    const slide = base.slides[i];
    if (slide === undefined || whole.has(i)) return [];
    return s.tables.flatMap((cells, k) => {
      const left = cells.filter(telling);
      const [first] = left;
      if (first === undefined) return [];
      return [
        {
          key: `old table ${slide.anchor} ${k}`,
          at: `slide ${slide.number}, the table's ${left.length === 1 ? quote(first) : `${left.length} cells with ${quote(first)} first`}`,
          seen: `${left.length === 1 ? "a cell" : "words and figures"} of ${OLD}`,
          fix: `Write this deck's own from ${placeOf(base, slide, first).at} on, or delete the rows`,
        },
      ];
    });
  });
}

function notesLeft(base: DeckBase, old: DeckSaid, now: DeckSaid, whole: ReadonlySet<number>, given: Given): Told[] {
  const was = new Set(old.slides.flatMap((s) => s.notes.map(keyOf)));
  const at = now.slides.flatMap((s, i) => {
    const slide = base.slides[i];
    const line = s.notes.find((l) => was.has(keyOf(l)) && !holds(given, l) && keyOf(l).split(" ").length >= NOTE);
    return slide === undefined || line === undefined || whole.has(i) ? [] : [{ ...placeOf(base, slide, line), line }];
  });
  const [first] = at;
  if (first === undefined) return [];
  return [
    {
      key: "old notes",
      at: `the speaker notes of ${slidesSaid(at.map((x) => x.slide.number))}, ${quote(first.line)}`,
      seen: `words of ${OLD}`,
      fix: `Write what this deck's speaker says in ${some(at.map((x) => x.at))}, or delete ${at.length === 1 ? "the line" : "the lines"}`,
    },
  ];
}

interface Kept extends Place, Image {}

/** What puts an old picture or chart right, on the lines that hold it. */
const OWN: Readonly<Record<Image["kind"], (lines: string, one: boolean) => string>> = {
  picture: (lines, one) => `Where it is not this deck's too, end ${lines} with \`: photo.png\`, a file beside the deck, or delete the line${one ? "" : "s"}`,
  chart: (lines, one) => `Write this deck's own figures in ${lines}, or delete the line${one ? "" : "s"}`,
};

/** The old deck's pictures and charts on the slides, but one that stood on most of them, a logo or an ornament. */
function imagesLeft(base: DeckBase, old: DeckSaid, now: DeckSaid, whole: ReadonlySet<number>): Told[] {
  const on = new Map<string, number>();
  for (const s of old.slides) for (const h of new Set(s.images.map((x) => x.hash))) on.set(h, (on.get(h) ?? 0) + 1);
  const kept = now.slides.flatMap((s, i): Kept[] => {
    const slide = base.slides[i];
    if (slide === undefined || whole.has(i)) return [];
    return s.images.flatMap((x) => {
      const n = on.get(x.hash) ?? 0;
      return n > 0 && n * 2 <= old.slides.length ? [{ ...x, ...placeOf(base, slide, x.name, x.kind) }] : [];
    });
  });
  return (["picture", "chart"] as const).flatMap((kind) => {
    const all = kept.filter((x) => x.kind === kind);
    if (all.length === 0) return [];
    const one = all.length === 1;
    return [
      {
        key: `old ${kind}s`,
        at: `the ${kind}${one ? "" : "s"} on ${some(all.map((x) => `slide ${x.slide.number}${x.alt === "" ? "" : ` (${quote(x.alt)})`}`))}`,
        seen: `still of ${OLD}`,
        fix: OWN[kind](some(all.map((x) => x.at)), one),
      },
    ];
  });
}

/** The least words of a description that says what a picture shows. */
const WORDY = 2;

/** A new picture under the description the old one had. */
function altsLeft(base: DeckBase, old: DeckSaid, now: DeckSaid): Told[] {
  const was = old.slides.flatMap((s) => s.images);
  const [alts, hashes] = [new Set(was.map((x) => keyOf(x.alt))), new Set(was.map((x) => x.hash))];
  return now.slides.flatMap((s, i) => {
    const slide = base.slides[i];
    if (slide === undefined) return [];
    return s.images.flatMap((x) =>
      hashes.has(x.hash) || keyOf(x.alt).split(" ").length < WORDY || !alts.has(keyOf(x.alt))
        ? []
        : [
            {
              key: `old alt ${slide.anchor} ${x.name}`,
              at: `slide ${slide.number}, the new ${x.kind}'s description ${quote(x.alt)}`,
              seen: `the one the ${x.kind} before it had in ${OLD}`,
              fix: `Write what this one shows on ${placeOf(base, slide, x.alt).at}`,
            },
          ],
    );
  });
}

/** The words of the session's other files, but of one that holds most of the old deck, as the deck this is a copy of. */
function givenBeside(p: Paths, old: DeckSaid, env: NodeJS.ProcessEnv): Given {
  const was = [...new Set(old.slides.flatMap((s) => s.lines.map(keyOf)))];
  const files = besideFiles(p.file, env).map((f) => f.texts.flatMap((t) => t.split("\n").map((l) => keyOf(l.replace(/\{[a-z0-9]+\}/gu, " ")))));
  const others = files.filter((ls) => {
    const held = ` ${ls.join(" ")} `;
    return was.filter((l) => held.includes(` ${l} `)).length * 2 < was.length;
  });
  return { text: ` ${others.flat().join(" ")} ` };
}

const lineIn = (base: DeckBase, start: string): number => (base.files["deck.md"] ?? "").split("\n").findIndex((l) => l.startsWith(start)) + 1;

/** The file's title, which a viewer's window and a search show, and its author where the old slides name that person. */
function propsLeft(base: DeckBase, old: DeckSaid, now: DeckSaid, given: Given): Told[] {
  const { title, author } = now;
  const names = (d: DeckSaid): boolean => d.slides.some((s) => s.lines.some((l) => ` ${keyOf(l)} `.includes(` ${keyOf(author)} `)));
  const [titled, by] = [
    title !== "" && keyOf(title) === keyOf(old.title) && !/^(?:powerpoint )?presentation$/iu.test(title),
    keyOf(author).includes(" ") && author === old.author && names(old) && !names(now) && !holds(given, author),
  ];
  return [
    ...(titled ? [{ key: "old title", at: `the file's title, ${quote(title)}`, seen: `the title of ${OLD}`, fix: `Write this deck's on deck.md line ${lineIn(base, "title:")}` }] : []),
    ...(by
      ? [{ key: "old author", at: `the file's author, ${quote(author)}`, seen: `named on the slides of ${OLD}, and nowhere in this one`, fix: `Write this deck's on deck.md line ${lineIn(base, "author:")}, or nothing after its colon` }]
      : []),
  ];
}

/** What `now`, a deck about something else, still has of `old`. `base` is its folder, for the lines that hold it. */
export function leftBetween(old: DeckSaid, now: DeckSaid, base: DeckBase, given: Given): StillFault[] {
  const telling = tellingIn(old, now, given);
  const whole = untouched(old, now, telling);
  return [
    ...wholeSlides(base, now, whole),
    ...linesLeft(base, now, whole, telling),
    ...tablesLeft(base, now, whole, telling),
    ...notesLeft(base, old, now, whole, given),
    ...imagesLeft(base, old, now, whole),
    ...altsLeft(base, old, now),
    ...propsLeft(base, old, now, given),
  ].map((f) => ({ ...f, rank: 2, named: false }));
}

/** Whether a file beside the deck is the deck it was, of which this one is a copy then. */
function copyBeside(p: Paths, was: Uint8Array): boolean {
  const dir = dirname(p.file);
  return readdirSync(dir).some((name) => {
    const file = join(dir, name);
    if (file === p.file || !/\.p[op]t[xm]$/iu.test(name) || statSync(file).size !== was.length) return false;
    return Buffer.from(was).equals(readFileSync(file));
  });
}

/** Said once, by the save that writes another deck over the only one: how the old one comes back beside the new. */
function writtenOver(p: Paths, was: Uint8Array): string[] {
  const told = join(p.state, "written-over.json");
  if (existsSync(told) || copyBeside(p, was)) return [];
  writeJson(told, true);
  const saves = readUndos(p).length;
  return [
    `${p.name} is about something else now, and no file beside it is the deck it was. If that deck is to stay: cp "${p.name}" "<new name>.pptx", then ao undo "${p.name}"${saves > 1 ? `, ${saves} times` : ""}, and go on in the new file.`,
  ];
}

/** What a save leaves of the deck this one was made from: for the hand-over (still-faults.ts), and for its receipt. */
export function leftOfOld(p: Paths, env: NodeJS.ProcessEnv): { readonly faults: readonly StillFault[]; readonly lines: readonly string[] } {
  const none = { faults: [], lines: [] };
  const [seed, base] = [seedOf(p), readBase(p)];
  if (seed === null || base === null) return none;
  const bytes = new Uint8Array(readFileSync(p.file));
  if (Buffer.from(seed.bytes).equals(bytes)) return none;
  const old = oldOf(p, seed);
  const now = old === null || old.slides.length === 0 ? null : deckSaid(bytes);
  if (old === null || now === null || !isAnother(old, now)) return none;
  return { faults: leftBetween(old, now, base, givenBeside(p, old, env)), lines: writtenOver(p, seed.bytes) };
}
