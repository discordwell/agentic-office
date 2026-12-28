// A piece's line typed again without its anchor. Where the slide's file no longer holds a piece's anchor, nor does any
// other file of the folder, a line under the same head or group that names a piece of its kind with every look its line
// showed, at its box or with its words, is that piece's own line, and is read under its anchor: the piece is changed
// where it is and keeps what no line shows, where it would be deleted and the line made anew or refused. So is a
// paragraph's line that holds the words of one that is gone from the same piece, and, in a piece typed again with as
// many paragraphs, the one at its place. A line that leaves out a look its piece's showed is a new piece's, as is a
// table's or a chart's of other rows or kind. A picture, a chart or a table whose line names the only one like it on its
// slide is told by that, at another box and with other words too. An arrow's line typed again names the pieces it joins
// by their anchors, a table's look the cell it is of, or has lost those too, and is then given them back.
import { matchText } from "@agentic-office/contracts/marks";
import { parseSlide, type InchBox, type ParaNode, type PieceNode, type SlideSize } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { COMES } from "./comes.ts";
import { isMeasured } from "./facts.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { cardsOf } from "./group-cards.ts";
import { ownFiles } from "./repeats.ts";

const plain = (t: string): string => matchText(t).trim();

/** A piece as its lines name it: one of the folder's, or what a new line and those under it ask for. */
interface Lines {
  readonly anchor: string | null;
  readonly line: number;
  readonly name: string;
  /** Whether its line names a picture, a chart or a table, whether or not a placeholder holds it. */
  readonly named: boolean;
  readonly box: InchBox | null;
  readonly facts: readonly string[];
  readonly words: string;
  readonly paras: readonly ParaNode[];
  readonly members: readonly Lines[];
}

const nameIn = (label: string): string => label.split(" · ")[0] ?? "";
const isNamed = (label: string): boolean => /(?:^| · )(?:picture "|chart\b|table \d)/u.test(label);
const joined = (texts: readonly string[]): string => texts.map(plain).join("\n");

/** An arrow's name or a look without the anchors it holds, as a line typed again without any has it. */
const endless = (said: string): string => said.replace(/\{\w+\}/gu, "").replace(/\s+/gu, " ").trim();

/** Whether a line says what `was` did, an arrow's name or a look, with the anchors in it or without them. */
const sameSaid = (was: string, now: string): boolean =>
  was === now || (was.includes("{") && !now.includes("{") && endless(was) === endless(now));

const isGroup = (name: string): boolean => name.startsWith("group");

/** The new lines among a group's members, which are read as words of the group (group-cards.ts); a group's in it too. */
const newMembers = (group: PieceNode, size: SlideSize | null): Lines[] =>
  cardsOf(group, size).map(({ line, lines, head, texts }) => {
    const name = nameIn(head.label);
    const under = group.paras.filter((x) => x.line !== line && lines.includes(x.line));
    const own = { anchor: null, line, name, named: isNamed(head.label), box: head.box, facts: head.facts };
    return isGroup(name)
      ? { ...own, words: "", paras: [], members: newMembers({ ...group, members: [], paras: under }, size) }
      : { ...own, words: joined(texts), paras: under, members: [] };
  });

function linesOf(p: PieceNode, size: SlideSize | null): Lines {
  const own = [...(p.text === null ? [] : [p.text]), ...p.paras.map((x) => x.text)];
  const name = nameIn(p.label);
  const cards = isGroup(name) ? newMembers(p, size) : [];
  const members = [...p.members.map((m) => linesOf(m, size)), ...cards];
  return {
    ...{ anchor: p.anchor, line: p.line, name, named: isNamed(p.label), box: p.box, facts: p.facts, members },
    words: joined([...own, ...p.rows.flatMap((r) => r.cells.map((c) => c.text))]),
    paras: cards.length > 0 ? [] : p.paras,
  };
}

const placed = (a: InchBox | null, b: InchBox | null): boolean =>
  a !== null && b !== null && a.x === b.x && a.y === b.y && a.w === b.w && a.h === b.h;

/**
 * Whether line `now` names a piece of `was`'s kind with every look its line showed. A slide's number, date and footer
 * are told by their lines where the slide's layout and deck.md say what comes on it (placeholders.ts).
 */
const looksAs = (was: Lines, now: Lines): boolean =>
  sameSaid(was.name, now.name) &&
  !COMES.has(now.name) &&
  was.facts.every((f) => isMeasured(f) || now.facts.some((g) => sameSaid(f, g)));

/** What line `now` says as `was` did but for the anchors in it, beside how the folder showed it. */
const lost = (was: Lines, now: Lines): Shown[] =>
  [[was.name, [now.name]] as const, ...was.facts.map((f) => [f, now.facts] as const)].flatMap(([shown, said]) => {
    const typed = isMeasured(shown) || said.includes(shown) ? undefined : said.find((x) => sameSaid(shown, x));
    return typed === undefined ? [] : [{ typed, shown }];
  });

/** Whether both name the only picture, chart or table of its kind among the pieces they stand with. */
const alone = (was: readonly Lines[], now: readonly Lines[]) => (a: Lines, b: Lines): boolean =>
  a.named && b.named && b.box !== null && [was, now].every((ps) => ps.filter((p) => p.name === a.name).length === 1);

/** What tells one piece by its line, the surest first. */
const SAME: readonly ((was: Lines, now: Lines) => boolean)[] = [
  (a, b) => placed(a.box, b.box) && a.words === b.words,
  (a, b) => placed(a.box, b.box),
  (a, b) => b.box !== null && a.words !== "" && a.words === b.words,
];

/** Each new one of `now` that stands for one of `gone`, by the first of `tests` that tells it, one for one in order. */
function pairs<T, U>(gone: readonly T[], now: readonly U[], tests: readonly ((a: T, b: U) => boolean)[]): [T, U][] {
  const [free, open] = [new Set(gone), new Set(now)];
  return tests.flatMap((is) =>
    now.flatMap((b): [T, U][] => {
      const a = open.has(b) ? [...free].find((x) => is(x, b)) : undefined;
      if (a === undefined) return [];
      free.delete(a);
      open.delete(b);
      return [[a, b]];
    }),
  );
}

/** The anchor of each line, by its number, that is a line of the base typed again. */
type Named = Map<number, string>;

/** What a line typed again says without the anchors in it, and how the folder showed it. */
interface Shown {
  readonly typed: string;
  readonly shown: string;
}

interface Side {
  /** Whether no line of the folder holds an anchor any more. */
  readonly gone: (anchor: string | null) => boolean;
  readonly named: Named;
  /** What a line typed again says without the anchors in it, by its number: an arrow's name, a look of one cell. */
  readonly ends: Map<number, readonly Shown[]>;
}

function paragraphs(s: Side, was: readonly ParaNode[], now: readonly ParaNode[], whole: boolean): void {
  const [old, fresh] = [was.filter((x) => s.gone(x.anchor)), now.filter((x) => x.anchor === null)];
  const found = pairs(old, fresh, [(a, b) => plain(a.text) !== "" && plain(a.text) === plain(b.text)]);
  if (whole && old.length === was.length && fresh.length === now.length && old.length === fresh.length) {
    const [a, b] = [old.filter((x) => !found.some((f) => f[0] === x)), fresh.filter((x) => !found.some((f) => f[1] === x))];
    found.push(...a.flatMap((x, i) => (b[i] === undefined ? [] : [[x, b[i]] as [ParaNode, ParaNode]])));
  }
  for (const [a, b] of found) s.named.set(b.line, a.anchor ?? "");
}

function pieces(s: Side, was: readonly Lines[], now: readonly Lines[]): void {
  const again = pairs(
    was.filter((p) => s.gone(p.anchor)),
    now.filter((p) => p.anchor === null),
    [...SAME, alone(was, now)].map((is) => (a: Lines, b: Lines) => looksAs(a, b) && is(a, b)),
  );
  for (const [a, b] of again) {
    s.named.set(b.line, a.anchor ?? "");
    s.ends.set(b.line, lost(a, b));
  }
  const stay = now.flatMap((b): [Lines, Lines][] => {
    const a = b.anchor === null ? undefined : was.find((p) => p.anchor === b.anchor);
    return a === undefined ? [] : [[a, b]];
  });
  for (const [list, whole] of [[again, true], [stay, false]] as const)
    for (const [a, b] of list) {
      paragraphs(s, a.paras, b.paras, whole);
      pieces(s, a.members, b.members);
    }
}

const listed = (xs: readonly string[]): string =>
  xs.length > 6 ? `${xs.slice(0, 5).join(", ")} and ${xs.length - 5} more` : xs.join(", ").replace(/, ([^,]+)$/u, " and $1");

/** The agent's files with each line typed again under the anchor of the line it stands for. */
export function typedAgain(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlySet<string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const held = new Set([...files.values()].flatMap((t) => [...t.matchAll(/\{([a-z0-9]{6})\}/gu)].map((m) => m[1])));
  const known = knownOf(base);
  const gone = (a: string | null): boolean => a !== null && !held.has(a);
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, now] of ownFiles(base, files, refused)) {
    const s = base.slides.find((x) => x.anchor === now.head?.anchor);
    const text = files.get(file) ?? "";
    if (s === undefined || text === base.files[s.file]) continue;
    const was = parseSlide(base.files[s.file] ?? "", known, base.layouts);
    const side: Side = { gone, named: new Map(), ends: new Map() };
    const { named, ends } = side;
    const all = (ps: readonly PieceNode[]): Lines[] => ps.map((p) => linesOf(p, known.size ?? null));
    pieces(side, all(was.pieces), all(now.pieces));
    paragraphs(side, was.notes?.paras ?? [], now.notes?.paras ?? [], false);
    const [first] = [...named.keys()].sort((a, b) => a - b);
    if (first === undefined) continue;
    const lines = text.split("\n").map((l, i) => {
      const a = named.get(i + 1);
      const led = (ends.get(i + 1) ?? []).reduce((x, e) => x.replace(e.typed, () => e.shown), l);
      return a === undefined ? l : led.replace(/^\s*/u, (indent) => `${indent}{${a}} `);
    });
    out.set(file, lines.join("\n"));
    const of = listed([...named].sort((a, b) => a[0] - b[0]).map(([, a]) => `{${a}}`));
    noted.push({
      at: { file, line: first },
      note:
        named.size === 1
          ? `typed again without its anchor, this line is read as the one it stands for, ${of}, which keeps its look`
          : `${named.size} lines from here on, typed again without their anchors, are read as the ones they stand for, ${of}, which keep their looks`,
    });
  }
  return { files: out, noted };
}
