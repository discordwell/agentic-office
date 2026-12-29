// What a deck's slides show wrong, for a file whatever wrote it: words, a table, a box or a picture past their place, over
// each other or off the slide. It is the measure that a call's `change` tells its notes by; here each box is named by its
// words, as a deck that a script wrote has no lines.
import { differenceOf } from "@agentic-office/calls/deck-pairs/compare";
import { sideIn, type Side } from "@agentic-office/calls/deck-pairs/places";
import { newlyStanding, standingIn, type Standing } from "@agentic-office/calls/deck/fits";
import { wordsRead } from "@agentic-office/calls/deck/lines";
import { openedDeck } from "@agentic-office/calls/deck/open";
import type { Misfit } from "@agentic-office/deck/fits";
import { cut } from "@agentic-office/service/ao/check";
import type { Fault } from "@agentic-office/service/ao/found";

const inch = (emu: number): string => (emu / 914_400).toFixed(2);

/** The boxes of slide `n` by their lines, each as a person names it: `the text box "Team"`, a picture by its place. */
function namesOn(side: Side, n: number): (line: string) => string {
  const lines = side.lines(n);
  const wordsOf = (line: string): string => {
    const own = lines.filter((l) => l.line === line || (l.under === line && (l.kind === "paragraph" || l.kind === "row")));
    return own.map((l) => (l.kind === "box" ? (/: (.+)$/u.exec(l.text)?.[1] ?? "") : l.text.slice(l.mark.length))).find((t) => /[\p{L}\p{N}]/u.test(t)) ?? "";
  };
  return (line) => {
    const box = lines.find((l) => l.line === line);
    const [kind, words] = [box?.text.split(/ · |: |:$/u)[0] ?? "box", wordsOf(line)];
    const [x = 0, y = 0] = box?.box ?? [];
    const read = wordsRead(words).replaceAll("\v", " ").replace(/^\| | \|$/gu, "").trim();
    return `the ${kind} ${read === "" ? `at x ${(x / 72).toFixed(2)}, y ${(y / 72).toFixed(2)} in` : `"${cut(read)}"`}`;
  };
}

/** What gives words that run over their place room, by what ao's own line on them names; the size and what moves along are measured. */
function roomFor({ said, needs, by, across }: Extract<Misfit, { kind: "over" }>): string {
  if (across) return `Let its words break into lines, or make it ${inch(by)} in wider`;
  const widths = /`widths ([^`]+)`/u.exec(said)?.[1];
  const size = /`(?:· )?text ([\d.]+ pt)`/u.exec(said)?.[1];
  const last = /move (its last [^:,;]*? to another slide)/u.exec(said)?.[1];
  const ways = [
    ...(widths === undefined ? [] : [`set its columns to ${widths}`]),
    ...(size === undefined ? [] : [`set its text at ${size}`]),
    ...(last === undefined ? [] : [`move ${last}`]),
    ...(widths === undefined && size === undefined && last === undefined ? [`make it ${inch(needs)} in high`, "shorten its words"] : []),
  ];
  const [first = "", ...rest] = ways;
  return `${first.charAt(0).toUpperCase()}${[first.slice(1), ...rest].join(", or ")}`;
}

function fixOf(m: Misfit): string {
  if (m.kind === "over") return roomFor(m);
  if (m.kind === "covers") return "Move one of them clear of the other, or make it smaller";
  return m.wholly ? "Move it onto the slide, or take it out" : `Move it in from the ${m.side} edge by ${inch(m.by)} in, or make it smaller`;
}

/** What ao's own line on it shows, without the way to mend it there. */
const seenOf = (m: Misfit): string => m.said.split(/: (?:add|write|set|move|give|delete|no text size|a )|; a smaller/u)[0]?.replace(/\.$/u, "") ?? "";

function faultsOf(side: Side, all: readonly Standing[]): Fault[] {
  return [...Map.groupBy(all, (s) => s.slide)].flatMap(([n, on]) => {
    const named = namesOn(side, n);
    // What a box's own overrun covers goes with it.
    const over = new Set(on.flatMap(({ misfit: m }) => (m.kind === "over" ? [m.anchor] : [])));
    return on.filter(({ misfit: m }) => m.kind !== "covers" || !(over.has(m.anchor) || over.has(m.other))).map(({ misfit: m }): Fault => {
      const seen = seenOf(m).replace(/(?<=\bin front of )[^{]*(?=\{)/u, "").replace(/\{([0-9a-z]+)\}/gu, (_, line: string) => named(line));
      return { at: `slide ${n + 1}, ${named(m.anchor)}`, seen, fix: fixOf(m), sign: `${m.kind} ${m.anchor}`, place: `${m.kind} ${m.anchor}` };
    });
  });
}

/** `was`: the deck as it was, whose own are left out; null for none. A string is why ao does not read the deck. */
export function deckFaults(bytes: Uint8Array, was: Uint8Array | null): Fault[] | string {
  const [now, had] = [openedDeck(bytes), was === null ? null : openedDeck(was)];
  if (!now.ok) return now.refused.said;
  const side = sideIn(now.file);
  return faultsOf(side, had?.ok === true ? newlyStanding(differenceOf(sideIn(had.file), side)) : standingIn(side));
}
