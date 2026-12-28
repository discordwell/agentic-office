// The links the agent's lines write on a slide's words. An address a program can open stays, and a target the folder
// shows on a line, a slide's among them; any other is taken back to the link its words had, or to none, and named with
// what to write, and the line's other edits go on. A line with no other edit stays as typed, for the save to refuse.
// The words of a composed piece and of a chart take none, and stand without it. `<u>` round a link is the look a slide
// draws every link in, so it sets nothing.
import { isAddress, linksIn, matchText, type LinkAt } from "@agentic-office/contracts/marks";
import { allPieces, parseSlide } from "@agentic-office/service/ao/deck";
import { beforeAfter, q, type Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

const ALT = /^\s*alt(?: title)?:/u;
const UNDERLINED = /<u>(\[(?:\\.|[^\]\\])*\]\([^()\s]*\))<\/u>/gu;

/** A slide as a link names it by its place in the deck: `slide 3`, `#3`, `#slide-3`. */
const PLACE = /^(?:#|#?slide[ _-]?)(\d+)$/iu;
/** The same on a piece's line, ` · link slide 3`, or on a line of its own under it. */
const PIECE_PLACE = /((?: · |^\s+)link:? )(?:#|#?slide[ _-]?)(\d+)(?= · |: |\s*$)/giu;

const wordsOf = (line: string, l: LinkAt): string => line.slice(l.from + 1, l.close);

/** A line with each of its links as `put` gives it. */
function withLinks(line: string, links: readonly LinkAt[], put: (l: LinkAt) => string): string {
  let out = "";
  let at = 0;
  for (const l of links) {
    out += line.slice(at, l.from) + put(l);
    at = l.to;
  }
  return out + line.slice(at);
}

const noAddress = (target: string, slides: number): string =>
  PLACE.test(target)
    ? `"${target}" is no slide of this deck, which has ${slides}`
    : `"${target}" is no whole address. Write one such as https://… or mailto:…, or a slide by its place, [the words](slide 3)`;

/** A line whose links to a slide by its place name the slide's part, as the folder shows a link to one. */
function placed(base: DeckBase, line: string): string {
  const partAt = (n: string | undefined): string => base.slides.find((s) => s.number === Number(n))?.part ?? "";
  const worded = withLinks(line, linksIn(line), (l) => {
    const part = partAt(PLACE.exec(l.target.trim())?.[1]);
    return part === "" ? line.slice(l.from, l.to) : `[${wordsOf(line, l)}](${part})`;
  });
  return worded.replace(PIECE_PLACE, (typed, open: string, n: string) => (partAt(n) === "" ? typed : open + partAt(n)));
}

const IN_CARD =
  "a new piece's words are written without links: write it on the piece's own line in the next save";
const IN_CHART = "a chart's words take no link: write it on words of the slide";

/** The lines of a slide's file whose words take no link as this save writes them, each with why. */
function linkless(base: DeckBase, text: string): ReadonlyMap<number, string> {
  const pieces = allPieces(parseSlide(text, knownOf(base), base.layouts).pieces);
  return new Map([
    ...pieces.flatMap((p) =>
      p.items.flatMap((i) => i.fields.map((f) => [f.line, IN_CARD] as const)),
    ),
    ...pieces.flatMap((p) =>
      [
        p.chart?.title,
        p.chart?.categories,
        ...(p.chart?.axes ?? []),
        ...(p.chart?.labels ?? []),
      ].flatMap((x) => (x == null ? [] : [[x.line, IN_CHART] as const])),
    ),
  ]);
}

export interface LinksRead {
  readonly files: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
}

/** The agent's slide files with the links a save writes, and what is said of the others. */
export function linksRead(base: DeckBase, files: ReadonlyMap<string, string>): LinksRead {
  const were = Object.entries(base.files).flatMap(([f, text]) =>
    f.startsWith("slides/") ? text.split("\n") : [],
  );
  const stood = new Set(were);
  const shown = new Set(
    were.flatMap((l) => (l.includes("](") ? linksIn(l).map((x) => x.target) : [])),
  );
  const parts = new Set(base.slides.map((s) => s.part));
  const noted: Noted[] = [];
  const settled = (typed: string, at: Noted["at"], none: string | undefined): string => {
    const was = were.find((l) => l.includes(/\{[a-z0-9]+\}/u.exec(typed)?.[0] ?? "\n"));
    const line = was?.includes("<u>[") === true ? typed : typed.replace(UNDERLINED, "$1");
    const now = linksIn(line);
    const why = (l: LinkAt): string | null =>
      none ?? (isAddress(l.target) || shown.has(l.target) || parts.has(l.target) ? null : noAddress(l.target, base.slides.length));
    if (now.every((l) => why(l) === null)) return line;
    const had = was === undefined ? [] : linksIn(was);
    const old = (l: LinkAt): LinkAt | undefined =>
      had.length === now.length
        ? had[now.indexOf(l)]
        : had.find((h) => wordsOf(was ?? "", h) === wordsOf(line, l));
    const out = withLinks(line, now, (l) => {
      const to = why(l) === null ? l.target : old(l)?.target;
      return to === undefined ? wordsOf(line, l) : `[${wordsOf(line, l)}](${to})`;
    });
    if (out.trimEnd() === was?.trimEnd()) return line;
    for (const l of now) {
      const said = why(l);
      if (said !== null)
        noted.push({ at, note: `the link on ${q(wordsOf(line, l))}: ${said}`, left: "link" });
    }
    return out;
  };
  const read = [...files].map(([file, typed]): [string, string] => {
    if (!file.startsWith("slides/") || !/\]\(|\blink:? /u.test(typed)) return [file, typed];
    const text = typed.split("\n").map((l) => (stood.has(l) ? l : placed(base, l))).join("\n");
    const none = linkless(base, text);
    const lines = text
      .split("\n")
      .map((l, i) =>
        !l.includes("](") || stood.has(l) || ALT.test(l)
          ? l
          : settled(l, { file, line: i + 1 }, none.get(i + 1)),
      );
    return [file, lines.join("\n")];
  });
  return { files: new Map(read), noted };
}

/** What a receipt says of a line's words changed: the links alone where only they did, else both sides. */
export function wordsChanged(before: string, after: string): string {
  const [was, now] = [linksIn(before), linksIn(after)];
  const bare = (s: string, links: readonly LinkAt[]): string =>
    withLinks(s, links, (l) => wordsOf(s, l));
  if (was.length + now.length === 0 || bare(before, was) !== bare(after, now))
    return beforeAfter(before, after);
  // Where each link's words start in the line without links, by which the two lines' links are told apart.
  const starts = (s: string, links: readonly LinkAt[]): Map<number, LinkAt> =>
    new Map(links.map((l, i) => [bare(s.slice(0, l.from), links.slice(0, i)).length, l] as const));
  const [had, has] = [starts(before, was), starts(after, now)];
  const lines = [
    ...[...has].flatMap(([at, l]) => {
      const old = had.get(at);
      const words = q(matchText(wordsOf(after, l)));
      if (
        old !== undefined &&
        old.target === l.target &&
        wordsOf(before, old) === wordsOf(after, l)
      )
        return [];
      return old === undefined
        ? [`a link on ${words}: ${l.target}`]
        : [`the link on ${words}: ${old.target} → ${l.target}`];
    }),
    ...[...had].flatMap(([at, l]) =>
      has.has(at)
        ? []
        : [`the link on ${q(matchText(wordsOf(before, l)))}, to ${l.target}, taken off`],
    ),
  ];
  return lines.length === 0 ? beforeAfter(before, after) : lines.join("; ");
}
