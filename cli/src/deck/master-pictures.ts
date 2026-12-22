// The part of master.md that names the pictures the layouts draw on their slides, a line a picture however many layouts
// draw it. A save puts the image a line ends with in the picture's place on every one of them, writes its alt text, and
// takes the picture off where its line is deleted.
import { plainOf, oneLine, type InchBox } from "@agentic-office/service/ao/deck";
import { drawnPictures } from "@agentic-office/service/core/pieces";
import type { DeckModel } from "@agentic-office/service/core/pml";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { inches } from "./master-room.ts";
import { layoutsSaid, MASTER_MD } from "./master-words.ts";
import { boxSaid } from "./say-inches.ts";

/** A picture, the anchor of its line, what it is and the layouts that draw it. */
export interface PictureLine {
  readonly anchor: string;
  /** `picture "Logo"`. */
  readonly said: string;
  readonly alt: string;
  /** `the layouts "Cover" and "Divider"`. */
  readonly on: string;
  readonly box: InchBox;
  /** The slides that show it, by number. */
  readonly slides: readonly number[];
}

const HEAD =
  "## Pictures the layouts draw on their slides (a line ending in `: logo.png`, a file beside the deck, puts it in the picture's place; one deleted takes the picture off)";
const LINE = /^\{([a-z0-9]+)\} (?:picture|group) "[^\n]*?" on the layouts? [^\n]*? h -?\d+(?:\.\d+)?(?:: *([^\n]*))?$/u;
const ALT = /^\s+alt:\s*(.*)$/u;

export const picturesOf = (deck: DeckModel): PictureLine[] =>
  drawnPictures(deck).flatMap((d) => {
    const [first] = d.at;
    if (first === undefined) return [];
    const on = new Set<string>(d.at.map((x) => x.part));
    return [
      {
        anchor: d.anchor,
        said: `${first.piece.kind === "group" ? "group" : "picture"} ${q(oneLine(d.name))}`,
        alt: d.alt,
        on: layoutsSaid([...new Set(d.at.map((x) => x.layout))]),
        box: inches(first.piece.box),
        slides: deck.slides.flatMap((s, i) => (on.has(s.layout) ? [i + 1] : [])),
      },
    ];
  });

export const pictureText = (all: readonly PictureLine[]): string[] =>
  all.length === 0 ? [] : ["", HEAD, ...all.flatMap((p) => [`{${p.anchor}} ${p.said} on ${p.on} · ${boxSaid(p.box)}`, `  alt: ${oneLine(p.alt)}`])];

interface Row {
  readonly line: number;
  readonly image: string;
  readonly alt: string;
}
interface Taken {
  /** The file with these lines blank, so every other keeps its number. */
  readonly rest: string;
  readonly headed: boolean;
  readonly lines: ReadonlyMap<string, Row>;
}

export function picturesTaken(text: string): Taken {
  const lines = new Map<string, Row>();
  let headed = false;
  let last: string | null = null;
  const rest = text.split("\n").map((l, i) => {
    const head = /^## pictures the layouts draw/iu.test(l);
    headed ||= head;
    const m = LINE.exec(l);
    const alt = last === null ? null : ALT.exec(l);
    if (last !== null && alt !== null) lines.set(last, { ...(lines.get(last) as Row), alt: plainOf((alt[1] ?? "").trim()) });
    last = m === null ? null : (m[1] ?? "");
    if (m !== null) lines.set(m[1] ?? "", { line: i + 1, image: (m[2] ?? "").trim(), alt: "" });
    return head || m !== null || alt !== null ? "" : l;
  });
  return { rest: rest.join("\n"), headed, lines };
}

const op = (at: At, what: string, anchor: string, more: Readonly<Record<string, string>>): Change =>
  change(at, what, "deck.picture", { masters: { drawn: anchor, ...more } }, [anchor], null);

export function pictureChanges(was: Taken, now: Taken, problems: Problem[]): Change[] {
  for (const [a, { line }] of now.lines)
    if (!was.lines.has(a)) problems.push({ at: { file: MASTER_MD, line }, why: `{${a}} is no picture a layout draws: a save changes the ones on the lines ao wrote there` });
  return [...was.lines].flatMap(([a, old]) => {
    const row = now.lines.get(a);
    if (row === undefined) return now.headed ? [op({ file: MASTER_MD, line: null }, `{${a}} taken off the layouts that draw it`, a, {})] : [];
    const at = { file: MASTER_MD, line: row.line };
    const alt = row.alt === old.alt ? {} : { alt: row.alt };
    if (row.image !== "") return [op(at, `{${a}} picture: ${row.image} in its place`, a, { image: row.image, ...alt })];
    return row.alt === old.alt ? [] : [op(at, `{${a}} alt: ${q(row.alt)}`, a, alt)];
  });
}
