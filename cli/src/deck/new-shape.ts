// A new shape by its name, `rectangle · x … y … w … h …: words`, on a slide that shows none of its kind to copy
// (shape-copy.ts): that preset in the box the line gives. Where the slide shows another shape of words, a decision's
// diamond among a flow's boxes, it has the look of the nearest one. Else its words stand centred in it, in the colours,
// outline and size its line gives, or the deck's own shapes have alike (shape-looks.ts), or on the theme's quiet
// background colour in the colour that reads there. What else the line gives is set once it is made (own-look.ts).
import { newKind, plainOf, type PieceNode } from "@agentic-office/service/ao/deck";
import { presetNamed } from "@agentic-office/service/core/pieces";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { colourOf, WORDS_ON } from "./diff-colours.ts";
import { isMeasured, isWrittenOn, sameKind } from "./facts.ts";
import { noColon } from "./last-words.ts";
import { aNamed, nameOf } from "./kinds.ts";
import { pieceKey } from "./new-piece.ts";
import { ownLook } from "./own-look.ts";
import type { ShapeLooks } from "./shape-looks.ts";
import { TEXT_SIZE } from "./text-size.ts";

/** Where the shape goes: a slide's anchor, or a new slide's token and file (blocks.ts). */
interface ShapeAt {
  readonly file: string;
  readonly slide: string;
  readonly after: string | null;
  /** The pieces on the slide's lines, and those of the deck by their names in the file. */
  readonly pieces: readonly PieceNode[];
  readonly names?: ReadonlyMap<string, string>;
  /** The deck's own looks of its shapes. */
  readonly looks?: ShapeLooks;
}

const textsOf = (p: PieceNode): string[] => [p.text ?? "", ...p.paras.map((x) => x.text)].filter((t) => t !== "");

/** The shape of words nearest above a line, else the first below it, whose look a new one takes; undefined for none. */
function likeFor(c: ShapeAt, p: PieceNode): PieceNode | undefined {
  const all = c.pieces.filter(
    (x) => x.anchor !== null && x.members.length === 0 && textsOf(x).length > 0 && presetNamed(nameOf(x)) !== null,
  );
  return all.findLast((x) => x.line < p.line) ?? all[0];
}

/** Whether a line's name is a shape's, as a slide's lines print one, and no placeholder's of the deck's layouts. */
export const namesShape = (p: PieceNode, layouts: Readonly<Record<string, readonly string[]>>): boolean =>
  presetNamed(nameOf(p)) !== null && !Object.values(layouts).some((ps) => ps.includes(nameOf(p)));

/** What a line of this name starts as a new piece: a shape by its name, else the kind its word says. */
export const kindNamed = (name: string): PieceNode["kind"] => (presetNamed(name) === null ? newKind(name) : "shape");

const COLOURS = /^(?:words|fill) /u;
/** Whether two facts say the same of a shape, so that its line's stands and not the deck's: a fill is a part of its colours. */
const sameLook = (a: string, b: string): boolean => sameKind(a, b) || (COLOURS.test(a) && COLOURS.test(b));

/** The colours a line gives its shape, or the words that name none. */
function coloursOf(facts: readonly string[]): { readonly color?: string; readonly fill?: string } | string {
  const words = facts.map((f) => WORDS_ON.exec(f)).find((m) => m !== null);
  const fill = facts.find((f) => /^fill \S+$/u.test(f))?.slice("fill ".length);
  // What `words X on Y` says after its first word is what a read found behind the words, no fill.
  const [on, ...found] = (words?.[2] ?? "").split(" ");
  const asked = { color: words?.[1], fill: fill ?? (found.length === 0 && on !== "" ? on : undefined) };
  const out: { color?: string; fill?: string } = {};
  for (const key of ["color", "fill"] as const) {
    const sent = asked[key];
    if (sent === undefined) continue;
    const colour = sent === "none" && key === "fill" ? sent : colourOf(sent);
    if (colour === null) return sent;
    out[key] = colour;
  }
  return out;
}

/** The op that makes the shape a line names, and what sets the rest of its look; none, with why, for a line it is not. */
export function newShape(c: ShapeAt, at: At & { readonly line: number }, p: PieceNode, problems: Problem[]): Change[] {
  const name = nameOf(p);
  const no = (why: string): Change[] => {
    problems.push({ at, why });
    return [];
  };
  const b = p.box;
  if (b === null) return no(`a new ${name} gives its box: \`${name} · x 1.00 y 2.00 w 2.50 h 1.00: words\``);
  const bare = p.paras.length === 0 ? noColon(p) : null;
  if (bare !== null) return no(bare);
  const other = p.facts.filter((f) => !isMeasured(f) && !isWrittenOn(f, p));
  if (other.length > 0)
    return no(
      `${other.map(q).join(", ")} is no fact a new ${name} takes: it takes \`text N pt\`, \`centered\`, \`line 1.2\`, \`6 pt after\`, \`words RRGGBB on RRGGBB\` (its words' colour and its fill), \`fill RRGGBB\`, \`outline 1 pt RRGGBB\` and \`link https://…\`; drop the rest`,
    );
  const texts = textsOf(p);
  const key = pieceKey(c.file, p.line);
  const place = { ...c, line: p.line, key };
  const box = { preset: presetNamed(name), x: b.x, y: b.y, w: b.w, h: b.h };
  const words = texts.length === 0 ? "" : `: ${q(texts.join(" / "))}`;
  const like = texts.length === 0 ? undefined : likeFor(c, p);
  if (like !== undefined) {
    const from = like.anchor ?? "";
    const look = ownLook(place, at, null, like, p.facts, problems);
    const op = { targets: [{ anchor: from, expect: c.names?.get(from) ?? "" }], copy: { ...box, text: texts.length === 1 ? texts[0] : texts } };
    const add = change(at, `${aNamed(name)} added in the look of {${from}}${words}`, "deck.place", op, [from], c.slide);
    return look === null ? [] : [{ ...add, makes: key }, ...look];
  }
  const facts = [...p.facts, ...(texts.length === 0 ? [] : (c.looks?.(name) ?? [])).filter((f) => !p.facts.some((x) => sameLook(x, f)))];
  const colours = coloursOf(facts);
  if (typeof colours === "string") return no(`${q(colours)} is no colour: write six hex digits, or a theme colour such as accent1`);
  const pt = facts.map((f) => TEXT_SIZE.exec(f)?.[1]).find((x) => x !== undefined);
  const rest = facts.filter((f) => !WORDS_ON.test(f) && !/^(?:fill|text) /u.test(f));
  const look = ownLook(place, at, null, { ...p, facts: [] }, rest, problems);
  if (look === null) return [];
  const shape = {
    ...box,
    ...(texts.length === 0 ? {} : { text: texts.map(plainOf) }),
    ...colours,
    ...(pt === undefined ? {} : { size: Number(pt) }),
  };
  const add = change(at, `${aNamed(name)} added${words}`, "deck.shapes", { add: c.slide, shapes: [shape] }, [c.slide], c.slide, c.after);
  return [{ ...add, makes: key }, ...look];
}
