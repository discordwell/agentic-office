// A copied slide's other lines: a save writes a copy as deck.slides duplicate with its changed words, and the copy's
// lines added or deleted cannot name the new slide's units until it exists. Once it does, the copy's file is laid onto
// the new slide's: the duplicate keeps every unit in order, so the original's anchors map one for one onto the new
// slide's, and a second pass of the same save writes what the copy still asks. The original may show a piece's one
// paragraph on a line of its own where the new slide shows its words on the piece's line: that line goes without an
// anchor, which reads as those words. A ⚑ the new slide has and the original's file did not show, a habit of the deck
// that a slide no save changed is not flagged for (uneven.ts), is no line the copy left out.
import { parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { onlyWords } from "./copy.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { flagWords } from "./line-says.ts";

const anchorsOf = (text: string): string[] =>
  [...text.matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "");

/** The original's anchors onto the new slide's; "" for a line the new slide shows on its piece's own. */
type Onto = Map<string, string>;

type Unit = { readonly anchor: string | null };
/** Two lists of units, one for one. */
function eachOnto(was: readonly Unit[], is: readonly Unit[], to: Onto): boolean {
  if (was.length !== is.length) return false;
  was.forEach((w, i) => {
    const n = is[i]?.anchor ?? null;
    if (w.anchor !== null && n !== null) to.set(w.anchor, n);
  });
  return true;
}

const kindOf = (p: PieceNode): string => (p.label.split(" · ")[0] ?? "").replace(/ ".*"$/u, "");

function parasOnto(was: PieceNode, is: PieceNode, to: Onto): boolean {
  if (eachOnto(was.paras, is.paras, to)) return true;
  const [one, words] = [was.paras[0]?.anchor ?? null, was.paras.length === 1 && is.paras.length === 0];
  if (words && is.text !== null && one !== null) to.set(one, "");
  return words ? is.text !== null : was.text !== null && was.paras.length === 0 && is.paras.length === 1;
}

const piecesOnto = (was: readonly PieceNode[], is: readonly PieceNode[], to: Onto): boolean =>
  eachOnto(was, is, to) &&
  was.every((w, i) => {
    const n = is[i];
    return (
      n !== undefined &&
      kindOf(w) === kindOf(n) &&
      parasOnto(w, n, to) &&
      eachOnto(w.rows.flatMap((r) => r.cells), n.rows.flatMap((r) => r.cells), to) &&
      piecesOnto(w.members, n.members, to)
    );
  });

/** The original's anchors onto its copy's, piece by piece; null where the two do not hold the same pieces. */
function docsOnto(was: SlideDoc, is: SlideDoc): Onto | null {
  const to: Onto = new Map();
  const heads = eachOnto([{ anchor: was.head?.anchor ?? null }], [{ anchor: is.head?.anchor ?? null }], to);
  const notes =
    eachOnto(was.notes === null ? [] : [was.notes], is.notes === null ? [] : [is.notes], to) &&
    eachOnto(was.notes?.paras ?? [], is.notes?.paras ?? [], to);
  return heads && notes && piecesOnto(was.pieces, is.pieces, to) ? to : null;
}

export interface CopiedOnto {
  /** Each new slide's file, with the copy's text in the new slide's anchors, where it asks for more. */
  readonly texts: ReadonlyMap<string, string>;
  /** The agent's files those texts are of, whose lines the second pass answers for. */
  readonly answered: ReadonlySet<string>;
  /** The copies that ask more than their words whose slide did not copy unit for unit, by the agent's file. */
  readonly unmapped: readonly string[];
}

export const NO_COPIES: CopiedOnto = { texts: new Map(), answered: new Set(), unmapped: [] };

const FLAG = /^\s*⚑/u;
const lineAnchor = (l: string): string | null => /^\s*\{([a-z0-9]+)\}/u.exec(l)?.[1] ?? null;

/** `onto` with each ⚑ line of the new slide's file `now` that the original did not show (`shown`), under its unit. */
function withNewFlags(onto: string, now: string, shown: ReadonlySet<string>): string {
  const out = onto.split("\n");
  let unit: string | null = null;
  for (const l of now.split("\n")) {
    if (!FLAG.test(l)) {
      unit = lineAnchor(l);
      continue;
    }
    const at = unit === null || shown.has(flagWords(l)) ? -1 : out.findIndex((x) => lineAnchor(x) === unit);
    if (at < 0) continue;
    let after = at + 1;
    while (FLAG.test(out[after] ?? "")) after++;
    out.splice(after, 0, l);
  }
  return out.join("\n");
}

export function copiedOnto(
  mine: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  made: ReadonlyMap<string, string>,
): CopiedOnto {
  const texts = new Map<string, string>();
  const answered = new Set<string>();
  const unmapped: string[] = [];
  for (const [file, anchor] of made) {
    const copy = mine.get(file);
    const of = /^#\s*\{([a-z0-9]+)\}/u.exec(copy ?? "")?.[1];
    const original = base.slides.find((s) => s.anchor === of);
    const fresh = layout.base.slides.find((s) => s.anchor === anchor);
    const now = fresh === undefined ? undefined : layout.files.get(fresh.file)?.text;
    if (copy === undefined || original === undefined || fresh === undefined || now === undefined)
      continue;
    const text = base.files[original.file] ?? "";
    const [was, is] = [anchorsOf(text), anchorsOf(now)];
    const read = (t: string): SlideDoc => parseSlide(t, knownOf(base), base.layouts);
    const to =
      was.length === is.length
        ? new Map(was.map((a, i) => [a, is[i] ?? a] as const))
        : docsOnto(read(text), parseSlide(now, knownOf(layout.base), layout.base.layouts));
    if (to === null) {
      // The copy's other lines cannot be laid onto the new slide's; one that asks only its words has none.
      if (!onlyWords(read(text), read(copy))) unmapped.push(file);
      continue;
    }
    const renamed = (t: string): string =>
      t.replace(/\{([a-z0-9]+)\}( ?)/gu, (m, a: string, space: string) => {
        const b = to.get(a);
        return b === undefined ? m : b === "" ? "" : `{${b}}${space}`;
      });
    const shown = new Set(renamed(text).split("\n").filter((l) => FLAG.test(l)).map(flagWords));
    // Its first line says the original's place; the copy has its own.
    const own = renamed(copy).replace(/^(#\s*\{[a-z0-9]+\} slide )\d+/u, `$1${fresh.number}`);
    const onto = withNewFlags(own, now, shown);
    if (onto === now) continue;
    texts.set(fresh.file, onto);
    answered.add(file);
  }
  return { texts, answered, unmapped };
}

/** What a save's next pass writes: the files it reads alone, the copied slides' among them, and its receipt's head. */
export interface Next {
  readonly files: ReadonlySet<string>;
  readonly slides: ReadonlySet<string>;
  readonly head: string;
}

/** What the next pass writes: the copied slides' other lines, and what the lines of the pieces this one copied ask. */
export function nextOf(onto: CopiedOnto, pieces: ReadonlySet<string>): Next | null {
  const slides = new Set(onto.texts.keys());
  const heads = [
    ...(slides.size === 0 ? [] : ["the copied slides' added and deleted lines"]),
    ...(pieces.size === 0 ? [] : ["what the lines of the pieces it copied ask besides their words"]),
  ];
  if (heads.length === 0) return null;
  return { files: new Set([...slides, ...pieces]), slides, head: `Then ${heads.join(", and ")}:` };
}
