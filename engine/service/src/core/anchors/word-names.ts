// What names each block of a Word document (named.ts): the id Word gives a paragraph or a row (w14:paraId) or a content
// control, a table's and a cell's that of the first in it, which a file of another program has not; and the block's
// words, with those before it where they are few, a cell's with its row's first words and its column. A paragraph is
// named alike as a heading or a list item, and a story by its kind, since programs number its part anew.
import type { OpenDocument } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorEntry, AnchorMap, BlockPath } from "@agentic-office/types";
import { keptInTurn, keptSteps, keptWith } from "../kept.ts";
import type { DocView, StoryView, ViewBlock, ViewSource } from "../projection/model.ts";
import { viewSteps } from "../projection/view.ts";
import { attr, child, wVal, type Named, type WBlock, type WCell, type WRow } from "../wml/index.ts";
import { entriesAt } from "./bind.ts";
import { anchorsNamed, namedByWords, NamedMap, placedBy, StoredNames, type UnitName } from "./named.ts";

/** Ids below this are counted up from 1, as Google Docs writes them: places that move, and no paragraph's own. */
const COUNTED = 0x10000;

function idAt(n: Named, at: number): string {
  const id = attr(n, at, "w14", "paraId") ?? "";
  return Number.parseInt(id, 16) >= COUNTED ? id.toUpperCase() : "";
}

function idIn(n: Named, blocks: readonly WBlock[]): string {
  const [b] = blocks;
  if (b === undefined) return "";
  if (b.k === "p") return idAt(n, b.at);
  return b.k === "sdt" ? idIn(n, b.blocks) : idOfRow(n, b.rows[0]);
}
const idOfCell = (n: Named, c: WCell | undefined): string => (c === undefined ? "" : idIn(n, c.blocks));
const idOfRow = (n: Named, r: WRow | undefined): string =>
  r === undefined ? "" : idAt(n, r.at) || idOfCell(n, r.cells[0]);

/** The block's own id in its file, or "". */
function ownId(n: Named, s: ViewSource): string {
  switch (s.k) {
    case "p":
    case "object":
    case "sect":
      return idAt(n, s.para.at);
    case "tbl":
      return idOfRow(n, s.table.rows[0]);
    case "row":
      return s.cell === undefined ? idOfRow(n, s.row) : idOfCell(n, s.cell);
    case "sdt": {
      const pr = child(n, s.sdt.at, "w:sdtPr");
      const id = pr < 0 ? -1 : child(n, pr, "w:id");
      return (id < 0 ? "" : (wVal(n, id) ?? "")) || idIn(n, s.sdt.blocks);
    }
  }
}

function ownWords(b: ViewBlock): string {
  if (b.body.k === "text") return b.body.text;
  return b.body.k === "opaque" ? [b.body.description, ...(b.body.words ?? [])].join(" ") : "";
}

const keyOf = (path: BlockPath): string => path.join(".");

/** The words under each table, row and cell among these blocks, by its path. */
function wordsWithin(blocks: readonly ViewBlock[]): Map<string, string> {
  const out = new Map<string, string>();
  for (const b of blocks) {
    if (b.path.length < 2) continue;
    const words = ownWords(b);
    if (words === "") continue;
    for (let k = b.path.length - 1; k > 0; k--) {
      const key = keyOf(b.path.slice(0, k));
      const had = out.get(key);
      out.set(key, had === undefined ? words : `${had} | ${words}`);
    }
  }
  return out;
}

/** What stands before a block: the words last read in the nearest container round it that has any. */
class Before {
  readonly #by = new Map<string, string>();
  /** `words`: those last read in the story itself, "" for none. */
  constructor(words: string) {
    if (words !== "") this.#by.set("", words);
  }
  get last(): string {
    return this.#by.get("") ?? "";
  }
  of(path: BlockPath): string {
    for (let k = path.length - 1; k >= 0; k--) {
      const words = this.#by.get(keyOf(path.slice(0, k)));
      if (words !== undefined) return words;
    }
    return "";
  }
  /** `words` read at `path`, before what follows it in its container and what is in it. */
  read(path: BlockPath, words: string): void {
    if (words === "") return;
    this.#by.set(keyOf(path.slice(0, -1)), words);
    this.#by.set(keyOf(path), words);
  }
}

const KIND: Readonly<Record<ViewSource["k"], string>> = {
  p: "p",
  tbl: "table",
  row: "row",
  sdt: "control",
  object: "object",
  sect: "section",
};

const unitOf = keptWith<UnitName>();
const unitsBy = keptInTurn<readonly UnitName[], string>();

/** The names of a story's blocks, by runs that each hold their tables whole: of what is before one, its last words tell. */
function storyNames(story: StoryView, n: Named): Iterable<readonly UnitName[]> {
  const part = story.scope.replace(/\d+$/u, "");
  return unitsBy(story.blocks, [part], "", (from, to, words) => {
    const before = new Before(words);
    return { made: unitsIn(part, story.blocks.slice(from, to), n, before), left: before.last };
  });
}

function unitsIn(part: string, blocks: readonly ViewBlock[], n: Named, before: Before): UnitName[] {
  const within = wordsWithin(blocks);
  const labels = new Map<string, string>();
  return blocks.map((b): UnitName => {
    const cell = b.body.k === "cell";
    const kind = `${part} ${cell ? "cell" : KIND[b.source.k]}`;
    const words = ownWords(b) || (within.get(keyOf(b.path)) ?? "");
    // Objects of one paragraph share its id, and are told apart by what they are.
    const about = b.source.k === "object" && b.body.k === "opaque" ? ` ${b.body.description}` : "";
    const own = ownId(n, b.source);
    const id = own === "" ? "" : `${own}${about}`;
    if (b.body.k !== "cell") {
      const place = placedBy(words, () => before.of(b.path));
      const name = unitOf(b.body, [kind, words, place, id], () => namedByWords(kind, words, place, id));
      before.read(b.path, b.body.k === "table" ? (within.get(keyOf([...b.path, 0])) ?? "") : words);
      return name;
    }
    const row = keyOf(b.path.slice(0, -1));
    const label = labels.get(row) ?? words;
    if (label !== "") labels.set(row, label);
    const place = `${label}\u0001${b.body.column}`;
    before.read(b.path, place);
    return { ...namedByWords(kind, words, place, id), place };
  });
}

/** Each block's name, story by story in the view's order, by runs of them. */
const wordNames = (view: DocView): Steps<readonly (readonly string[])[]> => namesBy(view, [], () => namesIn(view));
const namesBy = keptSteps<readonly (readonly string[])[]>();

function* namesIn(view: DocView): Steps<(readonly string[])[]> {
  const parts = new Map(view.wdoc.stories.map((s) => [s.scope, s.named] as const));
  const stored = new StoredNames();
  const out: (readonly string[])[] = [];
  for (const s of view.stories) {
    const n = parts.get(s.scope);
    for (const run of n === undefined ? [s.blocks.map(() => namedByWords(s.scope, "", ""))] : storyNames(s, n)) {
      out.push(stored.ofRun(run));
      yield;
    }
  }
  return out;
}

/** The anchors of a document no map is kept of, the units of `last`, its file's last known version, keeping theirs. */
export const wordAnchors = (doc: OpenDocument, last?: AnchorMap): AnchorMap => atOnce(anchorSteps(doc, last));

/** As wordAnchors, in steps. */
export function* anchorSteps(doc: OpenDocument, last?: AnchorMap): Steps<AnchorMap> {
  const view = yield* viewSteps(doc);
  const blocks = view.stories.flatMap((s) => s.blocks);
  const map = new NamedMap(last);
  const runs = yield* wordNames(view);
  const names = runs.flat();
  yield;
  const anchors = last === undefined ? anchorsNamed(runs) : map.anchors(names);
  yield;
  return map.of(
    names.flatMap((name, i): AnchorEntry[] => {
      const [b, anchor] = [blocks[i], anchors[i]];
      if (b === undefined || anchor === undefined) return [];
      return [{ anchor, scope: b.scope, path: b.path, kind: b.kind, name }];
    }),
  );
}

/** The map with each entry's name in the document as it is, to be stored with its version. */
export function* withWordNames(doc: OpenDocument, map: AnchorMap): Steps<AnchorMap> {
  const view = yield* viewSteps(doc);
  const names = (yield* wordNames(view)).flat();
  yield;
  const found = entriesAt(map.entries, view.stories.flatMap((s) => s.blocks));
  const inTurn = found.length === map.entries.length && found.every((e, i) => e === map.entries[i]);
  const named = inTurn ? null : new Map(found.flatMap((e, i) => (e === undefined ? [] : [[e, names[i]] as const])));
  const entries = map.entries.map((e, i): AnchorEntry => {
    const name = named === null ? names[i] : named.get(e);
    return name === undefined || name === e.name ? e : { ...e, name };
  });
  return { entries, retired: map.retired };
}
