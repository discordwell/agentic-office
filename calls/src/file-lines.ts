// The lines of one of the folder's files, as its text and the blocks it shows tell them, kept with the file: a change
// in a long document writes one or two of its files anew. What of a line hangs on the rest of the document as well,
// what is pending in it, its comments and fields, and whether its id is its own, layout.ts adds.
import { attr, keptWith, sameAsBefore, type BoundStory, type Named, type ViewBlock } from "@agentic-office/service/core";
import type { FolderFile } from "@agentic-office/contracts/folder";
import { apart } from "@agentic-office/contracts/marks";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import type { Laid } from "./layout.ts";
import type { Part } from "./types.ts";

/** An anchored line, or with "+" one that goes on with it. */
const ANCHORED = /^\{([0-9a-z]{6})\}(\+?) ?(.*)$/su;
/** A line under another: a tracked change or a comment. */
export const UNDER: RegExp = /^\s*↳ /u;
/** Ids below this are counted up from 1, as Google Docs writes them, and name no paragraph for good (word-names.ts). */
const COUNTED = 0x10000;

function partOf(scope: StoryScope): Part {
  if (scope === "fn") return "footnotes";
  if (scope === "en") return "endnotes";
  return scope.startsWith("hdr") ? "header" : scope.startsWith("ftr") ? "footer" : "body";
}

/** An anchored line of a folder's file with those that go on with it, and where the lines under it end. */
interface Written {
  readonly anchor: AnchorId;
  readonly text: string;
  readonly at: number;
  readonly end: number;
}
const WRITTEN = new WeakMap<FolderFile, readonly Written[]>();

export function writtenIn(f: FolderFile): readonly Written[] {
  const had = WRITTEN.get(f);
  if (had !== undefined) return had;
  const out: Written[] = [];
  const texts = f.text.split("\n");
  texts.forEach((first, at) => {
    const [, anchor, goesOn, words = ""] = ANCHORED.exec(first) ?? [];
    if (anchor === undefined || goesOn !== "") return;
    const more: string[] = [];
    let end = at + 1;
    for (; end < texts.length; end++) {
      const next = ANCHORED.exec(texts[end] ?? "");
      if (next?.[1] === anchor && next?.[2] === "+") more.push(next[3] ?? "");
      else if (!UNDER.test(texts[end] ?? "")) break;
    }
    out.push({ anchor: anchor as AnchorId, text: [words, ...more].join(" "), at, end });
  });
  WRITTEN.set(f, out);
  return out;
}

/** The element a block shows: a paragraph, a table or its part, or a control; -1 for a cell's of none. */
export function elementOf({ source: s, kind }: ViewBlock): number {
  switch (s.k) {
    case "p":
    case "object":
    case "sect":
      return s.para.at;
    case "tbl":
      return s.table.at;
    case "row":
      return kind === "row" ? s.row.at : (s.cell?.at ?? -1);
    case "sdt":
      return s.sdt.at;
  }
}

/** A story with its part, and the number of each paragraph in that. */
export interface Place extends BoundStory {
  readonly partName: string;
  readonly named: Named;
  readonly paragraph: (el: number) => number;
}

/** A line as its file and its block tell it. Its `para` may be another line's as well; what else it lacks, layout.ts knows. */
export type Bare = Omit<Laid, "pending" | "comments" | "fields">;

/** A line of a block, as one with nothing pending in it, no comment and no field, which most lines are. */
export function lineOfBlock(f: FolderFile, own: Written, b: ViewBlock, { partName, named, paragraph }: Place): Laid {
  const el = elementOf(b);
  const id = el < 0 ? "" : apart(attr(named, el, "w14", "paraId") ?? "");
  const numberNow = b.body.k === "text" && /[\p{L}\p{N}]/u.test(b.body.labelNow ?? "") ? b.body.labelNow : undefined;
  return {
    line: own.anchor,
    part: partOf(b.scope),
    partName,
    at: paragraph(el),
    text: own.text,
    ...(numberNow === undefined ? {} : { numberNow }),
    pending: [],
    scope: b.scope,
    path: b.path,
    kind: b.kind,
    el,
    file: f.path,
    fileLine: own.at,
    end: own.end,
    para: Number.parseInt(id, 16) >= COUNTED ? id : null,
    comments: [],
    fields: [],
  };
}

/** The lines of a file that shows a stretch of one story, and the place of each one's block in that. */
export interface FileLines {
  readonly lines: readonly Bare[];
  readonly blocks: readonly number[];
}
const linesBy = keptWith<FileLines | null>();
/** A line that says what it said in the version before is the same object, so that what is worked out of it need not be again. */
const asBefore = sameAsBefore<Laid>();

/** The lines of `f`, which shows the blocks of the story from `from` to `to`; null where it does not show them in their order. */
export function linesOfFile(f: FolderFile, place: Place, from: number, to: number): FileLines | null {
  const first = place.story.blocks[from];
  const by = [place.partName, first === undefined ? 0 : place.paragraph(elementOf(first)), ...place.story.blocks.slice(from, to), ...place.anchors.slice(from, to)];
  return linesBy(f, by, () => {
    const [lines, blocks]: [Laid[], number[]] = [[], []];
    let k = from;
    for (const own of writtenIn(f)) {
      while (k < to && place.anchors[k] !== own.anchor) k++;
      const b = place.story.blocks[k];
      if (k >= to || b === undefined) return null;
      lines.push(asBefore(b.body, lineOfBlock(f, own, b, place)));
      blocks.push(k - from);
    }
    return { lines, blocks };
  });
}
