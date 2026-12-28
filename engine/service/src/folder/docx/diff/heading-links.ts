// Links that name a heading by its words, as Markdown does: "#mooring-fees" for "Mooring fees". Where the name is no
// bookmark of the file and one heading alone has those words, the save puts a bookmark on the heading and the link
// leads there.
import type { FolderChange, FolderLine, LineAt } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { BOOKMARK_NAME, type AddBookmark, type AnchorId } from "@agentic-office/types";
import { isBody, readOfFile, type BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import type { Places } from "./places.ts";

type BlockLine = Extract<FolderLine, { kind: "block" }>;

/** A heading a link of this save leads to: the bookmark it gets, and the lines whose links ask for it. */
interface Led {
  readonly line: BlockLine;
  readonly name: string;
  readonly from: LineAt[];
}

const lineKey = (at: LineAt): string => `${at.file}:${at.line}`;
const wordsOf = (line: BlockLine): string => tokensMatchText(line.text);

/** A heading's words, or the name typed for them, as Markdown's readers make one; `mark`: what a sign gives. */
const slug = (words: string, mark: "" | " "): string =>
  words
    .toLowerCase()
    .replace(/[^\p{L}\p{N}\p{M}\s_-]/gu, mark)
    .replace(/[\s_-]+/gu, "-")
    .replace(/^-|-$/gu, "");

/** The names a link may give a heading by these words: a sign left out, or read as a space. */
const namesOf = (words: string): readonly string[] => [slug(words, ""), slug(words, " ")];

/** A heading's words with its number and without it, one its list gives or one typed. */
function readings(line: BlockLine): { readonly whole: readonly string[]; readonly bare: string } {
  const words = wordsOf(line);
  const whole = line.label === null ? [words] : [words, `${line.label} ${words}`];
  return { whole, bare: words.replace(/^\d+(?:\.\d+)*[.)]?\s+/u, "") };
}

const decoded = (name: string): string => {
  try {
    return decodeURIComponent(name);
  } catch {
    return name;
  }
};

/** The name as Word keeps one for a bookmark: a letter, then letters, digits and "_", 40 at most. */
function bookmarkOf(name: string): string {
  const words = name.toLowerCase().replace(/[^\p{L}\p{Nd}]+/gu, "_").replace(/_$/u, "");
  const own = words.replace(/^[^\p{L}]+/u, "");
  const kept = (own === "" ? `heading_${words}` : own).slice(0, 36).replace(/_$/u, "");
  return BOOKMARK_NAME.test(kept) ? kept : "heading";
}

const headingsBy = readOfFile<readonly BlockLine[]>();

export class HeadingLinks {
  private readonly headings: readonly BlockLine[];
  private readonly led = new Map<string, Led>();
  private readonly view: BaseView;
  /** The names of the document's bookmarks and of those a save puts in, in small letters: read once one is asked for. */
  private names: Map<string, string> | null = null;

  /** `now`: the agent's lines, by file. */
  constructor(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>) {
    this.view = view;
    this.headings = [...now]
      .filter(([path]) => isBody(path) && !view.readOnly.has(path))
      .flatMap(([path, lines]) =>
        headingsBy(view, path, lines, [], () => lines.flatMap((l) => (l.kind === "block" && l.marker?.m === "heading" ? [l] : []))),
      );
  }

  private get taken(): Map<string, string> {
    this.names ??= new Map((this.view.base.bookmarks ?? []).map((n) => [n.toLowerCase(), n]));
    return this.names;
  }

  /** The lines of the headings that `target`, "#" and a name, fits; one's words without its typed number, if none. */
  fits(target: string): readonly BlockLine[] {
    const name = slug(decoded(target.slice(1)), "");
    if (name === "") return [];
    const whole = this.headings.filter((h) => readings(h).whole.flatMap(namesOf).includes(name));
    return whole.length > 0 ? whole : this.headings.filter((h) => namesOf(readings(h).bare).includes(name));
  }

  /** The bookmark a link on the line at `from` leads to on this heading, which the save puts there. */
  lead(heading: BlockLine, target: string, from: LineAt): string {
    const key = lineKey(heading.at);
    const had = this.led.get(key);
    if (had !== undefined) {
      had.from.push(from);
      return `#${had.name}`;
    }
    const first = bookmarkOf(decoded(target.slice(1)));
    const own = this.taken.get(first.toLowerCase());
    // A bookmark of this name that the heading holds is the one an earlier save put there.
    if (own !== undefined && heading.anchor !== "new" && this.view.base.bookmarked?.has(heading.anchor) === true)
      return `#${own}`;
    let name = first;
    for (let k = 2; this.taken.has(name.toLowerCase()); k++) name = `${first}_${k}`;
    this.taken.set(name.toLowerCase(), name);
    this.led.set(key, { line: heading, name, from: [from] });
    return `#${name}`;
  }

  /** The bookmarks among the changes: on a heading's own block, or on the one a change of the save makes of it. */
  put(out: Collect, places: Places): void {
    for (const { line, name, from } of this.led.values()) {
      const op = (anchor: AnchorId): AddBookmark => ({ op: "add_bookmark", anchor, expect: wordsOf(line), name });
      const made = madeAt(out, line.at);
      const kept = places.kept.get(lineKey(line.at));
      if (made !== null) {
        const formats = [...(made.change.formats ?? []), op(`@${made.block}` as AnchorId)];
        out.swap(made.change, { ...made.change, formats });
      } else if (kept !== undefined)
        out.change(out.key(line.at), { c: "format", anchor: kept, at: line.at, ops: [op(kept)] });
      // Neither is written without the other.
      out.joined.push([line.at, ...from]);
    }
  }
}

type Inserted = Extract<FolderChange, { c: "inserted" }>;

/** The insert that makes the line at `at` a paragraph, and its place among the insert's blocks. */
function madeAt(out: Collect, at: LineAt): { readonly change: Inserted; readonly block: number } | null {
  for (const c of out.listed()) {
    if (c.c !== "inserted" || c.blocks.length !== c.at.length) continue;
    const block = c.at.findIndex((a) => lineKey(a) === lineKey(at));
    if (block >= 0 && c.blocks[block]?.text !== undefined) return { change: c, block };
  }
  return null;
}
