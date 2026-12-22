// The paragraphs a save's body gives each style, and the looks styles.md asks for written through them: a style no kept
// paragraph has takes its look from the first line of the save that takes the style and is written. Which lines are
// written is known only once the save tried them (session/write.ts), so the changes are asked again with the places it
// holds back, and the look goes with the next line that takes the style.
import type { FolderBase, FolderChange } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { HEADING_TAG } from "./block.ts";
import type { Collect } from "./collect.ts";
import type { Places } from "./places.ts";
import { diffStyles, type Given, type Into, type StylesDiff } from "./styles.ts";

/** A paragraph a change makes, as its own operations name it: a new line's, or a new table's or row's cell's. */
const MADE = /^@(?:\d+|r\d+c\d+(?:\.\d+)?)$/u;

/** The paragraphs one change of the body gives a style, each with that style. */
function givenBy(base: FolderBase, c: FolderChange): (Given & { readonly style: string })[] {
  if (c.c !== "format" && c.c !== "inserted" && c.c !== "rows") return [];
  const ops = c.c === "format" ? c.ops : (c.formats ?? []);
  const insert = c.c === "format" ? {} : { insert: c };
  const at = c.c === "inserted" ? (c.at[0] ?? { file: "", line: 0 }) : c.at;
  const listed = new Set(ops.flatMap((op) => (op.op === "set_list" ? [op.anchor] : [])));
  const out = ops.flatMap((op) => {
    if (op.op !== "set_style" || (listed.has(op.anchor) && !HEADING_TAG.test(op.style))) return [];
    if (c.c !== "format" && !MADE.test(op.anchor)) return [];
    return [{ style: op.style, anchor: op.anchor, at, ...insert }];
  });
  if (c.c !== "inserted") return out;
  // A header or footer the save makes takes the file's style of that name (core/ops/section-made.ts).
  const made = c.into === undefined ? undefined : c.into.story.which === "header" ? "Header" : "Footer";
  const styled = new Set(
    ops.flatMap((op) => (op.op === "set_style" || op.op === "set_list" ? [op.anchor] : [])),
  );
  c.blocks.forEach((b, j) => {
    const like = b.like === undefined ? undefined : base.blocks.get(b.like)?.block;
    const anchor = `@${j}` as AnchorId;
    const style = made ?? (like !== undefined && "style" in like ? like.style : undefined);
    if (b.text !== undefined && style !== undefined && !styled.has(anchor))
      out.push({ style, anchor, at, ...insert });
  });
  return out;
}

/**
 * Each style a change of the body gives a paragraph, the first such paragraph the save writes, or the first of all
 * where it writes none: a base block a format change restyles, or one a change makes, a new row's cell's too, which a
 * set_style gives its style, or else the paragraph a new line copies. One its change also lists takes its style after
 * the save's other styles (plan/cut.ts), so it is none, but for a heading's, which its list keeps.
 */
function givenStyles(
  base: FolderBase,
  changes: readonly FolderChange[],
  held: (c: FolderChange) => boolean,
): Map<string, Given> {
  const out = new Map<string, Given>();
  const all = changes.flatMap((c) => givenBy(base, c).map((g) => ({ g, late: held(c) })));
  for (const { g } of [...all.filter((x) => !x.late), ...all.filter((x) => x.late)])
    if (!out.has(g.style)) out.set(g.style, g);
  return out;
}

/**
 * A paragraph of the body as saved, through which a style is changed by its name: one the file has that the save keeps,
 * else the first the save writes.
 */
function anyLine(
  base: FolderBase,
  changes: readonly FolderChange[],
  held: (c: FolderChange) => boolean,
): Given | undefined {
  const gone = new Set(changes.flatMap((c) => (c.c === "deleted" ? c.anchors : [])));
  const kept = [...base.blocks.values()].find(
    ({ block }) => "text" in block && block.scope === "body" && !gone.has(block.anchor),
  );
  if (kept !== undefined) return { anchor: kept.block.anchor, at: kept.at };
  const made = changes.flatMap((c) => {
    if (c.c !== "inserted" || held(c)) return [];
    const k = c.blocks.findIndex((b) => b.text !== undefined);
    const anchor = k >= 0 ? `@${k}` : c.blocks[0]?.rows === undefined ? null : "@r0c0";
    return anchor === null ? [] : [{ anchor: anchor as AnchorId, at: c.at[0] ?? { file: "", line: 0 }, insert: c }];
  });
  return made[0];
}

/**
 * Every style a change of the body may give a paragraph: an item of a list takes one of Word's three list styles,
 * whichever the file has (core/ops/item-style.ts).
 */
function takenStyles(changes: readonly FolderChange[]): Set<string> {
  return new Set(
    changes.flatMap((c) => {
      const ops = c.c === "format" ? c.ops : "formats" in c ? (c.formats ?? []) : [];
      return ops.flatMap((op) =>
        op.op === "set_style"
          ? [op.style]
          : op.op === "set_list" && op.remove !== true
            ? [op.kind === "number" ? "List Number" : "List Bullet", "List Paragraph"]
            : [],
      );
    }),
  );
}

/** The blocks the body's changes delete, restyle or put in a list or out of one. */
function restyled(changes: readonly FolderChange[]): Set<string> {
  return new Set(
    changes.flatMap((c) =>
      c.c === "deleted"
        ? c.anchors
        : c.c === "format"
          ? c.ops.flatMap((op) =>
              (op.op === "set_style" || op.op === "set_list") && "anchor" in op ? [op.anchor] : [],
            )
          : [],
    ),
  );
}

/** Each change `formats` go with, with those ops after its own and the styles.md lines they are of. */
function withFormats(formats: readonly Into[]): Map<FolderChange, FolderChange> {
  const by = new Map<Into["insert"], Into[]>();
  for (const f of formats) by.set(f.insert, [...(by.get(f.insert) ?? []), f]);
  return new Map(
    [...by].map(([insert, into]) => [
      insert,
      {
        ...insert,
        formats: [...(insert.formats ?? []), ...into.map((f) => f.op)],
        rows: into.map((f) => f.at),
      },
    ]),
  );
}

export interface Looks {
  readonly diff: StylesDiff;
  /** The changes with the looks among them, each through a line of no place in `held`, where one takes its style. */
  readonly without: (held: ReadonlySet<string>) => readonly FolderChange[];
}

/** The looks `styles`, styles.md as the agent left it, asks for beside the body's changes `out` holds. */
export function readStyles(
  base: FolderBase,
  styles: string | undefined,
  out: Collect,
  places: Places,
): Looks {
  const body = out.listed();
  const touched = restyled(body);
  const taken = takenStyles(body);
  const read = (held: ReadonlySet<string>): StylesDiff => {
    const late = (c: FolderChange): boolean => held.has(places.ofChange(c));
    const given = givenStyles(base, body, late);
    const d = diffStyles(base, styles, touched, given, taken, anyLine(base, body, late));
    for (const r of d.rides ?? []) places.ride(r.at, r.on);
    return d;
  };
  const without = (held: ReadonlySet<string>): readonly FolderChange[] => {
    const d = read(held);
    return out.result(d.changes, withFormats(d.formats ?? [])).changes;
  };
  return { diff: read(new Set()), without };
}
