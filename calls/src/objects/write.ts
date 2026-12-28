// The typed edits written: each as operations of the engine on the draft that the save of the text edits left, so that
// the checks of the file as it is given back see them with the rest.
import type { Written } from "../edits.ts";
import type { Layout } from "../layout.ts";
import type { Session, Writing } from "../session.ts";
import type { Refusal } from "../types.ts";
import type { Asked, Bytes } from "./asked.ts";
import type { AskedChart } from "./chart-asked.ts";
import { Draft, Unwritten, type Op } from "./draft.ts";
import { listOp } from "./asked-lists.ts";
import { writeNotes } from "./foot.ts";
import type { Beside, Places } from "./place.ts";
import { writeSections } from "./sections.ts";
import { makeStyles, writeStyles } from "./styles.ts";

/** What the typed edits wrote. */
export type Wrote = Pick<Draft, "receipts" | "by" | "wrote" | "pages" | "styles">;

type Pictured = Extract<Asked, { k: "new_picture" | "picture" }>;
type Listed = Extract<Asked, { k: "contents" | "caption" }>;

const placed = (a: Listed, places: Places): Beside => (a.where === "after" ? places.after(a.line, a.edit) : places.before(a.line));

/** Pictures and captions, in one batch, so that those after one line stand in the order of their edits. */
async function writeLines(s: Session, draft: Draft, asked: readonly Asked[], places: Places): Promise<void> {
  const ops = asked.flatMap((a): Op[] =>
    a.k === "new_picture" || a.k === "picture"
      ? pictureOps(s, a, places)
      : a.k === "caption"
        ? [{ edit: a.edit, op: listOp(a, placed(a, places)) }]
        : [],
  );
  // A part keeps its last paragraph, empty, where an edit takes it out; with a new object there it goes after all.
  const empty = asked.find((a) => (a.k === "new_picture" && places.emptied.has(a.after.line)) || (a.k === "caption" && places.emptied.has(a.line.line)));
  const anchor = empty?.k === "new_picture" ? empty.after.line : empty?.k === "caption" ? empty.line.line : undefined;
  const gone: Op[] = empty === undefined || anchor === undefined ? [] : [{ edit: empty.edit, op: { op: "delete_blocks", targets: [{ anchor, expect: "" }] } }];
  const wrote = await draft.write([...ops, ...gone]);
  for (const [{ op, edit }, anchors] of wrote) {
    const last = anchors.at(-1);
    if (op.op !== "insert_blocks" || last === undefined) continue;
    places.put(edit, last);
    const a = asked.find((x) => x.edit === edit);
    for (const x of a?.k === "caption" ? a.words.after : []) await draft.write([{ edit, op: { ...x, anchor: last } }]);
  }
}

/** Each chart by itself, on what the one before left: two may be drawn from one part, or read one workbook. */
async function writeCharts(draft: Draft, asked: readonly Asked[]): Promise<void> {
  for (const a of asked) if (a.k === "chart") await draft.write([chartOp(a)]);
}

/** Lists of contents last of all, each from the draft with every other edit in it. */
async function writeLists(draft: Draft, asked: readonly Asked[], places: Places): Promise<void> {
  for (const a of asked) {
    if (a.k !== "contents") continue;
    const op = { edit: a.edit, op: listOp(a, placed(a, places)) };
    const last = (await draft.write([op])).get(op)?.at(-1);
    if (last !== undefined) places.put(a.edit, last);
  }
}

function pictureOps(s: Session, a: Pictured, places: Places): Op[] {
  const files = (b: Bytes) => ({ image: s.bring(b.image), ...(b.svg === null ? {} : { svg: s.bring(b.svg) }) });
  const size = { ...(a.width === undefined ? {} : { width: a.width }) };
  if (a.k === "new_picture") {
    const picture = { ...files(a.bytes), alt: a.alt, ...size };
    return [{ edit: a.edit, op: { op: "insert_blocks", ...places.after(a.after, a.edit), blocks: [{ picture }] } }];
  }
  const { anchor, nth } = a.of;
  const sized = a.bytes !== null || a.width !== undefined || a.height !== undefined;
  const drawn = { ...(a.bytes === null ? {} : files(a.bytes)), ...size, ...(a.height === undefined ? {} : { height: a.height }) };
  return [
    ...(sized ? [{ edit: a.edit, op: { op: "set_picture" as const, anchor, picture: nth, ...drawn } }] : []),
    ...(a.alt === undefined ? [] : [{ edit: a.edit, op: { op: "set_alt" as const, anchor, picture: nth, text: a.alt } }]),
  ];
}

function chartOp({ of, edit, title, categories, series }: AskedChart): Op {
  const given = { ...(title === undefined ? {} : { title }), ...(categories === undefined ? {} : { categories }), ...(series === undefined ? {} : { series }) };
  return { edit, op: { op: "set_chart", anchor: of.anchor, picture: of.nth, ...given } };
}

/** Runs `write`, or says which edit it cannot write. */
async function tried(write: () => Promise<void>): Promise<readonly Refusal[]> {
  try {
    await write();
    return [];
  } catch (e) {
    if (e instanceof Unwritten) return [e.refusal];
    throw e;
  }
}

/** What goes on the draft before the text edits, whose lines may name it: the new styles. */
export const writeFirst = (draft: Draft, layout: Layout, asked: readonly Asked[]): Promise<readonly Refusal[]> =>
  tried(() => makeStyles(draft, layout, asked));

/** The rest of `asked`, on the draft that the save of the text edits left, or why the first that cannot be is not. */
export const writeObjects = (
  s: Session,
  draft: Draft,
  layout: Layout,
  asked: readonly Asked[],
  places: Places,
  written: Written,
  writing: Writing,
): Promise<readonly Refusal[]> =>
  tried(async () => {
    await writeLines(s, draft, asked, places);
    await writeCharts(draft, asked);
    await writeStyles(draft, layout, asked, places);
    await writeSections(draft, layout, asked, places, writing.onlyAsked);
    await writeNotes(s, draft, asked, written);
    await writeLists(draft, asked, places);
  });
