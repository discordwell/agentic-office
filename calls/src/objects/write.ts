// The typed edits written: each as operations of the engine on the draft that the save of the text edits left, so that
// the checks of the file as it is given back see them with the rest.
import type { Layout } from "../layout.ts";
import type { Session, Writing } from "../session.ts";
import type { Refusal } from "../types.ts";
import type { Asked, Bytes } from "./asked.ts";
import type { AskedChart } from "./chart-asked.ts";
import { Draft, Unwritten, type Op } from "./draft.ts";
import type { Places } from "./place.ts";
import { writeSections } from "./sections.ts";
import { makeStyles, writeStyles } from "./styles.ts";

/** What the typed edits wrote. */
export type Wrote = Pick<Draft, "receipts" | "by" | "wrote" | "pages" | "styles">;

type Pictured = Extract<Asked, { k: "new_picture" | "picture" }>;
const isPictured = (a: Asked): a is Pictured => a.k === "new_picture" || a.k === "picture";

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

function chartOps({ of, edit, title, categories, series }: AskedChart): Op[] {
  const given = { ...(title === undefined ? {} : { title }), ...(categories === undefined ? {} : { categories }), ...(series === undefined ? {} : { series }) };
  return [{ edit, op: { op: "set_chart", anchor: of.anchor, picture: of.nth, ...given } }];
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
  writing: Writing,
): Promise<readonly Refusal[]> =>
  tried(async () => {
    // A part keeps its last paragraph, empty, where an edit takes it out; with a new object there it goes after all.
    const empty = asked.flatMap((a) => (a.k === "new_picture" && places.emptied.has(a.after.line) ? [{ anchor: a.after.line, edit: a.edit }] : []));
    const gone = empty.slice(0, 1).map(({ anchor, edit }): Op => ({ edit, op: { op: "delete_blocks", targets: [{ anchor, expect: "" }] } }));
    await draft.write([...asked.flatMap((a) => (isPictured(a) ? pictureOps(s, a, places) : a.k === "chart" ? chartOps(a) : [])), ...gone]);
    await writeStyles(draft, layout, asked, places);
    await writeSections(draft, layout, asked, places, writing.onlyAsked);
  });
