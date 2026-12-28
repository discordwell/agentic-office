// The typed edits written: each as operations of the engine on the draft that the save of the text edits left, so that
// the checks of the file as it is given back see them with the rest.
import type { Applied } from "@agentic-office/contracts";
import type { AnchorId, CallId } from "@agentic-office/types";
import type { Layout } from "../layout.ts";
import type { Session, Writing } from "../session.ts";
import type { Refusal } from "../types.ts";
import type { Asked, Bytes } from "./asked.ts";
import type { AskedChart } from "./chart-asked.ts";
import { Draft, Unwritten, type Op } from "./draft.ts";
import type { Places } from "./place.ts";
import { writeSections } from "./sections.ts";

export interface Wrote {
  readonly ok: true;
  readonly receipts: readonly Applied[];
  /** The edit that made or first changed a block, and all that wrote anything. */
  readonly by: ReadonlyMap<AnchorId, number>;
  readonly wrote: ReadonlySet<number>;
  /** The edit that gave a section its page, by the block that named the section. */
  readonly pages: ReadonlyMap<AnchorId, number>;
}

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

/** `asked` written on the session's draft, or why the first that cannot be is not. */
export async function writeObjects(
  s: Session,
  layout: Layout,
  asked: readonly Asked[],
  places: Places,
  writing: Writing,
  call: CallId,
): Promise<Wrote | { readonly ok: false; readonly refused: readonly Refusal[] }> {
  const draft = new Draft(s, layout, call);
  try {
    // A part keeps its last paragraph, empty, where an edit takes it out; with a new object there it goes after all.
    const empty = asked.flatMap((a) => (a.k === "new_picture" && places.emptied.has(a.after.line) ? [{ anchor: a.after.line, edit: a.edit }] : []));
    const gone = empty.slice(0, 1).map(({ anchor, edit }): Op => ({ edit, op: { op: "delete_blocks", targets: [{ anchor, expect: "" }] } }));
    await draft.write([...asked.flatMap((a) => (isPictured(a) ? pictureOps(s, a, places) : a.k === "chart" ? chartOps(a) : [])), ...gone]);
    await writeSections(draft, layout, asked, places, writing.onlyAsked);
  } catch (e) {
    if (e instanceof Unwritten) return { ok: false, refused: [e.refusal] };
    throw e;
  }
  return { ok: true, receipts: draft.receipts, by: draft.by, wrote: draft.wrote, pages: draft.pages };
}
