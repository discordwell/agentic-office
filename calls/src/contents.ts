// The tables of contents of a file a call has written, brought to its headings and captions in a session of their own,
// as the command brings them (cli/contents.ts). No layout is made here, so an entry keeps the page number it had.
import { contentsBefore, updateContents } from "@agentic-office/service/ao";
import type { AnchorId, AnchorMap, CallId } from "@agentic-office/types";
import type { WordFile } from "./file.ts";
import { openSession, type Writing } from "./session.ts";

export interface Brought {
  readonly bytes: Uint8Array;
  /** `map`, with each block's place in the file as it is now. */
  readonly map: AnchorMap;
  readonly wrote: readonly Pick<AnchorMap["entries"][number], "scope" | "path">[];
}

const placeOf = ({ scope, path }: Brought["wrote"][number]): string => `${scope}|${path.join(".")}`;

/** `given`: the file the call was given, `written`: with its edits, its blocks as `map` names them. Null: nothing to do. */
export async function contentsBrought(
  given: Uint8Array,
  written: WordFile,
  map: AnchorMap,
  writing: Writing,
): Promise<Brought | null> {
  const { held } = contentsBefore(given);
  if (held.length === 0) return null;
  const s = await openSession(written, writing);
  const names = new Map((await s.anchors()).entries.map((e) => [placeOf(e), e.anchor] as const));
  // The first read opens the draft, which an update writes on.
  await s.doc.read({ limit: 1 }, "contents" as CallId);
  const { outcome, wrote } = await updateContents(s.doc, s.file, held, null, "contents" as CallId);
  const { documents } = await s.doc.closeTurn("end_of_turn");
  if (outcome !== "updated" || documents.some((d) => d.applied === "failed_checks")) return null;
  const now = new Map((await s.anchors()).entries.map((e) => [e.anchor, e] as const));
  const at = (anchor: AnchorId | undefined): AnchorMap["entries"] => {
    const e = anchor === undefined ? undefined : now.get(anchor);
    return e === undefined ? [] : [e];
  };
  const entries = map.entries.flatMap((e) => at(names.get(placeOf(e))).map((x) => ({ ...x, anchor: e.anchor })));
  return { bytes: s.bytes(), map: { ...map, entries }, wrote: wrote.flatMap(at) };
}
