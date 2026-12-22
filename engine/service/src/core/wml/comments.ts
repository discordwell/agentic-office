// Comments (ECMA-376 17.13.4) and their threads. A reply names its parent in commentsExtended (MS-DOCX 2.5.9)
// by the paraId of each comment's last paragraph, which also carries the done flag of a resolved thread; commentsIds
// gives each paraId a durableId, which a writer keeps unique.
import { digest } from "@agentic-office/crypto/keyless";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attribute, elementRange, spliceXml } from "../xml/index.ts";
import { readParagraph, type BlockReader } from "./blocks.ts";
import { customXmlPartIn, entriesOf } from "./custom-xml.ts";
import type { AsideEntry, CommentInfo, WPara } from "./model.ts";
import { attr, children, type Named } from "./names.ts";

/** The namespace of the custom XML part ao keeps each set-aside change's own date in (core/bring/aside.ts). */
export const ASIDE_NS = "https://github.com/discordwell/agentic-office/set-aside";

/** The SHA-256 of a comment's words, in hex, as the set-aside part keeps it. */
export const wordsDigest = (words: string): string =>
  digest("sha256", new TextEncoder().encode(words)).slice("sha256:".length);

/** Each set-aside change's entry the package keeps, by its comment's durableId in upper case. */
export function asideEntries(doc: OpenDocument): ReadonlyMap<string, AsideEntry> {
  const part = customXmlPartIn(doc, ASIDE_NS);
  if (part === null) return new Map();
  return new Map(
    (entriesOf(part) ?? []).map((e) => {
      const sha256 = attribute(part.tokens, e.at, "sha256") ?? null;
      const reviewer = attribute(part.tokens, e.at, "reviewer") ?? null;
      const para = attribute(part.tokens, e.at, "para")?.toUpperCase() ?? null;
      const key = e.key.toUpperCase();
      return [key, { key, para, date: e.value, sha256, reviewer }] as const;
    }),
  );
}

/**
 * The set-aside part without the entries of the comments `gone`, as an entry holds the reviewer's name and the change's
 * date; null where it holds none of them.
 */
export function asidesWithout(
  doc: OpenDocument,
  gone: readonly CommentInfo[],
): { readonly part: PartName; readonly text: string } | null {
  const keys = new Set(gone.flatMap((c) => (c.aside === null ? [] : [c.aside.key])));
  const part = keys.size === 0 ? null : customXmlPartIn(doc, ASIDE_NS);
  if (part === null) return null;
  const t = part.tokens;
  const cuts = (entriesOf(part) ?? [])
    .filter((e) => keys.has(e.key.toUpperCase()))
    .map((e) => ({ ...elementRange(t, e.at), text: "" }));
  return cuts.length === 0 ? null : { part: part.part, text: spliceXml(t.source, cuts) };
}

interface Thread {
  readonly parent: string | null;
  readonly done: boolean;
}

function threads(extended: Named | null): Map<string, Thread> {
  const out = new Map<string, Thread>();
  if (extended === null) return out;
  for (const c of children(extended, extended.t.root)) {
    if (extended.name[c] !== "w15:commentEx") continue;
    const id = attr(extended, c, "w15", "paraId");
    if (id === undefined) continue;
    out.set(id.toUpperCase(), {
      parent: attr(extended, c, "w15", "paraIdParent")?.toUpperCase() ?? null,
      done: attr(extended, c, "w15", "done") === "1",
    });
  }
  return out;
}

function durableIds(ids: Named | null): Map<string, string> {
  const out = new Map<string, string>();
  if (ids === null) return out;
  for (const c of children(ids, ids.t.root)) {
    if (ids.name[c] !== "w16cid:commentId") continue;
    const para = attr(ids, c, "w16cid", "paraId");
    const durable = attr(ids, c, "w16cid", "durableId");
    if (para !== undefined && durable !== undefined) out.set(para.toUpperCase(), durable);
  }
  return out;
}

/**
 * `asides`: each set-aside change's entry, by its comment's durableId in upper case (core/bring/aside.ts); a comment
 * commentsIds gives no durableId, as when another tool drops that part, finds its entry by its paraId.
 */
export function readComments(
  r: BlockReader,
  extended: Named | null,
  ids: Named | null,
  asides: ReadonlyMap<string, AsideEntry>,
): Map<string, CommentInfo> {
  const n = r.n;
  const byThread = threads(extended);
  const durable = durableIds(ids);
  const read: { id: string; author: string; date: string; blocks: WPara[]; paraId: string }[] = [];
  for (const c of children(n, n.t.root)) {
    if (n.name[c] !== "w:comment") continue;
    const blocks: WPara[] = [];
    let paraId = "";
    for (const p of children(n, c)) {
      if (n.name[p] !== "w:p") continue;
      blocks.push(readParagraph(r, p));
      paraId = (attr(n, p, "w14", "paraId") ?? "").toUpperCase();
    }
    read.push({
      id: attr(n, c, "w", "id") ?? "",
      author: attr(n, c, "w", "author") ?? "",
      date: attr(n, c, "w", "date") ?? "",
      blocks,
      paraId,
    });
  }
  const idByPara = new Map(read.filter((c) => c.paraId !== "").map((c) => [c.paraId, c.id]));
  const asideByPara = new Map([...asides.values()].flatMap((e) => (e.para === null ? [] : [[e.para, e] as const])));
  const out = new Map<string, CommentInfo>();
  for (const c of read) {
    const thread = byThread.get(c.paraId);
    const parent = thread?.parent ?? null;
    const replyTo = parent === null ? null : (idByPara.get(parent) ?? null);
    const durableId = durable.get(c.paraId) ?? null;
    out.set(c.id, {
      id: c.id,
      author: c.author,
      date: c.date,
      blocks: c.blocks,
      replyTo,
      resolved: thread?.done ?? false,
      paraId: c.paraId,
      durableId,
      aside: (durableId === null ? asideByPara.get(c.paraId) : asides.get(durableId.toUpperCase())) ?? null,
    });
  }
  return out;
}
