// A save's citations once the folder's own save has written its lines: each marker's words are found in the draft's
// body, by the block its line showed, or for a new line by its words among the blocks the save added. The host gives
// each marker's carriers, and the session applies them one citation a batch, so one the file does not take holds back
// no other. All of it lands in the version the turn's close commits. The receipt names each citation written and each
// that was not, with what to do.
import type { DocSession, ReadInput } from "@agentic-office/contracts";
import { AO_CITES_MAX, type AoCiteAsk, type AoCited } from "@agentic-office/contracts/ao";
import { foldMap } from "@agentic-office/contracts/fold";
import type { LineAt } from "@agentic-office/contracts/folder";
import { plural } from "@agentic-office/contracts/view";
import type { AnchorId, CallId, DocOp, FileId } from "@agentic-office/types";
import type { CiteMarker, CitesRead, KeptMarkers } from "./cites.ts";

/** The host's citations port: each ask's carriers, or the handles the session never recorded, in the asks' order. */
export type Cite = (asks: readonly AoCiteAsk[]) => Promise<readonly AoCited[]>;

export type CiteOutcome =
  | { readonly k: "cited"; readonly marker: CiteMarker }
  | { readonly k: "unknown"; readonly marker: CiteMarker; readonly handles: readonly string[] }
  | { readonly k: "no_words"; readonly marker: CiteMarker }
  | { readonly k: "not_found"; readonly marker: CiteMarker }
  | { readonly k: "refused"; readonly marker: CiteMarker; readonly code: string };

const PAGE = 200;

/** A text with its look-alikes folded: a save types a line's straight quotes as the document's (diff/quotes.ts). */
const fold = (text: string): string => foldMap(text).folded;

/** The draft's body paragraphs by anchor, each one's match text, folded. */
async function bodyTexts(
  doc: DocSession,
  file: FileId,
  call: () => CallId,
): Promise<Map<AnchorId, string>> {
  const out = new Map<AnchorId, string>();
  let next: ReadInput = { doc: file, scope: "body", limit: PAGE };
  for (;;) {
    const read = await doc.read({ ...next, doc: file, limit: PAGE }, call());
    if ("outcome" in read)
      throw new Error(`the draft of ${file} was not read: ${read.reason.code}`);
    for (const b of read.projection.blocks) if ("text" in b) out.set(b.anchor, fold(b.text));
    if (read.projection.footer.complete) return out;
    next = read.projection.footer.next;
  }
}

const lineKey = (at: LineAt): string => `${at.file}\n${at.line}`;

/** Each marker's block: its line's anchor, or for a new line the first block the save added with the line's words. */
function blocksOf(read: CitesRead, texts: ReadonlyMap<AnchorId, string>): (AnchorId | null)[] {
  const byLine = new Map<string, AnchorId | null>();
  const taken = new Set<AnchorId>();
  return read.markers.map((m) => {
    if (m.anchor !== null) return texts.has(m.anchor) ? m.anchor : null;
    const key = lineKey(m.at);
    if (byLine.has(key)) return byLine.get(key) ?? null;
    let found: AnchorId | null = null;
    for (const [a, text] of texts)
      if (!read.issued.has(a) && !taken.has(a) && m.clean !== null && text === fold(m.clean)) {
        found = a;
        taken.add(a);
        break;
      }
    byLine.set(key, found);
    return found;
  });
}

function hits(text: string, words: string): number {
  let n = 0;
  for (let i = text.indexOf(words); i !== -1; i = text.indexOf(words, i + 1)) n++;
  return n;
}

/** The marker's words in its block, as replace_text names them; null when the block does not hold them once. */
function spanOf(m: CiteMarker, anchor: AnchorId, text: string): AoCiteAsk["span"] | null {
  const n = hits(text, fold(m.words));
  if (n === 1) return { anchor, expect: m.words };
  // Words the line holds more than once are told apart by their place, which holds while the line saved as typed.
  if (n === 0 || m.clean === null || fold(m.clean) !== text || m.occurrence > n) return null;
  return { anchor, expect: m.words, occurrence: m.occurrence };
}

async function applied(
  doc: DocSession,
  file: FileId,
  marker: CiteMarker,
  ops: readonly DocOp[],
  call: () => CallId,
): Promise<CiteOutcome> {
  const draft = doc.drafts().find((d) => d.file === file)?.draft;
  if (draft === undefined) throw new Error(`no draft of ${file} is open`);
  const out = await doc.apply(file, { base: draft, ops: [...ops] }, call());
  if (out.result.outcome === "applied") return { k: "cited", marker };
  if (out.result.outcome === "refused")
    return { k: "refused", marker, code: out.result.reason.code };
  throw new Error("a session in this process answered UNKNOWN");
}

/** Every marker of the save, cited where its words are in the draft and its handles are the session's. */
export async function citedIn(
  doc: DocSession,
  file: FileId,
  read: CitesRead,
  cite: Cite,
  call: () => CallId,
): Promise<CiteOutcome[]> {
  if (read.markers.length === 0) return [];
  const texts = await bodyTexts(doc, file, call);
  const blocks = blocksOf(read, texts);
  const outcomes: CiteOutcome[] = [];
  const asks: { readonly i: number; readonly ask: AoCiteAsk }[] = [];
  read.markers.forEach((marker, i) => {
    const anchor = blocks[i] ?? null;
    const text = anchor === null ? undefined : texts.get(anchor);
    const span = anchor === null || text === undefined ? null : spanOf(marker, anchor, text);
    if (marker.words === "") outcomes[i] = { k: "no_words", marker };
    else if (span === null) outcomes[i] = { k: "not_found", marker };
    else asks.push({ i, ask: { handles: marker.handles, pinQuote: marker.pinQuote, span } });
  });
  for (let s = 0; s < asks.length; s += AO_CITES_MAX) {
    const chunk = asks.slice(s, s + AO_CITES_MAX);
    const cited = await cite(chunk.map((c) => c.ask));
    for (const [j, { i }] of chunk.entries()) {
      const marker = read.markers[i] as CiteMarker;
      const r = cited[j];
      if (r === undefined) throw new Error("the host answered fewer citations than were asked");
      outcomes[i] =
        "unknown" in r
          ? { k: "unknown", marker, handles: r.unknown }
          : await applied(doc, file, marker, r.ops, call);
    }
  }
  return outcomes;
}

const short = (words: string): string =>
  words.length <= 60 ? words : `${words.slice(0, 57).trimEnd()}…`;
const place = (at: LineAt): string => `${at.file} line ${at.line}`;

function outcomeLine(o: CiteOutcome): string {
  const { at, written, handles, words } = o.marker;
  switch (o.k) {
    case "cited":
      return `Cited ${handles.join(", ")} at ${place(at)}, on "${short(words)}": a footnote names the source and links to it.`;
    case "unknown":
      return `Not cited at ${place(at)}: ${o.handles.join(", ")} ${o.handles.length === 1 ? "is" : "are"} no source of this chat, so ${written} was taken out. A marker names a handle a tool result in this chat gave.`;
    case "no_words":
      return `Not cited at ${place(at)}: no words come before ${written} in its sentence, so it was taken out. A marker goes right after the words it cites.`;
    case "not_found":
      return `Not cited at ${place(at)}: the words before ${written} are not in the line as saved, so nothing was cited there.`;
    case "refused":
      return `Not cited at ${place(at)}: the file did not take the footnote for ${written} (${o.code}), so nothing was cited there.`;
  }
}

function keptLine(k: KeptMarkers): string {
  return k.why === "not_a_paragraph"
    ? `Not cited at ${place(k.at)}: a marker is read after a paragraph's words, not in a table row, so the line keeps it as text.`
    : `Not cited at ${place(k.at)}: nothing in it reads as a marker such as [^S1], so the line keeps it as text.`;
}

/**
 * The save's receipt with its citations after it. A save whose lines changed nothing but that cited says so first, and
 * how to take it back.
 */
export function withCites(
  name: string,
  receipt: string,
  changes: number,
  outcomes: readonly CiteOutcome[],
  kept: readonly KeptMarkers[],
): string {
  const lines = [...outcomes.map(outcomeLine), ...kept.map(keptLine)];
  if (lines.length === 0) return receipt;
  const n = outcomes.filter((o) => o.k === "cited").length;
  const head =
    changes === 0 && n > 0
      ? [
          `Saved ${name}: ${plural(n, "citation")}.`,
          `ao undo "${name}" puts the file back as it was before this save.`,
        ]
      : [receipt];
  return [...head, ...lines].join("\n");
}
