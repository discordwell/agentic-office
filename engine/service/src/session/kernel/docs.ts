// Opening a document's draft for the turn, and keeping its base on the door's head: before
// every call the kernel reads the head, and a person's newer version is opened and the proposal rebased onto it by
// the format. The person's version wins.
import type {
  ApplyContext,
  DocFormat,
  JournalEntry,
  PersonChangeNote,
  RefusalReason,
} from "@agentic-office/contracts";
import { Unopened } from "../../core/opc/index.ts";
import type { DraftRev, FileId, OpId, ToolActor, VersionId } from "@agentic-office/types";
import { coreForName, formatOfName, notServedIssue, served } from "./cores.ts";
import type { CoreOf, Draft, KernelState, Parts } from "./state.ts";

export async function documents<X extends Parts>(
  s: KernelState<X>,
): Promise<readonly { readonly file: FileId; readonly name: string }[]> {
  s.list ??= (await s.deps.door.list()).map((d) => ({ file: d.file, name: d.name }));
  return s.list;
}

export type Resolved =
  | { readonly ok: true; readonly file: FileId; readonly name: string }
  | { readonly ok: false; readonly reason: RefusalReason };

/**
 * The document a call names by name or id. Left out, it is the session's one document, or its one document of
 * `kind`, the format of the tool's own core (a deck read in a session of a deck and a workbook). A picture beside a
 * deck is the session's attachment, never a document a call opens.
 */
export async function resolveDoc<X extends Parts>(
  s: KernelState<X>,
  doc: string | undefined,
  kind?: DocFormat,
): Promise<Resolved> {
  const all = await documents(s);
  const docs = all.filter((d) => served(s, d.name));
  const candidates = docs.map((d) => d.name);
  if (doc === undefined) {
    const ofKind = docs.filter((d) => formatOfName(d.name) === kind);
    const [only, ...more] = docs.length > 1 && kind !== undefined ? ofKind : docs;
    if (only !== undefined && more.length === 0)
      return { ok: true, file: only.file, name: only.name };
    return { ok: false, reason: { code: "document_not_found", doc: "", candidates } };
  }
  const hit = all.find((d) => d.name === doc || d.file === doc);
  if (hit === undefined)
    return { ok: false, reason: { code: "document_not_found", doc, candidates } };
  if (!served(s, hit.name))
    return {
      ok: false,
      reason: { code: "invalid_input", issues: [notServedIssue(s, hit.name, candidates)] },
    };
  return { ok: true, file: hit.file, name: hit.name };
}

/** A version the door holds, opened by the format with its identities. */
async function openVersion<X extends Parts>(
  s: KernelState<X>,
  core: CoreOf<X>,
  file: FileId,
  version: VersionId,
): Promise<X["state"]> {
  const { bytes } = await s.deps.door.read(file, version);
  const opened = await core.open(bytes, version, s.deps.limits);
  if (!opened.ok) throw new Unopened(`${file} ${version}`, opened.refusal);
  return opened.state;
}

/** The ApplyContext of a batch that makes draft `draft`. */
export function applyContext<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
  draft: number,
): ApplyContext {
  return {
    file: doc.file,
    actor: s.actor,
    mode: doc.mode,
    stamp: doc.stamp,
    proposal: doc.proposal,
    firstOp: doc.nextOp as OpId,
    policy: s.deps.policy,
    displaced: [...doc.displaced],
    draft: draft as DraftRev,
  };
}

/**
 * The draft of a document, opened on first use with a stamp and a proposal: on the draft the session's last turn left
 * it at, by number and content, rebased onto a person's newer head as during a turn; else on the head.
 */
export async function draftOf<X extends Parts>(
  s: KernelState<X>,
  file: FileId,
  name: string,
): Promise<Draft<X>> {
  const open = s.docs.get(file);
  if (open !== undefined) {
    await follow(s, open);
    return open;
  }
  const head = await s.deps.door.head(file);
  const carried = await s.deps.sidecar.carried(s.session, file);
  const from = carried?.version ?? head.version;
  const core = coreForName(s, name);
  const base = await openVersion(s, core, file, from);
  const stamp = await s.deps.sidecar.allocateStamp(
    file,
    s.actor.author,
    s.deps.clock.now(),
    core.heldDates?.(base, s.actor.author) ?? [],
  );
  const proposal = await s.deps.sidecar.openProposal(s.session, s.turn, file, from, stamp);
  const draft = carried?.draft ?? (0 as DraftRev);
  const doc: Draft<X> = {
    core,
    file,
    name,
    // A new file has nothing to track against.
    mode: s.made.has(file) ? "direct" : s.deps.policy.modeOf(file),
    proposal,
    stamp,
    actor: s.actor,
    baseVersion: from,
    committed: null,
    base,
    state: base,
    draft,
    opened: draft,
    nextOp: 1,
    entries: [],
    history: [],
    changedSinceBase: [],
    displaced: [],
    refusals: [],
  };
  s.docs.set(file, doc);
  if (from !== head.version) {
    await follow(s, doc);
    doc.opened = doc.draft;
  }
  return doc;
}

const SOMEONE: ToolActor = { principal: "unknown", kind: "person", author: "someone else" };

type Rebased = Extract<JournalEntry, { readonly kind: "rebased" }>;

/** Moves `doc` onto the door's head when it moved past its base, and returns the journal entry the move calls for. */
export async function rebaseOnHead<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X>,
): Promise<Rebased | null> {
  const head = await s.deps.door.head(doc.file);
  const own = doc.committed;
  if (head.version === doc.baseVersion || head.version === own?.version) return null;
  // A person's version over the turn's own commit: that commit becomes the base, and only the entries after it,
  // which it does not hold, are rebased.
  if (own !== null) {
    doc.base = await openVersion(s, doc.core, doc.file, own.version);
    doc.baseVersion = own.version;
    doc.entries = doc.entries.slice(own.entries);
    doc.committed = null;
  }
  const by = head.actor ?? SOMEONE;
  const theirs = await openVersion(s, doc.core, doc.file, head.version);
  const draft = (doc.draft + 1) as DraftRev;
  const out = await doc.core.rebase(doc, theirs, by, applyContext(s, doc, draft));
  const note: PersonChangeNote = { actor: by, version: head.version, blocks: out.blocks };
  if (note.blocks.length > 0) doc.changedSinceBase.push(note);
  doc.history.push({ draft, ...out.history });
  doc.displaced.push(...out.displaced);
  doc.entries = [...out.entries];
  doc.base = theirs;
  doc.baseVersion = head.version;
  doc.state = out.state;
  doc.draft = draft;
  return { kind: "rebased", onto: head.version, by, displaced: out.displaced };
}

/** Rebases the proposal when the door's head moved past its base. */
export async function follow<X extends Parts>(s: KernelState<X>, doc: Draft<X>): Promise<void> {
  const rebased = await rebaseOnHead(s, doc);
  if (rebased !== null) await s.deps.sidecar.appendJournal(doc.proposal, rebased);
}
