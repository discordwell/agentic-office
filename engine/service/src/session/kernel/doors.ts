// The kernel's three doors to the one write path: a write tool's call as the caller sent it, a batch already in the
// format's terms (Word's folder, a test), and the folder's trial, which runs the same checks on a copy of the draft
// and stores nothing. A workbook folder's save parses its calls as write does and sends their ops as one batch.
import type { RefusalReason, Refused } from "@agentic-office/contracts";
import type { CallId, DraftRev, FileId } from "@agentic-office/types";
import { armFile } from "./arm.ts";
import { reopenOn, shut } from "./close.ts";
import { coreForName, coreForTool, kindOfTool } from "./cores.ts";
import { documents, draftOf, rebaseOnHead, resolveDoc } from "./docs.ts";
import { refuse } from "./refuse.ts";
import { attemptRevert, commitRevert, revertBatch } from "./revert.ts";
import type { CoreOf, Draft, KernelState, Parts } from "./state.ts";
import { applyBatch, attemptKept, commit, type Answer, type Applied, type WriteCall } from "./write.ts";

type Input = Readonly<Record<string, unknown>>;
type Tool = WriteCall<Parts>["tool"];
const asInput = (raw: unknown): Input =>
  typeof raw === "object" && raw !== null && !Array.isArray(raw) ? (raw as Input) : {};
const docField = (input: Input): string | undefined =>
  typeof input["doc"] === "string" ? input["doc"] : undefined;

/** The core of the document a call names, or of its tool when it names none the session holds. */
async function coreOfCall<X extends Parts>(
  s: KernelState<X>,
  tool: string,
  doc: string | undefined,
): Promise<CoreOf<X>> {
  if (s.cores.length === 1) return coreForTool(s, tool);
  const named = await resolveDoc(s, doc, kindOfTool(s, tool));
  return named.ok ? coreForName(s, named.name) : coreForTool(s, tool);
}

const batchesAlone = (format: string): TypeError => new TypeError(`a ${format} file takes batches, and no tool's call`);

/** The input repaired and parsed by the wire schema of the core of the document it names, after the repair. */
async function wired<X extends Parts>(
  s: KernelState<X>,
  tool: Tool,
  raw: unknown,
  original: Input,
) {
  const wire = (c: CoreOf<X>) => {
    if (c.wire === undefined) throw batchesAlone(c.format);
    return c.wire(tool, raw, () => armFile(s, raw));
  };
  const core = await coreOfCall(s, tool, docField(original));
  const parsed = await wire(core);
  if (!parsed.ok || s.cores.length === 1) return parsed;
  const again = await coreOfCall(s, tool, parsed.value.doc);
  return again === core ? parsed : wire(again);
}

/** A write tool's call in the format's terms, on its document's draft; nothing applied yet. */
export interface ParsedWrite<X extends Parts> {
  readonly doc: Draft<X>;
  readonly batch: X["batch"];
  readonly w: WriteCall<X>;
}

/**
 * A write tool's call: the input repaired and parsed, and its document opened, as write does before the write path.
 * `opens` false: a trial's, which records no call or refusal and opens no draft.
 */
export async function parseWrite<X extends Parts>(
  s: KernelState<X>,
  tool: Tool,
  raw: unknown,
  call: CallId,
  opens = true,
): Promise<ParsedWrite<X> | Refused> {
  const original = asInput(raw);
  const kind = kindOfTool(s, tool);
  const closed = shut(s);
  if (closed !== null) {
    const named = await resolveDoc(s, docField(original), kind);
    const doc = named.ok ? (s.docs.get(named.file) ?? null) : null;
    return refuse(s, doc, call, tool, closed, original, opens);
  }
  const parsed = await wired(s, tool, raw, original);
  const named = await resolveDoc(s, parsed.ok ? parsed.value.doc : docField(original), kind);
  const doc = !named.ok
    ? null
    : opens
      ? await draftOf(s, named.file, named.name)
      : (s.docs.get(named.file) ?? null);
  const unkeyed = (): void => {
    const key = `${tool}:${JSON.stringify(raw)}`;
    if (opens) s.calls.set(call, { seq: ++s.seq, tool, file: doc?.file ?? null, key });
  };
  if (!parsed.ok) {
    unkeyed();
    const reason: RefusalReason = { code: "invalid_input", issues: parsed.issues };
    return refuse(s, doc, call, tool, reason, original, opens);
  }
  if (!named.ok || doc === null)
    return refuse(
      s,
      null,
      call,
      tool,
      named.ok ? { code: "document_not_found", doc: "", candidates: [] } : named.reason,
      original,
      opens,
    );
  if (doc.core.parse === undefined) throw batchesAlone(doc.core.format);
  const converted = doc.core.parse(tool, parsed.value, doc);
  if (!converted.ok) {
    unkeyed();
    return refuse(s, doc, call, tool, converted.reason, parsed.value, opens);
  }
  const notes = [...parsed.notes, ...converted.notes];
  return { doc, batch: converted.batch, w: { call, tool, original: parsed.value, notes } };
}

/** A write tool's call: the input repaired and parsed, its document opened, then the one write path. */
export async function write<X extends Parts>(
  s: KernelState<X>,
  tool: Tool,
  raw: unknown,
  call: CallId,
): Promise<Applied<X> | Refused> {
  const p = await parseWrite(s, tool, raw, call);
  if ("outcome" in p) return p;
  const ops = p.doc.core.reverts(p.batch);
  const out =
    ops === null
      ? (await applyBatch(s, p.doc, p.batch, p.w)).result
      : await revertBatch(s, p.doc, p.batch, p.w, ops);
  reopenOn(s, out);
  return out;
}

/**
 * A batch already in the format's terms: no repair, the same one write path. `op`: the op of the batch a refusal is
 * about, when the format's apply named one.
 */
export async function applyTyped<X extends Parts>(
  s: KernelState<X>,
  file: FileId,
  batch: X["batch"],
  call: CallId,
): Promise<Answer<X> & { readonly draft: DraftRev }> {
  const listed = (await documents(s)).find((d) => d.file === file);
  const tool = (listed === undefined ? coreForTool(s, "") : coreForName(s, listed.name)).toolOf(
    batch,
  );
  if (listed === undefined) {
    const missing: RefusalReason = { code: "document_not_found", doc: file, candidates: [] };
    const result = await refuse(s, null, call, tool, missing, {});
    return { result, draft: result.draft, op: null };
  }
  const doc = await draftOf(s, file, listed.name);
  const w: WriteCall<X> = { call, tool, original: {}, notes: [] };
  const ops = doc.core.reverts(batch);
  const closed = shut(s);
  const out =
    closed !== null
      ? { result: await refuse(s, doc, call, tool, closed, {}), op: null }
      : ops === null
        ? await applyBatch(s, doc, batch, w)
        : { result: await revertBatch(s, doc, batch, w, ops), op: null };
  reopenOn(s, out.result);
  return { ...out, draft: doc.draft };
}

/** A copy of a draft that a trial may move: its lists and its refusal records are its own. */
function copyOf<X extends Parts>(doc: Draft<X>): Draft<X> {
  return {
    ...doc,
    entries: [...doc.entries],
    history: [...doc.history],
    changedSinceBase: [...doc.changedSinceBase],
    displaced: [...doc.displaced],
    refusals: doc.refusals.map((r) => ({ ...r })),
  };
}

/** One batch of a trial on `copy`: what apply would answer, with the copy moved as apply would move the draft. */
async function tryOne<X extends Parts>(
  s: KernelState<X>,
  copy: Draft<X>,
  batch: X["batch"],
  call: CallId,
): Promise<Applied<X> | Refused> {
  const w: WriteCall<X> = { call, tool: copy.core.toolOf(batch), original: {}, notes: [] };
  const key = copy.core.key(copy.proposal, batch);
  const ops = copy.core.reverts(batch);
  if (ops === null) {
    const tried = await attemptKept(s, copy, batch, call);
    if (tried.ok) return commit(s, copy, w, key, tried);
    return refuse(s, copy, call, w.tool, tried.reason, {}, false);
  }
  const tried = await attemptRevert(s, copy, batch, ops);
  if (tried.ok) return commitRevert(s, copy, w, key, ops, tried);
  return refuse(s, copy, call, w.tool, tried.reason, {}, false);
}

/**
 * The folder's one door: each batch through the write path's checks in order, from the base rule to the effect
 * guard, each on the copy as the batches before it left it. No call, key, journal entry, refusal or draft is stored,
 * so the document's draft must be open already: opening one would store a stamp and a proposal.
 */
export async function trial<X extends Parts>(
  s: KernelState<X>,
  file: FileId,
  batches: readonly X["batch"][],
  call: CallId,
): Promise<readonly (Applied<X> | Refused)[]> {
  const each = (doc: Draft<X> | null, reason: RefusalReason): Promise<Refused[]> =>
    Promise.all(
      batches.map((b) =>
        refuse(s, doc, call, (doc?.core ?? coreForTool(s, "")).toolOf(b), reason, {}, false),
      ),
    );
  const closed = shut(s);
  if (closed !== null) return each(s.docs.get(file) ?? null, closed);
  const listed = (await documents(s)).find((d) => d.file === file);
  if (listed === undefined)
    return each(null, { code: "document_not_found", doc: file, candidates: [] });
  const open = s.docs.get(file);
  if (open === undefined)
    throw new Error(`a trial on ${listed.name} before this turn opened its draft: read it first`);
  // A person's newer version moves the copy alone, as the next call will move the draft, and is not journaled.
  const copy = copyOf(open);
  await rebaseOnHead(s, copy);
  const out: (Applied<X> | Refused)[] = [];
  for (const batch of batches) out.push(await tryOne(s, copy, batch, call));
  return out;
}

/**
 * A write tool's call as the folder's trial tries a batch: parsed as write parses it, then through the write path's
 * checks on a copy of its document's draft, which must be open already. Nothing is stored.
 */
export async function trialWrite<X extends Parts>(
  s: KernelState<X>,
  tool: Tool,
  raw: unknown,
  call: CallId,
): Promise<Applied<X> | Refused> {
  const p = await parseWrite(s, tool, raw, call, false);
  if ("outcome" in p) return p;
  const [out] = await trial(s, p.doc.file, [p.batch], call);
  if (out === undefined) throw new Error("a trial of one batch gave no answer");
  return out;
}
