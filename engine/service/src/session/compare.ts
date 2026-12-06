// doc.compare through the session: two versions of one document, each a version id the door holds or the turn's
// draft, by default the version the draft started from and the draft. It reads, and writes nothing but the anchor
// map of a version that had none, as opening any version does.
import {
  CompareInputSchema,
  DRAFT_VERSION,
  type ChangeList,
  type ComparedVersion,
  type CompareOutput,
  type CompareRefusal,
  type DocState,
  type RefusalReason,
  type Refused,
  wordAnchorMap,
} from "@agentic-office/contracts";
import type { CallId, VersionId } from "@agentic-office/types";
import { mintInitialAnchors, withCellAnchors } from "../core/anchors/index.ts";
import { compareDocs } from "../core/compare/index.ts";
import { openPackage } from "../core/opc/index.ts";
import type { WordDoc, WordKernel } from "./docx/types.ts";
import { draftOf, resolveDoc } from "./kernel/docs.ts";
import { parseInput } from "./kernel/input.ts";
import { refuse } from "./kernel/refuse.ts";

type Field = "before" | "after";
type SourceAnchor = CompareOutput["sources"][number];
type Opened =
  | { readonly ok: true; readonly state: DocState; readonly version: ComparedVersion }
  | { readonly ok: false; readonly reason: RefusalReason };

const issue = (field: Field, problem: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: field,
      problem,
      expected: `a version id of this document, or "${DRAFT_VERSION}"`,
      didYouMean: DRAFT_VERSION,
    },
  ],
});

/** The draft's version as reads name it: the base, or the base and the draft's number. */
function draftVersion(doc: WordDoc): string {
  return doc.draft === doc.opened ? doc.baseVersion : `${doc.baseVersion}#draft${doc.draft}`;
}

/** A side of the compare: the draft, the draft's base, or a version read through the door with its anchors. */
async function sideOf(s: WordKernel, doc: WordDoc, field: Field, given: string): Promise<Opened> {
  if (given === DRAFT_VERSION)
    return { ok: true, state: doc.state.doc, version: { version: draftVersion(doc), draft: true } };
  if (given === doc.baseVersion)
    return { ok: true, state: doc.base.doc, version: { version: given, draft: false } };
  const version = given as VersionId;
  let bytes: Uint8Array;
  try {
    bytes = (await s.deps.door.read(doc.file, version)).bytes;
  } catch {
    return { ok: false, reason: issue(field, `${doc.name} has no version ${given}`) };
  }
  const opened = openPackage(bytes, s.deps.limits);
  if (!opened.ok)
    return {
      ok: false,
      reason: issue(field, `version ${given} does not open: ${opened.refusal.reason}`),
    };
  const stored = wordAnchorMap(await s.deps.sidecar.anchorMap(version));
  let anchors;
  if (stored !== undefined) anchors = withCellAnchors(opened.doc, stored);
  else {
    anchors = mintInitialAnchors(opened.doc, s.deps.entropy);
    await s.deps.sidecar.putAnchorMap(version, anchors);
  }
  return {
    ok: true,
    state: { doc: opened.doc, anchors },
    version: { version: given, draft: false },
  };
}

function reasonOf(r: CompareRefusal): RefusalReason {
  switch (r.code) {
    case "unsafe_revision_shape":
      return r.anchor === null
        ? issue(
            r.side,
            `a revision in ${r.scope} has a shape that cannot be read safely: ${r.shape}`,
          )
        : { code: "unsafe_revision_shape", anchor: r.anchor, shape: r.shape };
    case "package_refused":
      return issue(r.side, `the version does not open: ${r.refusal.reason}`);
    case "overlaps_foreign_revision":
      return { code: "overlaps_foreign_revision", anchor: r.anchor, revision: r.revision };
    case "core_fault":
      return { code: "core_fault", guard: "post_write_check", id: r.id };
  }
}

/** Each anchor the list names, with the version that holds it. */
function sources(doc: WordDoc, list: ChangeList, before: string, after: string): SourceAnchor[] {
  const out = new Map<string, SourceAnchor>();
  const add = (anchor: string | null, version: string): void => {
    if (anchor !== null)
      out.set(`${version}|${anchor}`, { type: "document", file: doc.file, version, anchor });
  };
  for (const c of list.changes) {
    add(c.before?.anchor ?? null, before);
    add(c.after?.anchor ?? null, after);
  }
  for (const u of list.unwritable) {
    add(u.before, before);
    add(u.after, after);
  }
  return [...out.values()];
}

export async function compareOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
): Promise<CompareOutput | Refused> {
  const original =
    typeof raw === "object" && raw !== null ? (raw as Readonly<Record<string, unknown>>) : {};
  s.calls.set(call, { seq: ++s.seq, tool: "doc.compare", file: null, key: null });
  const parsed = parseInput("doc.compare", CompareInputSchema, raw);
  if (!parsed.ok)
    return refuse(
      s,
      null,
      call,
      "doc.compare",
      { code: "invalid_input", issues: parsed.issues },
      original,
    );
  const named = await resolveDoc(s, parsed.value.doc);
  if (!named.ok) return refuse(s, null, call, "doc.compare", named.reason, original);
  const doc = await draftOf(s, named.file, named.name);
  const before = await sideOf(s, doc, "before", parsed.value.before ?? doc.baseVersion);
  if (!before.ok) return refuse(s, doc, call, "doc.compare", before.reason, original);
  const after = await sideOf(s, doc, "after", parsed.value.after ?? DRAFT_VERSION);
  if (!after.ok) return refuse(s, doc, call, "doc.compare", after.reason, original);
  const out = compareDocs(before.state, after.state);
  if (!out.ok) return refuse(s, doc, call, "doc.compare", reasonOf(out.refusal), original);
  return {
    doc: doc.name,
    file: doc.file,
    before: before.version,
    after: after.version,
    list: out.list,
    sources: sources(doc, out.list, before.version.version, after.version.version),
  };
}
