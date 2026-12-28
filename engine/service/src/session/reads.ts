// The outline, the read and the check through the session: the input repaired and parsed, every anchor checked against
// the draft, and every fact sent with a source naming the file, the version and the anchor.
import {
  CheckInputSchema,
  OutlineInputSchema,
  ReadInputSchema,
  type CheckReport,
  type DocSummary,
  type OpenDocument,
  type OutlineOutput,
  type Projection,
  type ReadOutput,
  type RefusalReason,
  type Refused,
} from "@agentic-office/contracts";
import { giveWay, inTurns } from "@agentic-office/contracts/turns";
import type { AnchorId, CallId, FileId } from "@agentic-office/types";
import { bindAnchors } from "../core/anchors/index.ts";
import { claimsResult } from "../core/checks/index.ts";
import { showsMarks } from "../core/marks/index.ts";
import { openPackage, Unopened } from "../core/opc/index.ts";
import { keptSteps } from "../core/kept.ts";
import { DEFAULT_LIMIT, outlineSteps, project, projectSteps, RESULT_CHARS, viewOf, viewSteps } from "../core/projection/index.ts";
import { viewParts } from "../core/projection/policy.ts";
import { headerOf } from "../core/projection/project.ts";
import { liveAnchor } from "./docx/anchors.ts";
import { checkReport, viewContext } from "./docx/checks.ts";
import type { WordDoc, WordKernel } from "./docx/types.ts";
import { documents, draftOf, resolveDoc } from "./kernel/docs.ts";
import { parseInput, type WireSchema } from "./kernel/input.ts";
import { refuse } from "./kernel/refuse.ts";
import { ledgerOf } from "./kernel/state.ts";

type Tool = Refused["turn"]["openRefusals"][number]["tool"];
type SourceAnchor = ReadOutput["sources"][number];
const READ_MAX = 200;

function version(doc: WordDoc): string {
  return doc.draft === doc.opened ? doc.baseVersion : `${doc.baseVersion}#draft${doc.draft}`;
}

function sources(doc: WordDoc, anchors: readonly AnchorId[]): SourceAnchor[] {
  return [...new Set(anchors)].map((anchor) => ({
    type: "document",
    file: doc.file,
    version: version(doc),
    anchor,
  }));
}

/** An anchor a read names, or why it cannot be read. */
function anchorAt(
  doc: WordDoc,
  text: string | undefined,
): { ok: true; anchor: AnchorId | undefined } | { ok: false; reason: RefusalReason } {
  return text === undefined ? { ok: true, anchor: undefined } : liveAnchor(doc.state.doc, text);
}

interface Opened<T> {
  readonly value: T;
  readonly doc: WordDoc;
  /** The input after repairs, which a corrected call starts from. */
  readonly input: Readonly<Record<string, unknown>>;
}

/** Parse, then open the named document's draft; or the refusal. */
async function openFor<T extends { readonly doc?: string }>(
  s: WordKernel,
  tool: Tool,
  schema: WireSchema<T>,
  raw: unknown,
  call: CallId,
): Promise<Opened<T> | Refused> {
  const original =
    typeof raw === "object" && raw !== null ? (raw as Readonly<Record<string, unknown>>) : {};
  s.calls.set(call, { seq: ++s.seq, tool, file: null, key: null });
  const parsed = parseInput(tool, schema, raw);
  if (!parsed.ok)
    return refuse(s, null, call, tool, { code: "invalid_input", issues: parsed.issues }, original);
  const r = await resolveDoc(s, parsed.value.doc);
  if (!r.ok) return refuse(s, null, call, tool, r.reason, original);
  const input = parsed.value as Readonly<Record<string, unknown>>;
  return { value: parsed.value, doc: await draftOf(s, r.file, r.name), input };
}

const isRefused = <T>(x: Opened<T> | Refused): x is Refused => "outcome" in x;

/** The head the door holds, opened with no draft, stamp, proposal or anchors. */
async function headPackage(s: WordKernel, file: FileId): Promise<OpenDocument> {
  const { version } = await s.deps.door.head(file);
  const { bytes } = await s.deps.door.read(file, version);
  const opened = openPackage(bytes, s.deps.limits);
  if (!opened.ok) throw new Unopened(`${file} ${version}`, opened.refusal);
  return opened.doc;
}

/** One line per document. A document no call has named is read at its head, and no draft is opened for it. */
async function summaries(s: WordKernel): Promise<DocSummary[]> {
  const out: DocSummary[] = [];
  for (const d of await documents(s)) {
    const open = s.docs.get(d.file);
    const pkg = open?.state.doc.doc ?? (await headPackage(s, d.file));
    const body = viewOf(pkg).stories.find((x) => x.scope === "body");
    out.push({
      doc: d.name,
      file: d.file,
      blocks: body?.total ?? 0,
      mode: open?.mode ?? s.deps.policy.modeOf(d.file),
      draftOpen: open !== undefined,
    });
  }
  return out;
}

export async function outlineOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
): Promise<OutlineOutput | Refused> {
  const docless = typeof raw === "object" && raw !== null && !("doc" in raw);
  if (docless && (await documents(s)).length > 1) return { documents: await summaries(s) };
  const o = await openFor(s, "doc.outline", OutlineInputSchema, raw, call);
  if (isRefused(o)) return o;
  const from = anchorAt(o.doc, o.value.from);
  if (!from.ok) return refuse(s, o.doc, call, "doc.outline", from.reason, o.input);
  const opts = {
    ...(o.value.depth === undefined ? {} : { depth: o.value.depth }),
    ...(from.anchor === undefined ? {} : { from: from.anchor }),
  };
  const out = await inTurns(outlineSteps(o.doc.state.doc, viewContext(o.doc, s.deps.policy), ledgerOf(s, o.doc), opts));
  return {
    ...out,
    sources: sources(
      o.doc,
      out.headings.map((h) => h.anchor),
    ),
  };
}

export async function readOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
): Promise<ReadOutput | Refused> {
  const o = await openFor(s, "doc.read", ReadInputSchema, raw, call);
  if (isRefused(o)) return o;
  const section = anchorAt(o.doc, o.value.section);
  if (!section.ok) return refuse(s, o.doc, call, "doc.read", section.reason, o.input);
  const from = anchorAt(o.doc, o.value.from);
  if (!from.ok) return refuse(s, o.doc, call, "doc.read", from.reason, o.input);
  const projection = project(
    o.doc.state.doc,
    {
      ...(section.anchor === undefined ? {} : { section: section.anchor }),
      ...(from.anchor === undefined ? {} : { from: from.anchor }),
      scope: o.value.scope ?? "body",
      limit: Math.min(o.value.limit ?? DEFAULT_LIMIT, READ_MAX),
      budgetChars: RESULT_CHARS,
      ...(o.value.grid === true ? { grid: true } : {}),
    },
    viewContext(o.doc, s.deps.policy),
  );
  return {
    projection,
    sources: sources(
      o.doc,
      projection.blocks.map((b) => b.anchor),
    ),
  };
}

export async function storiesOf(s: WordKernel, file: FileId): Promise<readonly Projection[]> {
  const listed = (await documents(s)).find((d) => d.file === file);
  if (listed === undefined) throw new Error(`the session has no document ${file}`);
  const doc = await draftOf(s, file, listed.name);
  const view = viewContext(doc, s.deps.policy);
  const whole = { limit: Number.MAX_SAFE_INTEGER, budgetChars: Number.MAX_SAFE_INTEGER, grid: true } as const;
  const shown = await inTurns(viewSteps(doc.state.doc.doc));
  const bound = bindAnchors(shown, doc.state.doc.anchors);
  const header = headerOf(view);
  const by = [view.viewer.author, viewParts(view).join(), showsMarks(view), ...bound.stories.flatMap((s) => s.anchors)];
  const stories = await inTurns(
    wholeBy(shown, by, function* () {
      const out: Projection[] = [];
      for (const { scope } of shown.stories) out.push(yield* projectSteps(doc.state.doc, { scope, ...whole }, view));
      return out;
    }),
  );
  await giveWay();
  return stories.map((p) => ({ ...p, header }));
}
/** By the draft's view: another session on the same file, whose blocks have the same names, reads the same blocks. */
const wholeBy = keptSteps<readonly Projection[]>();

export async function checkOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
): Promise<CheckReport | Refused> {
  const o = await openFor(s, "doc.check", CheckInputSchema, raw, call);
  if (isRefused(o)) return o;
  const marks = showsMarks(viewContext(o.doc, s.deps.policy));
  return checkReport(o.doc, s.deps, ledgerOf(s, o.doc), claimsResult("none", 0), marks);
}
