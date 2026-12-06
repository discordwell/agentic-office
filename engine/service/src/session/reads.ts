// doc.outline, doc.read, doc.search and doc.check through the session: the input repaired and parsed, every anchor
// checked against the draft, and every fact sent with a source naming the file, the version and the anchor.
import {
  CheckInputSchema,
  OutlineInputSchema,
  ReadInputSchema,
  SearchInputSchema,
  type CheckReport,
  type DocSummary,
  type OpenDocument,
  type OutlineOutput,
  type ReadOutput,
  type RefusalReason,
  type Refused,
  type SearchOutput,
} from "@agentic-office/contracts";
import type { AnchorId, CallId, FileId } from "@agentic-office/types";
import { claimsResult } from "../core/checks/index.ts";
import { showsMarks } from "../core/marks/index.ts";
import { openPackage } from "../core/opc/index.ts";
import {
  DEFAULT_LIMIT,
  outline,
  project,
  RESULT_CHARS,
  search,
  viewOf,
} from "../core/projection/index.ts";
import { liveAnchor } from "./docx/anchors.ts";
import { checkReport, viewContext } from "./docx/checks.ts";
import { queryIn } from "./docx/notation.ts";
import { searchedTexts } from "./docx/regex.ts";
import type { WordDoc, WordKernel } from "./docx/types.ts";
import { documents, draftOf, resolveDoc } from "./kernel/docs.ts";
import { parseInput, type WireSchema } from "./kernel/input.ts";
import { refuse } from "./kernel/refuse.ts";
import { ledgerOf } from "./kernel/state.ts";
import { patternRefusal } from "./pattern.ts";

type Tool = Refused["turn"]["openRefusals"][number]["tool"];
type SourceAnchor = ReadOutput["sources"][number];
const READ_MAX = 200;
const SEARCH_LIMIT = 20;
const SEARCH_MAX = 100;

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
export async function openFor<T extends { readonly doc?: string }>(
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

export const isRefused = <T>(x: Opened<T> | Refused): x is Refused => "outcome" in x;

/** The head the door holds, opened with no draft, stamp, proposal or anchors. */
async function headPackage(s: WordKernel, file: FileId): Promise<OpenDocument> {
  const { version } = await s.deps.door.head(file);
  const { bytes } = await s.deps.door.read(file, version);
  const opened = openPackage(bytes, s.deps.limits);
  if (!opened.ok) throw new Error(`${file} ${version} does not open: ${opened.refusal.detail}`);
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
  const out = outline(o.doc.state.doc, viewContext(o.doc, s.deps.policy), ledgerOf(s, o.doc), opts);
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

export async function searchOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
): Promise<SearchOutput | Refused> {
  const o = await openFor(s, "doc.search", SearchInputSchema, raw, call);
  if (isRefused(o)) return o;
  const q = o.value.query;
  const kinds = [q.text, q.regex, q.style].filter((x) => x !== undefined).length;
  if (kinds !== 1)
    return refuse(
      s,
      o.doc,
      call,
      "doc.search",
      {
        code: "invalid_input",
        issues: [
          {
            path: "query",
            problem: `${kinds} of text, regex and style given`,
            expected: "exactly one of text, regex and style",
            didYouMean: null,
          },
        ],
      },
      {},
    );
  const within = anchorAt(o.doc, o.value.within);
  if (!within.ok) return refuse(s, o.doc, call, "doc.search", within.reason, o.input);
  const read = queryIn(q, showsMarks(viewContext(o.doc, s.deps.policy)));
  if (!read.ok) return refuse(s, o.doc, call, "doc.search", read.reason, o.input);
  const runner = s.deps.regex;
  const overrun =
    q.regex === undefined || runner === undefined
      ? null
      : await runner.overrun(
          q.regex,
          searchedTexts(o.doc.state.doc, viewContext(o.doc, s.deps.policy)),
        );
  if (overrun !== null && runner !== undefined)
    return refuse(
      s,
      o.doc,
      call,
      "doc.search",
      { code: "limit_exceeded", limit: "regex_time", max: runner.limitMs, got: overrun },
      o.input,
    );
  let out: SearchOutput;
  try {
    const opts = {
      limit: Math.min(o.value.limit ?? SEARCH_LIMIT, SEARCH_MAX),
      ...(within.anchor === undefined ? {} : { within: within.anchor }),
    };
    out = {
      ...search(o.doc.state.doc, read.query, opts, viewContext(o.doc, s.deps.policy)),
      query: q,
    };
  } catch (error) {
    const bad = patternRefusal(q.regex, error);
    if (bad === null) throw error;
    return refuse(s, o.doc, call, "doc.search", bad, {});
  }
  if (out.within === null && out.total === 0 && out.notSearched.length === 0)
    s.searchedAbsent = true;
  return {
    ...out,
    sources: sources(
      o.doc,
      out.blocks.map((b) => b.anchor),
    ),
  };
}

export async function checkOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
): Promise<CheckReport | Refused> {
  const o = await openFor(s, "doc.check", CheckInputSchema, raw, call);
  if (isRefused(o)) return o;
  const marks = showsMarks(viewContext(o.doc, s.deps.policy));
  return checkReport(o.doc, s.deps.limits, ledgerOf(s, o.doc), claimsResult("none", 0), marks);
}
