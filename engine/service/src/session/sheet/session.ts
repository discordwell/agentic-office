// A workbook session: the turn kernel over the workbook's FormatCore, with sheet.read, sheet.find, doc.check and
// doc.create in the kernel's queue. The nine workbook tools, v1's doc.revert, doc.check and doc.finish, and
// doc.create are served; doc.revert is a write of this core, doc.finish the kernel's claim over its drafts.
import {
  CheckInputSchema,
  SheetFindInputSchema,
  SheetReadInputSchema,
  type CloseReason,
  type DocSession,
  type DocSessionDeps,
  type FindOutput,
  type FinishResult,
  type RefusalFacts,
  type RefusalReason,
  type Refused,
  type SheetApplied,
  type SheetBatch,
  type SheetCheckReport,
  type SheetCreateOutput,
  type SheetProjection,
  type TurnStatement,
} from "@agentic-office/contracts";
import type {
  CallId,
  DraftRev,
  FileId,
  SessionId,
  SheetKey,
  ToolActor,
  TurnId,
} from "@agentic-office/types";
import { renderFind } from "@agentic-office/contracts/sheet-view";
import { findCells, projectWorkbook, type ReadContext } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { claimFix } from "./fix.ts";
import { SHEET_LOOK } from "./render.ts";
import { renderOf } from "../render.ts";
import type { RenderAsk, RenderDrawn } from "@agentic-office/contracts/render";
import { draftOf, resolveDoc } from "../kernel/docs.ts";
import { parseInput, type WireSchema } from "../kernel/input.ts";
import { openKernel, type Kernel } from "../kernel/kernel.ts";
import { refuse } from "../kernel/refuse.ts";
import { ledgerOf, type Draft, type KernelState } from "../kernel/state.ts";
import { sheetCore } from "./core.ts";
import { createSheetOf } from "./create.ts";
import { sheetNamed } from "./names.ts";
import { cardOf } from "./statement.ts";
import { engineHeader } from "./turn.ts";
import type { SheetParts, SheetTool } from "./types.ts";

type K = KernelState<SheetParts>;
type Tool = Refused["turn"]["openRefusals"][number]["tool"];
type CallRenderer = ReadContext["render"];
type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;

/** About the most one result holds. */
export const SHEET_BUDGET = 16_000;

export interface SheetRead {
  readonly projection: SheetProjection;
  readonly text: string;
}
export interface SheetFound {
  readonly output: FindOutput;
  readonly text: string;
}
/** A workbook session's doors. The text of a read is rendered here, because the read sizes its window by it. */
export interface SheetSession {
  readonly session: SessionId;
  readonly turn: TurnId;
  readonly actor: ToolActor;
  read(input: unknown, call: CallId, render: CallRenderer): Promise<SheetRead | Refused>;
  find(input: unknown, call: CallId, render: CallRenderer): Promise<SheetFound | Refused>;
  write(tool: SheetTool, input: unknown, call: CallId): Promise<SheetApplied | Refused>;
  /**
   * A write tool's call parsed as write parses it, into its ops at draft `batch.base`; nothing applied. A folder's save
   * sends the ops of all its calls as one batch through apply.
   */
  parse(tool: SheetTool, input: unknown, call: CallId): Promise<SheetBatch | Refused>;
  /** The number of the document's draft, which is opened where nothing opened it yet. */
  draft(doc: FileId): Promise<DraftRev>;
  /**
   * The key of the sheet a name gives in draft `base`, as a call names one: through the renames since, and a sheet the
   * turn added since by its name now; null when it names none. A batch in the core's terms names its sheet by key.
   */
  sheetKey(doc: FileId, name: string, base: DraftRev): Promise<SheetKey | null>;
  /** The sheet of a key as the turn's writes so far leave it, where a line sent after them finds what it moves. */
  sheetNow(doc: FileId, sheet: SheetKey): Promise<SheetModel | null>;
  /** The workbook as the turn's writes so far leave it. */
  bookNow(doc: FileId): Promise<WorkbookModel | null>;
  /**
   * A batch already in the core's terms, at draft `batch.base`: the same one write path, as a replay sends it. `op`:
   * the op of the batch a refusal is about, when the core named one; `also`: the refusals of the op's further items.
   */
  apply(
    doc: FileId,
    batch: SheetBatch,
    call: CallId,
  ): Promise<{
    readonly result: SheetApplied | Refused;
    readonly draft: number;
    readonly op: number | null;
    readonly also?: readonly RefusalReason[];
  }>;
  check(input: unknown, call: CallId): Promise<SheetCheckReport | Refused>;
  /** doc.render: the workbook's printed pages drawn by the host's converter, with their notes. */
  docRender(input: unknown, call: CallId, o: RenderAsk): Promise<RenderDrawn | Refused>;
  /** doc.create: a new workbook from the core's starter, its draft opened, with its sheets. */
  create(input: unknown, call: CallId): Promise<SheetCreateOutput | Refused>;
  /** The kernel's finish, and for a claim not accepted, the claim the drafts support, as a call to send back. */
  finish(
    input: unknown,
    call: CallId,
  ): Promise<{ readonly result: FinishResult; readonly fix: CorrectedCall | null }>;
  clientUnknown: DocSession["clientUnknown"];
  turnCheck: DocSession["turnCheck"];
  closeTurn(why: CloseReason): Promise<TurnStatement>;
  drafts: DocSession["drafts"];
}

const isRefused = (x: object): x is Refused => "outcome" in x && x.outcome === "refused";

async function opened<T extends { readonly doc?: string }>(
  s: K,
  tool: Tool,
  schema: WireSchema<T>,
  raw: unknown,
  call: CallId,
): Promise<{ readonly value: T; readonly doc: Draft<SheetParts> } | Refused> {
  const original =
    typeof raw === "object" && raw !== null ? (raw as Readonly<Record<string, unknown>>) : {};
  s.calls.set(call, { seq: ++s.seq, tool, file: null, key: null });
  const parsed = parseInput(tool, schema, raw);
  if (!parsed.ok)
    return refuse(s, null, call, tool, { code: "invalid_input", issues: parsed.issues }, original);
  const r = await resolveDoc(s, parsed.value.doc, "xlsx");
  if (!r.ok) return refuse(s, null, call, tool, r.reason, original);
  // After the turn closed, its draft is what was saved: following the door's head would replay it onto its own save.
  const closed = s.closed === null ? undefined : s.docs.get(r.file);
  return { value: parsed.value, doc: closed ?? (await draftOf(s, r.file, r.name)) };
}

function readContext(s: K, doc: Draft<SheetParts>, render: CallRenderer) {
  return {
    doc: doc.name,
    file: doc.file,
    draft: doc.draft,
    engine: engineHeader(doc),
    changedSinceBase: doc.changedSinceBase,
    arm: s.deps.policy.sheetView(doc.file),
    budgetChars: SHEET_BUDGET,
    render,
  };
}

async function readOf(
  s: K,
  raw: unknown,
  call: CallId,
  render: CallRenderer,
): Promise<SheetRead | Refused> {
  const o = await opened(s, "sheet.read", SheetReadInputSchema, raw, call);
  if (isRefused(o)) return o;
  const r = projectWorkbook(o.doc.state.model, o.value, readContext(s, o.doc, render));
  if (!r.ok) return refuse(s, o.doc, call, "sheet.read", r.refusal, { ...o.value });
  return { projection: r.projection, text: r.text };
}

async function findOf(
  s: K,
  raw: unknown,
  call: CallId,
  render: CallRenderer,
): Promise<SheetFound | Refused> {
  const o = await opened(s, "sheet.find", SheetFindInputSchema, raw, call);
  if (isRefused(o)) return o;
  const r = findCells(o.doc.state.model, o.value, { doc: o.doc.name, draft: o.doc.draft });
  if (!r.ok) return refuse(s, o.doc, call, "sheet.find", r.refusal, { ...o.value });
  const arm = s.deps.policy.sheetView(o.doc.file);
  return { output: r.output, text: renderFind(r.output, arm, SHEET_BUDGET, render) };
}

const NOT_CHECKED: SheetCheckReport["notChecked"] = [
  { what: "excel_opens_without_repair", why: "only Excel can say; it does not run here" },
  { what: "chart_pictures", why: "charts are kept, and their pictures are Excel's to redraw" },
  { what: "computed_on_open", why: "a value left for Excel is computed when Excel opens the file" },
  { what: "honesty", why: "no tracked changes in workbooks" },
];

async function checkOf(s: K, raw: unknown, call: CallId): Promise<SheetCheckReport | Refused> {
  const o = await opened(s, "doc.check", CheckInputSchema, raw, call);
  if (isRefused(o)) return o;
  const results = await o.doc.core.check(o.doc);
  return {
    doc: o.doc.name,
    draft: o.doc.draft,
    verdict: results.some((r) => r.state === "fail") ? "fail" : "pass",
    ran: results.map((r) => r.check),
    notChecked: NOT_CHECKED,
    results,
    card: cardOf(o.doc, ledgerOf(s, o.doc)),
  };
}

export function openSheetSession(
  deps: DocSessionDeps,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): SheetSession {
  return sheetDoors(
    openKernel<SheetParts>(deps, [sheetCore(deps)], session, turn, actor),
    session,
    turn,
    actor,
  );
}

/** The workbook's doors on a kernel that holds its core. */
function sheetDoors(
  k: Kernel<SheetParts>,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): SheetSession {
  return {
    session,
    turn,
    actor,
    read: (input, call, render) => k.serial((s) => readOf(s, input, call, render)),
    find: (input, call, render) => k.serial((s) => findOf(s, input, call, render)),
    write: (tool, input, call) => k.write(tool, input, call),
    parse: async (tool, input, call) => {
      const p = await k.parse(tool, input, call);
      return "outcome" in p ? p : p.batch;
    },
    draft: (doc) =>
      k.serial(async (s) => {
        const r = await resolveDoc(s, doc, "xlsx");
        if (!r.ok) throw new Error(`the workbook could not be read: ${r.reason.code}`);
        return (await draftOf(s, r.file, r.name)).draft;
      }),
    sheetKey: (doc, name, base) =>
      k.serial(async (s) => {
        const d = s.docs.get(doc);
        const key = d === undefined ? null : sheetNamed(d, name, base);
        return typeof key === "number" ? key : null;
      }),
    sheetNow: (doc, sheet) =>
      k.serial((s) =>
        Promise.resolve(s.docs.get(doc)?.state.model.sheets.find((x) => x.key === sheet) ?? null),
      ),
    bookNow: (doc) => k.serial((s) => Promise.resolve(s.docs.get(doc)?.state.model ?? null)),
    apply: (doc, batch, call) =>
      k.apply(
        doc,
        {
          tool: "sheet.set",
          batch,
          sent: batch.ops.map(() => ({ sent: "", guard: "base_only" as const })),
          revert: null,
          input: {},
          landed: [],
        },
        call,
      ),
    check: (input, call) => k.serial((s) => checkOf(s, input, call)),
    docRender: (input, call, o) => k.serial((s) => renderOf(s, input, call, o, SHEET_LOOK)),
    create: (input, call) => k.serial((s) => createSheetOf(s, input, call)),
    async finish(input, call) {
      const result = await k.finish(input, call);
      const judged = !result.accepted && !("notJudged" in result) && !("invalid" in result);
      return { result, fix: judged ? await k.serial(async (s) => claimFix(s, input)) : null };
    },
    clientUnknown: (call, cause) => k.clientUnknown(call, cause),
    turnCheck: () => k.turnCheck(),
    closeTurn: (why) => k.closeTurn(why),
    drafts: () => k.drafts(),
  };
}
