// The tool handlers: each binds a manifest to the session of its call's turn, and renders the session's output with the
// one renderer for it. doc.review's, doc.compare's, doc.format's and doc.fill's handlers are built here too, and join
// `tools` when the arm's manifests list them. A handler is given the input as the client sent it: the session
// repairs and parses it, so a host must not parse it first. Exit 0 for applied or a read, 3 for refused, 4 is the
// client's.
import {
  CONTROL_SWITCHES,
  deckSurfaceFor,
  docCompare,
  docFill,
  docFormat,
  docRender,
  docReview,
  pdfSurfaceFor,
  surfaceFor,
  withClosing,
  workbookTable,
  type DocArmSwitches,
  type DocSession,
  type DocSessionDeps,
  type CloseReason,
  type CreateOutput,
  type Refused,
  type TurnStatement,
  type WriteResult,
  type WriteTool,
} from "@agentic-office/contracts";
import {
  renderBareRefusal,
  renderCheckReport,
  renderCompare,
  renderDocuments,
  renderFinishResult,
  renderRefusal,
  renderRevisionList,
  renderWriteResult,
} from "@agentic-office/contracts/results";
import { renderOutline, renderProjection, renderSearch } from "@agentic-office/contracts/view";
import {
  cachedConverter,
  openDeckSession,
  openDocSession,
  openMixedSession,
  openPdfSession,
  openSheetSession,
  type DeckSession,
  type HeldFormat,
  type MixedSession,
  type PdfSession,
  type SheetSession,
} from "@agentic-office/service/engine";
import type { CallId, SessionId, ToolActor, TurnId } from "@agentic-office/ids";
import { DECK_RUNS, type DeckHost } from "./deck-runs.ts";
import { formatRun, mixedHandler, type RunOf } from "./mixed-runs.ts";
import { PDF_RUNS, type PdfHost } from "./pdf-runs.ts";
import { renderedResult } from "./render-runs.ts";
import { SHEET_RUNS, type SheetHost } from "./sheet-runs.ts";
import type {
  CallRenderer,
  ToolCallContext,
  ToolHandler,
  ToolManifest,
  ToolResult,
  Unknown,
} from "@agentic-office/tools";

/** About the most one result holds (ReadInput). */
const BUDGET = 16_000;

type Exit = ToolResult<unknown>["exit"];
type Tool = ToolManifest["name"];
const isRefused = (x: object): x is Refused => "outcome" in x && x.outcome === "refused";
const result = (output: unknown, text: string, exit: Exit): ToolResult<unknown> => ({
  output,
  text,
  exit,
});

/** A call's context, and whether its arm renders a refusal bare. */
interface View {
  readonly ctx: ToolCallContext;
  readonly bare: boolean;
}
type Run = (s: DocSession, input: unknown, v: View) => Promise<ToolResult<unknown>>;

/** A bare refusal's text is its first line, its code and its END line; its output is the same either way. */
function refused(r: Refused, tool: Tool, v: View): ToolResult<unknown> {
  const text = v.bare ? renderBareRefusal(r, tool) : renderRefusal(r, tool, BUDGET, v.ctx.render);
  return result(r, text, 3);
}

function written(out: WriteResult, tool: Tool, v: View): ToolResult<unknown> {
  if (out.outcome === "refused") return refused(out, tool, v);
  return result(
    out,
    renderWriteResult(out, tool, BUDGET, v.ctx.render),
    out.outcome === "applied" ? 0 : 3,
  );
}

function writer(tool: WriteTool): Run {
  return async (s, input, v) => written(await s.write(tool, input, v.ctx.call), tool, v);
}

const compare: Run = async (s, input, v) => {
  const out = await s.compare(input, v.ctx.call);
  return isRefused(out)
    ? refused(out, "doc.compare", v)
    : result(out, renderCompare(out, BUDGET, v.ctx.render), 0);
};

/** doc.create's result: what was made and how to write it, then its first read, the outline. */
function createdText(out: CreateOutput, render: CallRenderer): string {
  return [
    `CREATED doc.create · "${out.doc}" · a new file · draft ${out.outline.header.draft}`,
    "writes: direct, not tracked, for the rest of this turn: the file is new",
    `page: ${out.page === "a4" ? "A4" : "US Letter"} · styles: ${out.styles.join(", ")}`,
    `empty: {${out.empty}} [Normal] is the file's one paragraph: insert after {${out.empty}}; the empty paragraph goes when you do`,
    renderOutline(out.outline, BUDGET, render),
  ].join("\n");
}

const RUNS: Readonly<Record<string, Run>> = {
  "doc.create": async (s, input, v) => {
    const out = await s.create(input, v.ctx.call);
    return isRefused(out)
      ? refused(out, "doc.create", v)
      : result(out, createdText(out, v.ctx.render), 0);
  },
  "doc.outline": async (s, input, v) => {
    const out = await s.outline(input, v.ctx.call);
    if (isRefused(out)) return refused(out, "doc.outline", v);
    if ("documents" in out) return result(out, renderDocuments(out.documents), 0);
    return result(out, renderOutline(out, BUDGET, v.ctx.render), 0);
  },
  "doc.read": async (s, input, v) => {
    const out = await s.read(input, v.ctx.call);
    return isRefused(out)
      ? refused(out, "doc.read", v)
      : result(out, renderProjection(out.projection, v.ctx.render), 0);
  },
  "doc.search": async (s, input, v) => {
    const out = await s.search(input, v.ctx.call);
    return isRefused(out)
      ? refused(out, "doc.search", v)
      : result(out, renderSearch(out, BUDGET, v.ctx.render), 0);
  },
  "doc.edit": writer("doc.edit"),
  "doc.insert": writer("doc.insert"),
  "doc.delete": writer("doc.delete"),
  "doc.format": writer("doc.format"),
  "doc.revert": writer("doc.revert"),
  "doc.review": async (s, input, v) => {
    const out = await s.review(input, v.ctx.call);
    if ("revisions" in out && !("outcome" in out))
      return result(out, renderRevisionList(out, BUDGET), 0);
    return written(out, "doc.review", v);
  },
  "doc.comment": writer("doc.comment"),
  "doc.fill": writer("doc.fill"),
  "doc.check": async (s, input, v) => {
    const out = await s.check(input, v.ctx.call);
    return isRefused(out)
      ? refused(out, "doc.check", v)
      : result(out, renderCheckReport(out, BUDGET, v.ctx.render), 0);
  },
  "doc.compare": compare,
  "doc.render": async (s, input, v) => {
    const out = await s.render(input, v.ctx.call, { images: v.ctx.images === true });
    return isRefused(out) ? refused(out, "doc.render", v) : renderedResult(out, v.ctx.render);
  },
  "doc.finish": async (s, input, v) => {
    const out = await s.finish(input, v.ctx.call);
    return result(out, renderFinishResult(out, BUDGET, v.ctx.render), out.accepted ? 0 : 3);
  },
};

/** What every turn's session answers, a document's or a workbook's. */
export type TurnSession = Pick<DocSession, "turnCheck" | "closeTurn" | "clientUnknown" | "drafts">;

export interface DocTool {
  readonly manifest: ToolManifest;
  readonly handler: ToolHandler<unknown, unknown>;
}
export interface DocTools {
  /** The engine's table of the host's formats in its order, with doc.finish's schema of the policy's closing. */
  readonly tools: readonly DocTool[];
  /** doc.review, bound whether or not the arm serves it. */
  readonly review: DocTool;
  /** doc.format, bound the same way. */
  readonly format: DocTool;
  /** doc.fill, bound the same way. */
  readonly fill: DocTool;
  /** doc.render, which `tools` serves last when the sessions have a converter; null without one. */
  readonly render: DocTool | null;
  /** The session of one turn, opened on its first call. A workbook host serves no Word session. */
  session(session: SessionId, turn: TurnId, actor: ToolActor): DocSession;
  /** A workbook host's session of one turn: a workbook-only host's, or the workbook doors of a session of several. */
  sheetSession(session: SessionId, turn: TurnId, actor: ToolActor): SheetSession;
  /** A deck host's session of one turn: a deck-only host's, or the deck doors of a session of several formats. */
  deckSession(session: SessionId, turn: TurnId, actor: ToolActor): DeckSession;
  /** A PDF host's session of one turn: a PDF-only host's, or the PDF doors of a session of several formats. */
  pdfSession(session: SessionId, turn: TurnId, actor: ToolActor): PdfSession;
  /** The open session of a turn, or null when the turn made no document call. */
  find(session: SessionId, turn: TurnId): TurnSession | null;
  /** Closes a turn's session; null when the turn made no document call. */
  close(session: SessionId, turn: TurnId, why: CloseReason): Promise<TurnStatement | null>;
  /** The client reported an UNKNOWN for this call. */
  clientUnknown(
    session: SessionId,
    turn: TurnId,
    call: CallId,
    cause: Unknown["cause"],
  ): Promise<void>;
}

/**
 * doc.compare bound to the sessions of `tools`, whether or not the arm serves it.
 */
export function compareTool(tools: DocTools): DocTool {
  return {
    manifest: docCompare,
    handler: (input, ctx) =>
      compare(tools.session(ctx.session, ctx.turn, ctx.actor), input, { ctx, bare: false }),
  };
}

/** The session of one turn in `map`, opened on its first call. */
function opened<T>(map: Map<string, T>, key: string, open: () => T): T {
  const hit = map.get(key);
  if (hit !== undefined) return hit;
  const made = open();
  map.set(key, made);
  return made;
}

/**
 * `switches` are the arm's: the value deps.policy.docArm returns for each document of this host. They choose the
 * manifests served and how a refusal renders; the session reads them through the policy. A host given `sheet` serves
 * workbooks: the nine workbook tools, the shared three and doc.create; one given `deck` serves decks, and a deck-only
 * one doc.create for a deck; one given `pdf` serves PDFs. A set of several formats, a PDF's, a deck's or `sheet.set`
 * "docx+xlsx", is served as one session over every core (session/mixed.ts).
 */
export function createDocTools(
  given: DocSessionDeps,
  switches: DocArmSwitches = CONTROL_SWITCHES,
  sheet: SheetHost | null = null,
  deck: DeckHost | null = null,
  pdf: PdfHost | null = null,
): DocTools {
  // One cache per host, so a second look at an unchanged draft converts nothing.
  const deps: DocSessionDeps =
    given.converter === undefined
      ? given
      : { ...given, converter: cachedConverter(given.converter) };
  const set = pdf?.set ?? deck?.set ?? sheet?.set ?? (sheet === null ? "docx" : "xlsx");
  const formats = set.split("+") as HeldFormat[];
  const several = formats.length > 1;
  const sessions = new Map<string, DocSession>();
  const sheets = new Map<string, SheetSession>();
  const decks = new Map<string, DeckSession>();
  const pdfs = new Map<string, PdfSession>();
  const mixed = new Map<string, MixedSession>();
  const key = (session: SessionId, turn: TurnId): string => `${session}|${turn}`;
  const find = (session: SessionId, turn: TurnId): TurnSession | null =>
    mixed.get(key(session, turn))?.turn ??
    sessions.get(key(session, turn)) ??
    sheets.get(key(session, turn)) ??
    decks.get(key(session, turn)) ??
    pdfs.get(key(session, turn)) ??
    null;
  const all = (s: SessionId, turn: TurnId, actor: ToolActor): MixedSession =>
    opened(mixed, key(s, turn), () => openMixedSession(deps, formats, s, turn, actor));
  const session = (s: SessionId, turn: TurnId, actor: ToolActor): DocSession =>
    (several ? all(s, turn, actor).doc : null) ??
    opened(sessions, key(s, turn), () => openDocSession(deps, s, turn, actor));
  const sheetSession = (s: SessionId, turn: TurnId, actor: ToolActor): SheetSession =>
    (several ? all(s, turn, actor).sheet : null) ??
    opened(sheets, key(s, turn), () => openSheetSession(deps, s, turn, actor));
  const deckSession = (s: SessionId, turn: TurnId, actor: ToolActor): DeckSession =>
    (several ? all(s, turn, actor).deck : null) ??
    opened(decks, key(s, turn), () => openDeckSession(deps, s, turn, actor));
  const pdfSession = (s: SessionId, turn: TurnId, actor: ToolActor): PdfSession =>
    (several ? all(s, turn, actor).pdf : null) ??
    opened(pdfs, key(s, turn), () => openPdfSession(deps, s, turn, actor));
  const bare = switches.refusals === "bare";
  const bind = (manifest: ToolManifest): DocTool => {
    const run = RUNS[manifest.name];
    if (run === undefined) throw new Error(`no handler for ${manifest.name}`);
    return {
      manifest,
      handler: (input, ctx) => run(session(ctx.session, ctx.turn, ctx.actor), input, { ctx, bare }),
    };
  };
  const bindSheet = (manifest: ToolManifest): DocTool => {
    const run = SHEET_RUNS[manifest.name];
    if (run === undefined) throw new Error(`no workbook handler for ${manifest.name}`);
    return {
      manifest,
      handler: (input, ctx) => run(sheetSession(ctx.session, ctx.turn, ctx.actor), input, ctx),
    };
  };
  const bindDeck = (manifest: ToolManifest): DocTool => {
    const run = DECK_RUNS[manifest.name];
    if (run === undefined) throw new Error(`no deck handler for ${manifest.name}`);
    return {
      manifest,
      handler: (input, ctx) => run(deckSession(ctx.session, ctx.turn, ctx.actor), input, ctx),
    };
  };
  const bindPdf = (manifest: ToolManifest): DocTool => {
    const run = PDF_RUNS[manifest.name];
    if (run === undefined) throw new Error(`no PDF handler for ${manifest.name}`);
    return {
      manifest,
      handler: (input, ctx) => run(pdfSession(ctx.session, ctx.turn, ctx.actor), input, ctx),
    };
  };
  // A session of several formats: each tool goes to the doors of the file it names (mixed-runs.ts).
  const runOf: RunOf = (format, name, m) => {
    if (format !== "docx") return formatRun(format, name, m);
    const run = RUNS[name];
    const doors = m.doc;
    return run === undefined || doors === null
      ? undefined
      : (input, ctx) => run(doors, input, { ctx, bare });
  };
  const bindMixed = (manifest: ToolManifest): DocTool => ({
    manifest,
    handler: mixedHandler(
      manifest.name,
      (ctx) => all(ctx.session, ctx.turn, ctx.actor),
      runOf,
      (r, ctx) => refused(r, manifest.name, { ctx, bare }),
    ),
  });
  const closing = (manifests: readonly ToolManifest[]): readonly ToolManifest[] =>
    withClosing(manifests, deps.policy.closing ?? "stated");
  const served = (): readonly DocTool[] => {
    if (pdf !== null)
      return closing(pdfSurfaceFor(pdf.set, pdf.view, pdf.arm).manifests).map(
        several ? bindMixed : bindPdf,
      );
    if (deck !== null)
      return closing(deckSurfaceFor(deck.set, deck.view, deck.arm).manifests).map(
        several ? bindMixed : bindDeck,
      );
    if (sheet !== null)
      return closing(workbookTable(sheet.set ?? "xlsx")).map(several ? bindMixed : bindSheet);
    return closing(surfaceFor(switches).manifests).map(bind);
  };
  // Every host but a PDF's serves doc.render when its sessions have a converter, after the arm's tools.
  const render =
    deps.converter === undefined || pdf !== null
      ? null
      : several
        ? bindMixed(docRender)
        : deck !== null
          ? bindDeck(docRender)
          : sheet !== null
            ? bindSheet(docRender)
            : bind(docRender);
  return {
    tools: render === null ? served() : [...served(), render],
    render,
    sheetSession,
    deckSession,
    pdfSession,
    review: bind(docReview),
    format: bind(docFormat),
    fill: bind(docFill),
    session,
    find,
    close: async (s, turn, why) => (await find(s, turn)?.closeTurn(why)) ?? null,
    clientUnknown: async (s, turn, call, cause) => {
      await find(s, turn)?.clientUnknown(call, cause);
    },
  };
}
