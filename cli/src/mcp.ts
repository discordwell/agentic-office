// ao mcp: a stdio MCP server over the files a client names, in one process. new, open, save, undo, look and close
// serve a Word file's, a workbook's, a deck's and a PDF's folder as the command line does, with its switches, find
// searches a deck, bring brings other copies' changes into a Word file, and check compares a file with the file as it
// was, in a process of its own; look and a deck's save answer with their drawings as images (carried.ts). mcp-serve.ts
// lists the tools and hands each call here. A workbook's save runs in a process of its own, as on the command line
// (going.ts): a call answers by its limit, the save goes on, and the next call on the workbook waits for it and gives
// its receipt first.
import { heard } from "@agentic-office/service/ao";
import type { McpAnswer, McpService } from "@agentic-office/tools/mcp";
import { aoBring } from "./bring.ts";
import { answerOf } from "./carried.ts";
import { findWords } from "./find.ts";
import { checkApart } from "./check/apart.ts";
import { aoCheck } from "./check/check.ts";
import { deckLook } from "./deck/look.ts";
import { deckLookAt } from "./deck/look-at.ts";
import { deckNear } from "./deck/near.ts";
import { newIn, withStore } from "./cli.ts";
import { deckUndo } from "./deck/undo.ts";
import { deckClose, deckOpen, deckSave } from "./deck/verbs.ts";
import { endedCall } from "./ended.ts";
import { earlier, goingSave, WAITS_FOR_SAVE, wentOn } from "./going.ts";
import { guideAsked } from "./guide-asked.ts";
import { limitOf, settled, type Limit } from "./limit.ts";
import { isFileVerb, taken, withPath, type FileVerb } from "./mcp-args.ts";
import {
  BringInput,
  CheckInput,
  CloseInput,
  FindInput,
  LookInput,
  MCP_FACE,
  NewInput,
  OpenInput,
  PathInput,
  SaveInput,
} from "./mcp-tools.ts";
import { documentOf, pathsOf } from "@agentic-office/host/state";
import { oldRefused } from "./old-forms.ts";
import { pageLook } from "./page-look.ts";
import { pdfUndo } from "./pdf/undo.ts";
import { pdfClose, pdfOpen, pdfSave } from "./pdf/verbs.ts";
import { aoUndo } from "./undo.ts";
import { seen } from "./unseen.ts";
import { withDrawnOut } from "./scratch-drawn.ts";
import { shellsApart } from "./shell-folder.ts";
import { aoClose, aoOpen, aoSave, type Asked, type Said } from "./verbs.ts";
import { pagesOf, xlsxLook } from "./xlsx/look.ts";
import { xlsxClose, xlsxOpen, xlsxSave, xlsxUndo } from "./xlsx/verbs.ts";

export { AO_INSTRUCTIONS } from "./mcp-tools.ts";

const said = answerOf;
/** Each format is served by its folder, as the command line serves it. */
const isPdf = (path: string): boolean => /\.pdf$/iu.test(path);
const isDeck = (path: string): boolean => /\.pptx$/iu.test(path);
const isBook = (path: string): boolean => /\.xls[xm]$/iu.test(path);

/** The verbs that work on a file through its folder. */
type StoredVerb = Exclude<FileVerb, "find" | "new" | "check">;

const answer = (text: string): McpAnswer => ({ text, isError: true });

export interface AoServer {
  readonly service: McpService;
  /** Waits for the work a call the limit cut left, as each call's answer does. */
  close(): Promise<void>;
}

/**
 * `command`: ao as a command, which runs a workbook's save in a process of its own, as `ao mcp` does; null, as for a
 * server in a test's own process, saves a workbook in this process.
 */
export function aoServer(
  env: NodeJS.ProcessEnv,
  command: readonly string[] | null = null,
): AoServer {
  const apart = shellsApart(env);
  const openFile = async (o: OpenInput): Promise<McpAnswer> => {
    const { path, fresh = false } = o;
    const form = guideAsked(env);
    if ("refused" in form) return answer(form.refused);
    const asked = { ...askedOf(o), ...form };
    if (isPdf(path)) return said(await pdfOpen(path, asked, fresh, env));
    if (isDeck(path)) return said(await deckOpen(path, asked, fresh, env));
    if (isBook(path)) return said(await xlsxOpen(path, asked, fresh, env));
    return said(await aoOpen(path, asked, fresh, { env, limit: limitOf(env) }));
  };
  const service: McpService = {
    ...MCP_FACE,
    async call(name, given) {
      if (!isFileVerb(name)) return answer(`ao: no tool ${name}`);
      const named = withPath(name, given);
      if ("refused" in named) return answer(named.refused);
      const { args } = named;
      const path = typeof args["path"] === "string" && args["path"] !== "" ? args["path"] : null;
      const ended = path === null ? null : await endedCall(path);
      try {
        // A save or an undo is marked while it runs, by withStore.
        const a = await fileCall(name, args);
        return ended === null ? a : { ...a, text: `${ended}\n\n${a.text}` };
      } catch (error) {
        return answer(
          `ao: ${name} failed: ${error instanceof Error ? error.message : String(error)}`,
        );
      } finally {
        // The work a call the limit cut left ends by the limit; the answer waits for it, so nothing the call started
        // runs on in the server and the next call meets no file half written.
        await settled();
      }
    },
  };
  const lookAt = async (args: Readonly<Record<string, unknown>>): Promise<McpAnswer> => {
    const look = taken("look", LookInput, args);
    if ("refused" in look) return answer(look.refused);
    const { path, out = null, sheet, pages, zoom, clean, range, near, in: within } = look.data;
    const drew = (s: Said): McpAnswer => said(withDrawnOut(path, out, s));
    if (near !== undefined && within !== undefined)
      return answer("ao: near draws nothing, so it takes no in");
    if (near !== undefined)
      return isDeck(path)
        ? said(await deckNear(path, env, { near: near.toString(), pages }))
        : answer(`ao: near lists a deck's pieces, and ${path} is not one`);
    if (isBook(path))
      return drew(
        await xlsxLook(path, out, env, { sheet, range, pages, zoom: zoom?.toString(), in: within }),
      );
    if (sheet !== undefined)
      return answer(`ao: sheet draws one sheet of a workbook, and ${path} is not one`);
    const some = pages !== undefined || zoom !== undefined || range !== undefined;
    if (isDeck(path) && some)
      return drew(await deckLookAt(path, out, env, { pages, zoom: zoom?.toString(), range, in: within }));
    if (range !== undefined)
      return answer(`ao: range draws a part of a workbook or a deck, and ${path} is neither`);
    if (isDeck(path)) return drew(await deckLook(path, out, env, limitOf(env), within));
    if (pages !== undefined && pagesOf(pages) === null)
      return answer(`ao: pages "${pages}": write pages as 3, 3-5 or 1,4`);
    const ask = { pages, zoom: zoom?.toString(), clean, in: within };
    return drew(await pageLook(path, out, env, ask, limitOf(env)));
  };
  /** A verb on a file as the command line runs it, within a host's store (withStore); a call with no path goes on. */
  const fileCall = async (
    name: FileVerb,
    args: Readonly<Record<string, unknown>>,
  ): Promise<McpAnswer> => {
    if (name === "find") return findIn(args);
    if (name === "new") return newFile(args, env);
    if (name === "check") return checkFile(args, env, command);
    const given = typeof args["path"] === "string" ? args["path"] : null;
    if (given === null || given === "") return verbCall(name, args);
    // A document's folder, `<file>.ao`, given as the path stands for its document.
    const path = documentOf(given);
    const old = oldRefused(path);
    if (old !== null) return answer(old);
    if (command !== null && isBook(path) && WAITS_FOR_SAVE.has(name))
      return bookCall(name, path, args, command);
    return stored(name, path, args);
  };
  /**
   * A workbook's verb once the save an earlier call left going has ended, its receipt first, or that it still goes on;
   * a save in a process of its own, which goes on past the call's limit.
   */
  const bookCall = async (
    name: StoredVerb,
    path: string,
    args: Readonly<Record<string, unknown>>,
    command: readonly string[],
  ): Promise<McpAnswer> => {
    const limit = limitOf(env);
    const before = await earlier(path, limit);
    if (before?.going === true) return said(before.said);
    const now =
      name === "save"
        ? await savedApart({ ...args, path }, limit, command)
        : await stored(name, path, args);
    if (before === null) return now;
    const isError = now.isError || before.said.exit === 2;
    return { ...now, text: wentOn(before.said, now.text), isError };
  };
  const savedApart = async (
    args: Readonly<Record<string, unknown>>,
    limit: Limit,
    command: readonly string[],
  ): Promise<McpAnswer> => {
    const saving = taken("save", SaveInput, args);
    if ("refused" in saving) return answer(saving.refused);
    const { path, close = false, track = false, author, original } = saving.data;
    const flags = [
      ...(close ? ["--close"] : []),
      ...(track ? ["--track"] : []),
      ...(author === undefined ? [] : ["--author", author]),
      ...(original === undefined ? [] : [`--original=${original}`]),
    ];
    return said(await goingSave(["save", path, ...flags], path, apart, limit, command));
  };
  /** A verb on a file in this process, within a host's store (withStore). */
  const stored = async (
    name: StoredVerb,
    path: string,
    args: Readonly<Record<string, unknown>>,
  ): Promise<McpAnswer> => {
    const box: { answer?: McpAnswer } = {};
    const s = await withStore(
      name,
      path,
      async () => {
        box.answer = await verbCall(name, { ...args, path });
        return { exit: box.answer.isError ? 2 : 0, text: box.answer.text };
      },
      env,
      { anew: name === "open" && args["fresh"] === true, original: originalIn(args) },
    );
    if ((box.answer?.images ?? []).length > 0) seen(pathsOf(path));
    // No answer of the verb's: the host's store refused the save, and withStore's words are the answer.
    return box.answer === undefined ? said(s) : { ...box.answer, text: s.text };
  };
  const verbCall = async (
    name: StoredVerb,
    args: Readonly<Record<string, unknown>>,
  ): Promise<McpAnswer> => {
    if (name === "close") return closeFile(args, env);
    if (name === "look") return lookAt(args);
    if (name === "bring") {
      const bring = taken("bring", BringInput, args);
      if ("refused" in bring) return answer(bring.refused);
      const { path, copies, only = [] } = bring.data;
      return said(await aoBring(path, copies, only, null, env));
    }
    if (name === "open") {
      const opened = taken("open", OpenInput, args);
      return "refused" in opened ? answer(opened.refused) : openFile(opened.data);
    }
    if (name === "save") {
      const saving = taken("save", SaveInput, args);
      return "refused" in saving ? answer(saving.refused) : saveFile(saving.data);
    }
    const undone = taken("undo", PathInput, args);
    if ("refused" in undone) return answer(undone.refused);
    const { path } = undone.data;
    if (isPdf(path)) return said(await pdfUndo(path, env));
    if (isDeck(path)) return said(await deckUndo(path, env));
    if (isBook(path)) return said(await xlsxUndo(path));
    return said(await aoUndo(path, { env, limit: limitOf(env) }));
  };
  const saveFile = async (s: SaveInput): Promise<McpAnswer> => {
    const { path, close = false } = s;
    const asked = askedOf(s);
    if (isPdf(path)) return said(await pdfSave(path, asked.author, env, close));
    if (isDeck(path)) return said(await deckSave(path, asked.author, env, close));
    if (isBook(path)) return said(await xlsxSave(path, asked.author, env, close));
    return said(await aoSave(path, asked, close));
  };
  const call: McpService["call"] = (name, given, tell = () => {}) =>
    heard(tell, () => service.call(name, given));
  return { service: { ...service, call }, close: settled };
}

/** The name a save or a close leaves the original under; one of another kind is refused as the verb reads its arguments. */
function originalIn({ original }: Readonly<Record<string, unknown>>): string | undefined {
  return typeof original === "string" && original.trim() !== "" ? original.trim() : undefined;
}

const askedOf = (o: {
  readonly track?: boolean | undefined;
  readonly author?: string | undefined;
}): Asked => ({ track: o.track ?? false, author: o.author ?? null });

async function newFile(
  args: Readonly<Record<string, unknown>>,
  env: NodeJS.ProcessEnv,
): Promise<McpAnswer> {
  const made = taken("new", NewInput, args);
  if ("refused" in made) return answer(made.refused);
  const { path, like = null, from = [] } = made.data;
  const form = guideAsked(env);
  if ("refused" in form) return answer(form.refused);
  const asked = { ...askedOf(made.data), ...form };
  return said(await newIn(path, like, asked, env, typeof from === "string" ? [from] : from));
}

async function closeFile(
  args: Readonly<Record<string, unknown>>,
  env: NodeJS.ProcessEnv,
): Promise<McpAnswer> {
  const close = taken("close", CloseInput, args);
  if ("refused" in close) return answer(close.refused);
  const { path, discard = false } = close.data;
  if (isPdf(path)) return said(await pdfClose(path, discard, env));
  if (isDeck(path)) return said(await deckClose(path, discard, env));
  if (isBook(path)) return said(await xlsxClose(path, discard, env));
  return said(await aoClose(path, discard, env));
}

async function findIn(args: Readonly<Record<string, unknown>>): Promise<McpAnswer> {
  const find = taken("find", FindInput, args);
  if ("refused" in find) return answer(find.refused);
  return said(await findWords(find.data.path, find.data.words));
}

async function checkFile(args: Readonly<Record<string, unknown>>, env: NodeJS.ProcessEnv, command: readonly string[] | null): Promise<McpAnswer> {
  const check = taken("check", CheckInput, args);
  if ("refused" in check) return answer(check.refused);
  const { against = null, values = false } = check.data;
  const [file, limit] = [documentOf(check.data.path), limitOf(env)];
  if (command === null) return said(await aoCheck(file, { against, values }, env, limit));
  const given = [...(against === null ? [] : ["--against", against]), ...(values ? ["--values"] : [])];
  return said(await checkApart(["check", file, ...given], { file, against }, env, limit, command));
}
