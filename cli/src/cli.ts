// ao's command line: open, save, look and close on a Word file, a workbook, a deck or a PDF on disk, undo on each, and
// new on a Word file, a workbook or a deck. Plain text out; the exit code is 0 when a command did its work or had none
// to do, 1 when a save wrote less than the folder asks or a close found edits no save took, 2 for usage or a file it
// cannot open.
import { existsSync, mkdirSync, readFileSync, rmSync } from "node:fs";
import { dirname } from "node:path";
import { parseArgs } from "node:util";
import type { AoFormat } from "@agentic-office/runtime/ao";
import { isAnswer } from "./answered.ts";
import { findWords } from "./find.ts";
import { pagesFlag, splitFrom } from "./from-arg.ts";
import { deckLook } from "./deck/look.ts";
import { deckLookAt } from "./deck/look-at.ts";
import { deckNear } from "./deck/near.ts";
import { deckNew } from "./deck/new.ts";
import { deckUndo } from "./deck/undo.ts";
import { deckClose, deckOpen, deckSave } from "./deck/verbs.ts";
import { endedCall, marked } from "./ended.ts";
import { brought, worksFor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { guideAsked } from "./guide-asked.ts";
import { LIMIT_VAR, limitOf, type Limit } from "./limit.ts";
import { above } from "./open-print.ts";
import { pageLook, type PageLookAsk } from "./page-look.ts";
import { pdfNew } from "./pdf/new.ts";
import { pdfUndo } from "./pdf/undo.ts";
import { pdfClose, pdfOpen, pdfSave } from "./pdf/verbs.ts";
import { aoBring } from "./bring.ts";
import { partTold } from "./check/apart.ts";
import { aoCheck } from "./check/check.ts";
import { besideNoted } from "./check/copy-of.ts";
import { watched } from "./check/typed-in-look.ts";
import { aoNew } from "./new.ts";
import { withAccess } from "./no-access.ts";
import { aoPending, type Asked as Due } from "./pending.ts";
import { savedWhole } from "./save-whole.ts";
import { noteSession, sessionId } from "./sessions.ts";
import { documentOf, pathsOf, StateDamaged } from "@agentic-office/host/state";
import type { PathAt } from "./shell-folder.ts";
import { mustOpen, opening } from "./shut-file.ts";
import { twinOpen } from "./twin.ts";
import { aoUndo } from "./undo.ts";
import { noteNew, withGiven } from "./given-file.ts";
import { noteMade, noteRead } from "./unseen.ts";
import { withDrawnOut } from "./scratch-drawn.ts";
import { aoClose, aoOpen, aoSave, type Asked, type Said } from "./verbs.ts";
import { newFrom } from "./new-from.ts";
import { oldRefused } from "./old-forms.ts";
import { AO_VERSION } from "./version.ts";
import { xlsxLook, type XlsxLookAsk } from "./xlsx/look.ts";
import { xlsxClose, xlsxOpen, xlsxSave, xlsxUndo } from "./xlsx/verbs.ts";

export const USAGE: string = [
  "usage: ao open <file>... [--fresh] [--track] [--author <name>]  lay a Word file (.docx), a workbook (.xlsx), a deck (.pptx) or a PDF out as a folder of text files beside it, and print its guide and as much of its text as one answer holds; several files share the answer, their guides first",
  "       ao save <file> [--track] [--author <name>] [--close] [--original <name>]  write the folder's edits into the file, and print the receipt; --close then removes the folder once every line is written; --original as ao close has it",
  "       ao new <file.docx> [--like <other.docx>]              make a new Word file, plain or in the other's styles, page set-up, header and footer with none of its text, and lay it out as open does",
  "       ao new <file.docx> --from <a.docx> <b.docx>... [--like <house.docx>]  join Word files into one in that order, each as it looks or all in the look of one more, on a new page with its own page set-up, headers and page numbers, and say what stays behind and what to write to run them together",
  "       ao new <file.docx> --from <file.pdf>                  make a Word file of a PDF's words, headings, lists, tables and page set-up, and lay it out as open does; it says what it did not carry, a scanned page's words too (no OCR)",
  "       ao new <file.docx> --from <old.doc>                   make a Word file of a .doc, .rtf or .odt, a workbook of an .xls or .ods, a deck of a .ppt or .odp, through LibreOffice, and say what stands in one and not in the other; the old file stays as it is",
  "       ao new <file.xlsx> --from <file.pdf>                  make a workbook of a PDF's tables, a sheet each, one over several pages whole, numbers and dates as values shown as printed, and lay it out as open does; it names each cell it is not sure of and the pages with no table",
  '       ao new <file.xlsx> --from <list.csv> <list.tsv>...    make a workbook of lists in text files, a sheet each, numbers as numbers and codes and unclear dates as the words they are; settings after a ·, "list.csv · dates day first"',
  '       ao new <list.csv> --from "<file.xlsx> · sheet <name>"  make a .csv or .tsv of one sheet, its values in full, or "as shown", and say what a list cannot hold',
  "       ao new <file.xlsx>                                    make a new workbook of one empty sheet, and lay it out as open does",
  "       ao new <file.pptx> [--like <other.pptx>]              make a new deck from ao's starter, or in the look of another deck or a template with none of its words, and lay it out as open does",
  '       ao new <file.pdf> --from <a.pdf> <b.pdf>...           make a PDF of those PDFs\' pages in that order, and lay it out as open does; "a.pdf · pages 1-2, 5" takes some of its pages, so a PDF is split one command a part',
  '       ao new <file.pdf> --from "<talk.pptx> · <settings>"  draw a Word file, workbook or deck as PDF pages through LibreOffice, the settings after ·: a deck as slides, "3 slides a page, lines for notes" (1, 2, 3, 4, 6 or 9; A4 or Letter) or "slides with notes", "hidden slides too"; a workbook\'s visible sheets, a wide one a page wide ("as set" keeps its scale; sheets "A", "B"); a Word file as it prints ("with changes" marks them); PDFs and drawn files join in the order given',
  '       ao new <file.pdf> --from <scan.jpg> <photo.png>...    make a PDF of pictures, a page each in that order, JPEG, PNG or TIFF (each page of a TIFF), upright and whole, among PDFs and drawn files too; "photo.png · A4" or "· Letter" sets the paper. A picture\'s words stay a picture (no OCR)',
  "       ao undo <file>                                       put a file back as it was before its folder's last save, and lay the folder out again",
  "       ao bring <file.docx> <copy.docx>... [--only <words>] [--author <name>]  bring other copies' tracked changes and comments into a Word file, each under its own author and date, and print the receipt; --only brings just the changes and comments whose words hold these, or where none does, those in the paragraphs that do; a change set aside in a clash is a comment under <name> that says it",
  "       ao bring <file.pdf> <copy.pdf>... [--author <name>] [--only <words>]  bring the notes, marks, drawings and stamps other copies of a PDF hold into it, each with its author, dates, colour, look, place and replies, and print the receipt; --author brings one person's, --only those whose words hold these or that mark them, or where none does, those of a person so named",
  "       ao look <file> [--out <dir>] [--pages <3-5>] [--zoom <2>] [--clean]  draw its pages as PNG files: a PDF always, with each field's anchor; a Word file, a workbook or a deck where LibreOffice is installed; 1,000 pixels on the long side, 1 to 4 times that with --zoom; --clean leaves a PDF's anchors off, for a page to send as a picture",
  "       ao look <file.xlsx> [--sheet <name>] [--range <A1:H40>] [--pages <3-5>] [--zoom <2>]  a workbook's one sheet, one cell range of it alone, some pages, or larger images; it says how each sheet prints",
  '       ao look <file.pptx> [--pages <3-5>] [--zoom <2>] [--range "x 1 y 5 w 4 h 2"]  some slides, a hidden one too, larger, or one region of each in inches',
  "       ao look <file> --in office                          draw it in the program a person here opens it in, with that look's other switches: Word, Excel, PowerPoint, or for a PDF the engine of Apple's Preview, on a Mac that has it; tracked changes, comments, page breaks and form fields as they show there; slower",
  "       ao look <file.pptx> --near <0.5> [--pages <3-5>]     list every piece whose ink lies within that many inches of a slide's edge, drawing nothing",
  "       ao find <file.docx|file.pptx> <words>               every place a Word file or a deck holds the words: the folder's lines, then what no line shows, as alt text, a chart's data, properties and other parts",
  "       ao check <file> [--against <old file>] [--values]   name what a person would mind in the file as it is now against the file as it was, or without --against as ao open found it while its folder is there, whatever changed it, a script too: what is gone, what reads or shows something else than it should; exit 1 when something is named; --values first works out a workbook's formulas and stores what they come to, where a script left none",
  "       ao close <file> [--discard] [--original <name>]     remove the folder; refused while it holds edits no save took; --original leaves the file as the first ao open found it beside it under that name, never over a file that stands",
  "       ao pending [--session <id>] [--saving | --check | --again | --rest | --changed]    name each document the Claude Code session (CLAUDE_CODE_SESSION_ID unless --session names one) opened, saved or undid that an ao command saves now, and, but with --saving, each whose folder holds edits no save took and, once, the faults the session's saves left in it and the pages of one it made that nobody looked at; with --check, as the check-first plugin's Stop hook asks, also what ao check finds in the documents the request changed without ao; with --again, as that hook asks where the turn went on after that, a save that runs and what is new in what it wrote since; with --rest, as that hook asks once a turn is over, it names nothing and leaves what ao check finds in the documents the turn's end did not wait for to stand beside the next request; with --changed, as its hook asks at each request, only what changed in the session's documents after its last turn; exit 1 when one is named",
  "       ao --version, ao version                            print ao's version",
  "       ao --help, ao help                                  print this",
  "       ao mcp    serve these over MCP on standard input and output",
  "A Word file's edits are tracked when it tracks changes or --track was given, as <name> (\"Agent\" unless --author names one); else written directly. A deck's are written directly. A PDF's are written as a new revision, its notes under the name --author gives, else none. Changes, comments and notes are dated SOURCE_DATE_EPOCH when it is set.",
  "The folder's guide is <file>.ao/README.md, which open prints. --fresh lays the folder out anew from the file and drops edits no save took.",
  "--guide short or --guide full on ao open and ao new, or AO_GUIDE set to one of them, gives the guide in another form, which the folder keeps: short, its facts without the advice, for an agent that knows the work; full, with an example made of the file's own lines, the steps one at a time and what to check, for one that does better shown how.",
  `Each command answers within ${LIMIT_VAR} seconds (90 unless set): a save writes its file first, and what was not drawn by then is named with the look that draws it. A workbook's save that takes longer goes on, and its answer says how to wait for it.`,
].join("\n");

const usage: Said = { exit: 2, text: USAGE };

/** What `ao <verb> --help` prints: that verb's own lines of the usage, or all of it for a verb it has not. */
function helpOf(verb: string | undefined): string {
  const own = USAGE.split("\n")
    .map((l) => l.replace(/^(?:usage:| {6}) /u, ""))
    .filter((l) => l.startsWith(`ao ${verb ?? ""} `));
  if (verb === undefined || verb === "help" || own.length === 0) return USAGE;
  return [...own.map((l, i) => `${i === 0 ? "usage: " : "       "}${l}`), "ao --help prints every command."].join("\n");
}

/** The flags each verb takes; any other makes the call a usage error. */
const TAKES: Readonly<Record<string, readonly string[]>> = {
  open: ["fresh", "track", "author", "guide"],
  new: ["like", "from", "track", "author", "guide"],
  save: ["track", "author", "close", "original"],
  undo: [],
  look: ["out", "sheet", "range", "pages", "zoom", "clean", "near", "in"],
  close: ["discard", "original"],
  find: [],
  pending: ["saving", "check", "session"],
  check: ["against", "values"],
};

/** What ao pending is asked for, by its switches. */
const ASKED = ["saving", "check", "again", "rest", "changed"] as const satisfies readonly Due[];

/** The command line's words and switches; null where they do not parse. */
function parsedOf(args: readonly string[]) {
  try {
    return parseArgs({
      args: [...args],
      allowPositionals: true,
      strict: true,
      tokens: true,
      options: {
        track: { type: "boolean" },
        author: { type: "string" },
        guide: { type: "string" },
        out: { type: "string" },
        fresh: { type: "boolean" },
        discard: { type: "boolean" },
        close: { type: "boolean" },
        original: { type: "string" },
        like: { type: "string" },
        from: { type: "string", multiple: true },
        sheet: { type: "string" },
        range: { type: "string" },
        pages: { type: "string" },
        zoom: { type: "string" },
        clean: { type: "boolean" },
        near: { type: "string" },
        in: { type: "string" },
        saving: { type: "boolean" },
        check: { type: "boolean" },
        again: { type: "boolean" },
        rest: { type: "boolean" },
        changed: { type: "boolean" },
        session: { type: "string" },
        version: { type: "boolean" },
        help: { type: "boolean" },
        only: { type: "string", multiple: true },
        against: { type: "string" },
        values: { type: "boolean" },
      },
    });
  } catch {
    return null;
  }
}

/** The paths a command names: its document, the files after it but the words of a find, and its switches' files. */
export function pathsIn(args: readonly string[]): PathAt[] {
  const tokens = parsedOf(args)?.tokens ?? [];
  const named = tokens.flatMap((t) => (t.kind === "positional" ? [t] : []));
  const files = named[0]?.value === "find" ? named.slice(1, 2) : named.slice(1);
  const given = tokens.flatMap((t) =>
    t.kind === "option" && ["out", "like", "from", "against"].includes(t.name) && t.value !== undefined
      ? [{ at: t.inlineValue ? t.index : t.index + 1, path: t.value }]
      : [],
  );
  return [...files.map((t) => ({ at: t.index, path: t.value })), ...given];
}

/**
 * An open of several files as one open of each, in the order given with its switches, a file named twice once (`*`
 * matches a document and its folder); null for any other command.
 */
export function opensIn(args: readonly string[]): string[][] | null {
  const parsed = parsedOf(args);
  if (parsed?.positionals[0] !== "open" || parsed.values.help === true) return null;
  const files = parsed.tokens.flatMap((t) => (t.kind === "positional" ? [t] : [])).slice(1);
  if (files.length < 2) return null;
  const first = files.filter(
    (t, k) => files.findIndex((u) => documentOf(u.value) === documentOf(t.value)) === k,
  );
  return first.map((own) =>
    args.filter((_, k) => k === own.index || !files.some((t) => t.index === k)),
  );
}

/** The file ao check looks at and the file it was; null for any other command. */
export function checkIn(args: readonly string[]): { readonly file: string; readonly against: string | null } | null {
  const parsed = parsedOf(args);
  const [verb, named] = parsed?.positionals ?? [];
  if (parsed === null || verb !== "check" || named === undefined || parsed.values.help === true) return null;
  return { file: documentOf(named), against: parsed.values.against ?? null };
}

/**
 * A command's verb and the document it names, as runAo reads them: a switch may stand before the path, and a
 * document's folder given as the path stands for its document. Each undefined where the command has none.
 */
export function namedBy(args: readonly string[]): { verb: string | undefined; file: string | undefined } {
  const [verb, named] = parsedOf(args)?.positionals ?? [];
  return { verb, file: named === undefined ? undefined : documentOf(named) };
}

/** `limit`: the call's, from its start unless the command line gives the process's (limit.ts). */
export async function runAo(
  args: readonly string[],
  env: NodeJS.ProcessEnv,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const parsed = parsedOf(args);
  if (parsed === null) return usage;
  const [verb, named, ...rest] = parsed.positionals;
  const file = named === undefined ? undefined : documentOf(named);
  const takes = verb !== undefined && Object.hasOwn(TAKES, verb) ? TAKES[verb] : undefined;
  const given = Object.keys(parsed.values);
  // A call for help is answered, not refused: --help beside any verb too, and `ao help <verb>`.
  if (parsed.values.help === true) return { exit: 0, text: helpOf(verb) };
  if (verb === "help" && parsed.positionals.length <= 2) return { exit: 0, text: helpOf(named) };
  if (parsed.values.version === true || verb === "version") {
    const alone =
      verb === "version"
        ? parsed.positionals.length === 1 && given.length === 0
        : verb === undefined && given.length === 1;
    return alone ? { exit: 0, text: AO_VERSION } : usage;
  }
  if (verb === "find" && file !== undefined && rest.length > 0)
    return findWords(file, rest.join(" "));
  if (verb === "bring") {
    const only = (parsed.values.only ?? []).map((w) => w.trim());
    const author = parsed.values.author?.trim() ?? null;
    return file !== undefined &&
      rest.length > 0 &&
      given.every((f) => f === "only" || f === "author") &&
      only.every((w) => w !== "") &&
      author !== ""
      ? withStore(verb, file, () => aoBring(file, rest, only, author, env), env)
      : usage;
  }
  if (verb === "pending")
    return file === undefined && given.every((f) => [...ASKED, "session"].includes(f)) && given.filter((f) => f !== "session").length <= 1
      ? aoPending(
          sessionId(parsed.values.session ?? env["CLAUDE_CODE_SESSION_ID"]),
          ASKED.find((a) => parsed.values[a] === true) ?? "due",
          env,
        )
      : usage;
  const from = verb === "new" ? fromOf(parsed.tokens) : [];
  if (verb === undefined || file === undefined || takes === undefined) return usage;
  if (rest.length > from.length) return usage;
  if (verb === "new" && parsed.values.pages !== undefined)
    return { exit: 2, text: pagesFlag(file, from, parsed.values.pages) };
  if (!given.every((flag) => takes.includes(flag))) return usage;
  const {
    track = false,
    author,
    out,
    fresh = false,
    discard = false,
    close = false,
    like,
  } = parsed.values;
  const name = author?.trim();
  const original = parsed.values.original?.trim();
  if (name === "" || original === "") return usage;
  const form = verb === "open" || verb === "new" ? guideAsked(env, parsed.values.guide) : {};
  if ("refused" in form) return { exit: 2, text: form.refused };
  if (verb === "check")
    return withStore(verb, file, () => aoCheck(file, { against: parsed.values.against ?? null, values: parsed.values.values === true }, env, limit, partTold(env)), env);
  const asked = { track, author: name ?? null, ...form };
  if (verb === "new") return newIn(file, like ?? null, asked, env, from);
  const call = { verb, file, out, fresh, discard, close, asked };
  const twin =
    verb === "open"
      ? await twinOpen(file, limit, (copy) =>
          withStore(
            verb,
            copy,
            () => byFormat({ ...call, file: copy }, parsed.values, env, limit),
            env,
            { anew: fresh },
          ),
        )
      : null;
  const run = (): Promise<Said> => byFormat(call, parsed.values, env, limit);
  if (twin !== null) return twin;
  const ran = await withStore(verb, file, verb === "look" ? () => watched(file, env, () => besideNoted(file, env, run)) : run, env, { anew: verb === "open" && fresh, original });
  return withDrawnOut(file, verb === "look" ? out : null, ran);
}

interface Token {
  readonly kind: string;
  readonly index: number;
  readonly name?: string;
  readonly value?: string | undefined;
}

/**
 * ao new's sources, in the order the command line gives them: each --from value and each name after the new file's,
 * so `--from a.pdf b.pdf` and `--from a.pdf --from b.pdf` name the same two.
 */
function fromOf(tokens: readonly Token[]): string[] {
  const given = tokens.filter((t) => t.kind === "option" && t.name === "from");
  if (given.length === 0) return [];
  const named = tokens.filter((t) => t.kind === "positional").slice(2);
  return [...named, ...given].sort((a, b) => a.index - b.index).map((t) => t.value ?? "");
}

/** The verbs that make a file one of the command's Claude Code session's (sessions.ts). */
const WORKS = new Set(["open", "save", "undo", "bring"]);

/** `open`, run again without ao's own record where that is not as ao wrote it: the folder then opens as at first. */
async function withoutDamage(state: string, open: () => Promise<Said>): Promise<Said> {
  try {
    return await open();
  } catch (error) {
    if (!(error instanceof StateDamaged)) throw error;
    rmSync(state, { recursive: true, force: true });
    return open();
  }
}

/**
 * One verb on a file that may stand for a file of a store the host supplies: the host learns the path, the working
 * copy is brought to the store's head, the file goes in the record of the command's session (sessions.ts), a mark no
 * live call holds is cleared and what became of its call said first, a save or an undo is marked while it runs
 * (ended.ts), a file that does not open is answered with why (shut-file.ts), a save is whole or nothing
 * (save-whole.ts), a save the store refuses is answered with its reason (exit 1), what this user may not read or write
 * is named (no-access.ts), the file as it was given is kept, and left under a name asked for (given-file.ts), and the
 * host measures the command. The command line and ao mcp both run a verb so.
 */
export const withStore = (
  verb: string,
  file: string,
  work: () => Promise<Said>,
  env: NodeJS.ProcessEnv,
  how: How = {},
): Promise<Said> => withAccess(verb, file, () => opening(verb, file, () => onStore(verb, file, work, env, how)));

interface How {
  /** ao open --fresh. */
  readonly anew?: boolean;
  /** --original: the name the file as it was given is left under. */
  readonly original?: string | undefined;
}

async function onStore(
  verb: string,
  file: string,
  work: () => Promise<Said>,
  env: NodeJS.ProcessEnv,
  { anew = false, original }: How,
): Promise<Said> {
  const p = pathsOf(file);
  const { file: abs, state } = p;
  const run = (): Promise<Said> => withGiven(p, verb, original, env, work);
  const start = performance.now();
  let said: Said;
  if (WORKS.has(verb)) noteSession(abs, env);
  worksFor(sessionId(env["CLAUDE_CODE_SESSION_ID"]));
  const ended = await endedCall(abs);
  try {
    await brought([abs]);
    noteRead(p);
    said =
      verb === "save"
        ? await marked(abs, verb, () => savedWhole(abs, run))
        : verb === "undo" || verb === "bring"
          ? await marked(abs, verb, run)
          : await (anew ? withoutDamage(state, run) : run());
  } catch (error) {
    if (!isAnswer(error)) throw error;
    said = { exit: 1, text: error.message };
  }
  const ms = Math.round(performance.now() - start);
  await aoHost().done({ verb, format: formatOf(file), exit: said.exit, ms });
  return ended === null ? said : above([ended, ""], said);
}

/** The file a --from names, brought: one named as the whole of it is, or the one before its words ("talk.pptx · 3 slides a page"). */
async function broughtFrom(from: string): Promise<void> {
  await brought([pathsOf(from).file]);
  await brought([pathsOf(splitFrom(from).path).file]);
}

/**
 * ao new, and a new file of the host's store where the host supplies one and the path stands for a free name in it.
 * A name the store holds already is refused as one on disk is; a file the store does not take is removed with its
 * folder, so nothing is kept.
 */
export async function newIn(
  file: string,
  like: string | null,
  asked: Asked,
  env: NodeJS.ProcessEnv,
  from: readonly string[] = [],
): Promise<Said> {
  const abs = pathsOf(file).file;
  await aoHost().ready([abs]);
  if (aoHost().store(abs) !== null)
    return { exit: 2, text: `ao: ${file} is there already: ao open opens it` };
  if (like !== null) await brought([pathsOf(like).file]);
  for (const f of from) await broughtFrom(f);
  // A folder of the host's store may have no copy on disk yet: ao pulls files, not folders.
  mkdirSync(dirname(abs), { recursive: true });
  const made =
    from.length > 0
      ? await newFrom(file, from, like, asked, env)
      : /\.pdf$/iu.test(file)
        ? await pdfNew(file, from, asked, env)
        : /\.pptx$/iu.test(file)
          ? await deckNew(file, like, asked, env)
          : await aoNew(file, like, asked);
  if (made.exit !== 0 || !existsSync(abs)) return made;
  noteSession(abs, env);
  const refused = await aoHost().made(abs, new Uint8Array(readFileSync(abs)));
  if (refused === null) {
    noteNew(pathsOf(abs), env);
    noteMade(pathsOf(abs), from.length === 0, env);
    return made;
  }
  rmSync(pathsOf(abs).folder, { recursive: true, force: true });
  rmSync(abs, { force: true });
  return { exit: 1, text: refused };
}

/** The verbs that read and write a file, by its format. */
interface Call {
  readonly verb: string;
  readonly file: string;
  readonly out: string | undefined;
  readonly fresh: boolean;
  readonly discard: boolean;
  readonly close: boolean;
  readonly asked: Asked;
}

const formatOf = (file: string): AoFormat =>
  /\.docx$/iu.test(file)
    ? "docx"
    : /\.pptx$/iu.test(file)
      ? "pptx"
      : /\.pdf$/iu.test(file)
        ? "pdf"
        : /\.xls[xm]$/iu.test(file)
          ? "xlsx"
          : "other";

async function byFormat(
  { verb, file, out, fresh, discard, close, asked }: Call,
  values: XlsxLookAsk & PageLookAsk & { readonly near?: string | undefined },
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Said> {
  const { pages, zoom, range, near, in: within } = values;
  const old = oldRefused(file);
  if (old !== null) return { exit: 2, text: old };
  if (near !== undefined && !/\.pptx$/iu.test(file))
    return { exit: 2, text: `ao look: --near lists a deck's pieces, and ${file} is not one` };
  if (within !== undefined && within !== "office")
    return { exit: 2, text: `ao look: --in ${within}: write --in office, for the person's own program` };
  if (within !== undefined && near !== undefined)
    return { exit: 2, text: "ao look: --near draws nothing, so it takes no --in" };
  mustOpen(verb, file);
  if (/\.pptx$/iu.test(file)) {
    if (verb === "open") return deckOpen(file, asked, fresh, env);
    if (verb === "save") return deckSave(file, asked.author, env, close, limit);
    if (verb === "look" && near !== undefined) return deckNear(file, env, { near, pages }, limit);
    if (verb === "look" && pages === undefined && zoom === undefined && range === undefined)
      return deckLook(file, out ?? null, env, limit, within);
    if (verb === "look")
      return deckLookAt(file, out ?? null, env, { pages, zoom, range, in: within }, limit);
    if (verb === "undo") return deckUndo(file, env);
    return deckClose(file, discard, env);
  }
  if (/\.xls[xm]$/iu.test(file)) {
    if (verb === "open") return xlsxOpen(file, asked, fresh, env, limit);
    if (verb === "save") return xlsxSave(file, asked.author, env, close, limit);
    // A workbook draws as a Word file does: LibreOffice converts it within the call's limit and PDFium draws the pages.
    // The sheet session's doc.render gives its conversion 13 seconds, which a large workbook's conversion outlasts.
    if (verb === "look") return xlsxLook(file, out ?? null, env, values, limit);
    if (verb === "undo") return xlsxUndo(file);
    return xlsxClose(file, discard, env);
  }
  if (verb === "look") return pageLook(file, out ?? null, env, values, limit);
  if (/\.pdf$/iu.test(file)) {
    if (verb === "open") return pdfOpen(file, asked, fresh, env, limit);
    if (verb === "save") return pdfSave(file, asked.author, env, close, limit);
    if (verb === "undo") return pdfUndo(file, env);
    return pdfClose(file, discard, env);
  }
  if (verb === "open") return aoOpen(file, asked, fresh, { env, limit });
  if (verb === "save") return aoSave(file, asked, close, env, limit);
  if (verb === "undo") return aoUndo(file, { env, limit });
  return aoClose(file, discard, env);
}
