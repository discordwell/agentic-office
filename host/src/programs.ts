// The programs a person opens files in, asked to draw a file as they draw it: on macOS, Word, Excel and PowerPoint
// write a PDF of a copy of it, asked by AppleScript, and PDFKit, the engine of Apple's Preview, draws a PDF's pages. A
// copy is opened in the background and is the only document closed; a program is never quit, and one ao started is left
// running. ao waits for one until the look's limit, since a program with a dialog on its screen answers nothing.
import { spawn } from "node:child_process";
import { randomBytes } from "node:crypto";
import { closeSync, existsSync, openSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { extname, join } from "node:path";
import type { RenderRefusal } from "@agentic-office/contracts/render";
import type { AoEnv, AoProgram } from "@agentic-office/runtime/ao";
import { docxStarter, pptxStarter, xlsxStarter } from "@agentic-office/service/core";
import { copyFolder } from "./copy-folder.ts";
import { appFolders, endGroup } from "./soffice.ts";

/** Where the programs are looked for and what runs a script; a test gives its own. */
export interface Machine {
  readonly platform: NodeJS.Platform;
  readonly apps: readonly string[];
  readonly osascript: string;
}
const thisMachine = (env: AoEnv): Machine => ({
  platform: process.platform,
  apps: appFolders(env),
  osascript: "/usr/bin/osascript",
});

/** The program a person here opens the file at `path` in, or why none draws it. */
export function programOf(path: string, env: AoEnv, on: Machine = thisMachine(env)): AoProgram | string {
  // Windows goes here: PowerShell asks its Word, Excel and PowerPoint for a PDF over COM.
  return on.platform === "darwin"
    ? macProgram(path, env, on)
    : "ao asks a person's own program to draw a file on macOS alone";
}

interface OfficeApp {
  readonly files: RegExp;
  readonly name: string;
  readonly bundle: string;
  /** What its scripts call the open files, and one of them. */
  readonly documents: string;
  readonly one: string;
  /** A plain file it opens unless it opens nothing. */
  readonly plain: () => Uint8Array;
  /** AppleScript that opens the copy at theCopy, writes the pages of the document theName to thePdf, and closes it. */
  readonly open: string;
  readonly write: string;
  readonly close: string;
}

const APPS: readonly OfficeApp[] = [
  {
    files: /\.docx$/iu,
    name: "Microsoft Word",
    bundle: "com.microsoft.Word",
    documents: "documents",
    one: "document",
    plain: () => docxStarter("letter"),
    open: "open file name theCopy with read only without add to recent files and confirm conversions",
    write: "save as document theName file name thePdf file format format PDF without add to recent files",
    close: "close document theName saving no",
  },
  {
    files: /\.xlsx$/iu,
    name: "Microsoft Excel",
    bundle: "com.microsoft.Excel",
    documents: "workbooks",
    one: "workbook",
    plain: xlsxStarter,
    open: "open workbook workbook file name theCopy update links do not update links with read only and ignore read only recommended",
    write: "save workbook as workbook theName filename thePdf file format PDF file format",
    close: "close workbook theName saving no",
  },
  {
    files: /\.pptx$/iu,
    name: "Microsoft PowerPoint",
    bundle: "com.microsoft.Powerpoint",
    documents: "presentations",
    one: "presentation",
    plain: pptxStarter,
    open: "open POSIX file theCopy",
    write: "save presentation theName in (POSIX file thePdf) as save as PDF",
    close: "close presentation theName saving no",
  },
];

function macProgram(path: string, env: AoEnv, on: Machine): AoProgram | string {
  if (/\.pdf$/iu.test(path)) return { name: "PDFKit, the engine of Apple's Preview", pages: pdfKit(on) };
  // Excel asks about a workbook's macros in a dialog, and a person may have set it to run them unasked.
  if (/\.xlsm$/iu.test(path)) return "ao opens no workbook that may hold macros (.xlsm) in Microsoft Excel";
  const app = APPS.find((a) => a.files.test(path));
  if (app === undefined) return `no program ao asks opens a ${extname(path)} file`;
  const home = env["HOME"];
  if (!on.apps.some((dir) => existsSync(join(dir, `${app.name}.app`))))
    return `${app.name} is not on this Mac`;
  if (home === undefined) return `HOME is not set, which ao needs to give ${app.name} a file`;
  // The one folder that every Office program may read and write, and a script beside them, with no prompt of theirs.
  const shared = join(home, "Library/Group Containers/UBF8T346G9.Office");
  return { name: app.name, converter: { convert: (input, target, ms) => officePdf(app, shared, on, input, target, ms) } };
}

/** A copy's name, which no document of the person's has: a program shows no two of one name, and the close goes by it. */
const copyName = (of: string): string =>
  `ao-look-${randomBytes(4).toString("hex")}${extname(of).toLowerCase()}`;
/** Finds it where a page prints its file's name. */
export const COPY_NAME: RegExp = /ao-look-[0-9a-f]{8}/u;

/** Seconds a program has to say that it is free before it is given a file. */
const ANSWER_S = 15;
/** The script's own number for an open that was answered and showed no document. */
const NOTHING = 9001;
/** Seconds a script then waits for it, past the look's limit: half an hour. */
const PATIENCE_S = 1800;

/**
 * The copy opened, written as a PDF and closed, each step one question the program answers once it is done: a question
 * put while a program opens a file is taken up in the middle of it, and leaves Word a document with no name to close it
 * by and PowerPoint half open, after which it opens nothing. So nothing is asked meanwhile, and a script that has
 * passed the look's limit goes on, writes nothing and closes its copy. A program that answers nothing is given no file.
 * A program may answer an open without a word and show nothing, as Word does with a file it finds damaged, so it is asked
 * for the document next. One that does not open the copy is given a plain file, theCheck, which tells a file it refuses
 * from a program that opens nothing. The copies of looks whose script was killed (old) are closed first. Each step is
 * logged as it ends.
 */
const officeScript = (a: OfficeApp): string => `
on run argv
  set {theCopy, theName, thePdf, secs, theCheck, checkName} to items 1 thru 6 of argv
  set ends to (current date) + (secs as integer)
  if application "${a.name}" is running then
    try
      with timeout of ${ANSWER_S} seconds
        tell application "${a.name}" to count of ${a.documents}
      end timeout
    on error number n
      if n is -1712 then
        log "silent"
        return
      end if
    end try
  else
    do shell script "/usr/bin/open -g -j -b ${a.bundle}"
  end if
  with timeout of ${PATIENCE_S} seconds
    set wanted to theName
    repeat with i from 7 to count of argv
      set theName to item i of argv
      try
        tell application "${a.name}" to ${a.close}
      end try
    end repeat
    set theName to wanted
    try
      tell application "${a.name}" to ${a.open}
      set shown to missing value
      try
        tell application "${a.name}" to set shown to name of ${a.one} theName
      end try
      if shown is missing value then error "it showed nothing" number ${NOTHING}
      log "opened"
    on error why number n
      log "fault " & n & " " & why
      if n is -1712 or n is -1743 then return
      set {theCopy, theName} to {theCheck, checkName}
      try
        tell application "${a.name}" to ${a.open}
      on error
        log "stuck"
        return
      end try
    end try
    try
      if theName is wanted and (current date) < ends then
        tell application "${a.name}" to ${a.write}
        log "written"
      end if
    on error why number n
      log "fault " & n & " " & why
      if n is -1712 then return
    end try
    try
      tell application "${a.name}" to ${a.close}
    end try
  end timeout
end run`;

/**
 * The shell's steps round the script: the copies put where Office reads them, and the PDF brought back, or removed
 * where ao no longer waits for it. ao asks the shell, since macOS may stop whoever reaches into that folder until the
 * person at the screen allows it. Word's windows stall while the display is asleep, and enough stalled ones hang Word,
 * so the display is woken for it and kept on until the limit at most. One look at a time asks a program; a look that ao
 * gave up on while it waited opens nothing. A copy still there after ten minutes is one whose script was killed.
 */
const STEPS = `shared="\${2%/*}" ext="\${3##*.}" lock="\${2%/*}/ao-look-\${3##*.}.lock"
while [ -x /usr/bin/shlock ] && ! /usr/bin/shlock -f "$lock" -p $$; do
  echo waits >&2; [ -f "$1" ] || exit; sleep 1
done
trap '/bin/rm -f "$lock"' EXIT
old=$(cd "$shared" && /usr/bin/find . -maxdepth 1 -name "ao-look-*.$ext*" -mmin +10 | /usr/bin/sed 's/^..//')
/bin/cp "$1" "$2" && /bin/cp "$9" "$2.$ext" && echo copied >&2 || exit
case "$ext" in docx) /usr/bin/caffeinate -u -t "$7" & awake=$! ;; esac
"$8" -e "$6" "$2" "$3" "$4" "$7" "$2.$ext" "$3.$ext" $old
[ -z "$awake" ] || { kill "$awake"; wait "$awake"; } 2> /dev/null
for f in $old; do /bin/rm -f "$shared/$f"; done
/bin/rm -f "$2" "$2.$ext"
[ -f "$4" ] && { /bin/mv "$4" "$5" || /bin/rm -f "$4"; }`;

type Convert = Extract<AoProgram, { converter: unknown }>["converter"]["convert"];

async function officePdf(
  app: OfficeApp,
  shared: string,
  on: Machine,
  input: Parameters<Convert>[0],
  target: Parameters<Convert>[1],
  ms: number,
): ReturnType<Convert> {
  const name = copyName(input.name);
  const dir = copyFolder("ao-look-");
  const [copy, made, back] = [join(shared, name), join(shared, `${name}.pdf`), join(dir, "pages.pdf")];
  const secs = Math.max(1, Math.floor(ms / 1000));
  try {
    const [file, check] = [join(dir, name), join(dir, "plain")];
    writeFileSync(file, input.bytes);
    writeFileSync(check, app.plain());
    const args = [file, copy, name, made, back, officeScript(app), String(secs), on.osascript, check];
    const ran = await timed("/bin/sh", ["-c", STEPS, "ao", ...args], ms, "goes on");
    if (ran.log.split("\n").includes("written") && existsSync(back))
      return { ok: true, target, pdf: new Uint8Array(readFileSync(back)) };
    return { ok: false, refusal: whatBecame(app.name, name, ran, secs) };
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

/** What a script said on its way, and whether the limit came before its end. */
interface Ran {
  readonly log: string;
  readonly late: boolean;
}

/** What became of a file the program gave no PDF of, from the script's log: a finding, in words ao prints. */
function whatBecame(app: string, copy: string, ran: Ran, secs: number): RenderRefusal {
  const said = ran.log.split("\n").filter((l) => l !== "");
  const opened = said.includes("opened");
  const fault = said.map((l) => /^fault (-?\d+) (.*)$/u.exec(l)).find((m) => m !== null);
  if (opened && fault === undefined && said.includes("written"))
    return { code: "load_failed", detail: `${app} answered that it wrote its pages, and wrote none.` };
  if (opened && fault === undefined)
    return { code: "deadline", detail: `${app} opened it, but too late to write its pages within ${secs} s.` };
  if (ran.late) {
    const detail = !said.includes("copied")
      ? said.includes("waits")
        ? `${app} was still drawing for another look after ${secs} s.`
        : `macOS had not let ao put a copy where ${app} reads files after ${secs} s: it may be asking the person at the screen.`
      : `${app} had not opened it after ${secs} s. It may show a dialog, as one that offers to repair the file, or macOS may ask the person at the screen to let ao control it. ao closes its copy there, ${copy}, once ${app} answers.`;
    return { code: "deadline", detail };
  }
  if (said.includes("silent"))
    return {
      code: "unreachable",
      detail: `${app} answered nothing for ${ANSWER_S} s, so ao gave it no file; it may show a dialog that the person at this Mac has to close.`,
    };
  if (said.includes("stuck"))
    return {
      code: "unreachable",
      detail: `${app} opens nothing now, not even a plain file of ao's, until the person at this Mac quits it and opens it again.`,
    };
  const [, number, why] = fault ?? [];
  if (number === String(NOTHING))
    return { code: "load_failed", detail: `${app} does not open this file: it answered without a word and showed nothing, and opened a plain file of ao's at once` };
  const words = why ?? said.filter((l) => l !== "copied" && l !== "waits").join(" ");
  const detail = !said.includes("copied")
    ? `macOS did not let ao put a copy where ${app} reads files: ${words}`
    : number === "-1743"
      ? `macOS does not let ao ask ${app} anything: it is allowed under System Settings, Privacy & Security, Automation.`
      : `${app} ${opened ? "opened it, but did not write its pages" : "did not open it"}: ${words}`;
  return { code: "load_failed", detail };
}

/** Each page asked, drawn by PDFKit as Preview shows it, its forms' fields too, and its number logged once it is written. */
const PDFKIT = `
ObjC.import("AppKit"); ObjC.import("PDFKit");
function run([pdf, px, ...asked]) {
  const doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(pdf));
  if (doc.isNil()) return console.log("fault it does not open");
  if (doc.isLocked) return console.log("fault it asks for a password");
  for (let i = 0; i < asked.length; i += 2) {
    const page = doc.pageAtIndex(Number(asked[i]) - 1);
    const { width, height } = page.boundsForBox($.kPDFDisplayBoxCropBox).size;
    const turned = page.rotation % 180 !== 0;
    const [w, h] = turned ? [height, width] : [width, height];
    const s = Number(px) / Math.max(w, h);
    const drawn = page.thumbnailOfSizeForBox($.NSMakeSize(Math.round(w * s), Math.round(h * s)), $.kPDFDisplayBoxCropBox);
    const png = $.NSBitmapImageRep.imageRepWithData(drawn.TIFFRepresentation)
      .representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $.NSDictionary.dictionary);
    if (png.writeToFileAtomically(asked[i + 1], true)) console.log("page " + asked[i]);
  }
}`;

const pdfKit =
  (on: Machine): Extract<AoProgram, { pages: unknown }>["pages"] =>
  async (pdf, pages, longSidePx, ms) => {
    const asked = pages.flatMap((p) => [String(p.page), p.png]);
    const args = ["-l", "JavaScript", "-e", PDFKIT, pdf, String(longSidePx), ...asked];
    const ran = await timed(on.osascript, args, ms, "ends");
    const drawn = [...ran.log.matchAll(/^page (\d+)$/gmu)].map((m) => Number(m[1]));
    return drawn.length > 0 || ran.late ? drawn : (/^fault (.*)$/mu.exec(ran.log)?.[1] ?? ran.log.trim());
  };

/**
 * A command run in a process group of its own, and what it wrote on standard error by its end or by `ms`, when it is
 * ended whole, or goes on without ao: its log is a file, since a write to a pipe nobody reads would end it.
 */
function timed(command: string, args: readonly string[], ms: number, late: "ends" | "goes on"): Promise<Ran> {
  const dir = copyFolder("ao-look-log-");
  const log = join(dir, "log");
  const fd = openSync(log, "a");
  const child = spawn(command, args, { detached: true, stdio: ["ignore", "ignore", fd] });
  closeSync(fd);
  return new Promise((resolve) => {
    const done = (cut: boolean, error?: Error): void => {
      clearTimeout(timer);
      child.removeAllListeners("exit");
      if (cut && late === "ends" && child.pid !== undefined) endGroup(child.pid);
      child.unref();
      resolve({ log: error?.message ?? readFileSync(log, "utf8"), late: cut });
      rmSync(dir, { recursive: true, force: true });
    };
    const timer = setTimeout(() => done(true), ms);
    child.once("error", (error) => done(false, error));
    child.once("exit", () => done(false));
  });
}
