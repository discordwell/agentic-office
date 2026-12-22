// The programs a person opens files in, asked to draw a file as they draw it: on macOS, Word, Excel and PowerPoint
// write a PDF of a copy of it, asked by AppleScript, and PDFKit, the engine of Apple's Preview, draws a PDF's pages. A
// copy is opened in the background and is the only document closed; a program is never quit, and one ao started is left
// running. ao waits for one until the look's limit, since a program with a dialog on its screen answers nothing.
import { spawn } from "node:child_process";
import { randomBytes } from "node:crypto";
import { closeSync, existsSync, mkdtempSync, openSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { extname, join } from "node:path";
import type { RenderRefusal } from "@agentic-office/contracts/render";
import type { AoEnv, AoProgram } from "@agentic-office/runtime/ao";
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
  /** What its scripts call an open file. */
  readonly document: string;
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
    document: "document",
    open: "open file name theCopy with read only without add to recent files and confirm conversions",
    write: "save as document theName file name thePdf file format format PDF without add to recent files",
    close: "close document theName saving no",
  },
  {
    files: /\.xlsx$/iu,
    name: "Microsoft Excel",
    bundle: "com.microsoft.Excel",
    document: "workbook",
    open: "open workbook workbook file name theCopy update links do not update links with read only and ignore read only recommended",
    write: "save workbook as workbook theName filename thePdf file format PDF file format",
    close: "close workbook theName saving no",
  },
  {
    files: /\.pptx$/iu,
    name: "Microsoft PowerPoint",
    bundle: "com.microsoft.Powerpoint",
    document: "presentation",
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

/** Seconds a script waits for a program that does not answer, past the look's limit: half an hour. */
const PATIENCE_S = 1800;

/**
 * The copy opened, written as a PDF and closed. A program not running is started with the copy, in the background, so it
 * shows no window of its own first. The steps go to the log as they end, so ao can tell how far a script is that has
 * passed the look's limit. Such a script goes on, writes nothing and closes the copy once the program has opened it: a
 * close sent while Word still opens a document leaves it half closed, with no name to close it by. So a program that
 * answers nothing for as long as the script waits (-1712) is sent none.
 */
const officeScript = (a: OfficeApp): string => `
on run {theCopy, theName, thePdf, secs}
  set ends to (current date) + (secs as integer)
  with timeout of ${PATIENCE_S} seconds
    try
      if application "${a.name}" is running then
        tell application "${a.name}" to ${a.open}
      else
        do shell script "/usr/bin/open -g -b ${a.bundle} " & quoted form of theCopy
        repeat with n from 1 to ${PATIENCE_S}
          delay 1
          try
            tell application "${a.name}" to set names to name of every ${a.document}
            if (names as text) contains theName then exit repeat
          end try
        end repeat
      end if
      log "opened"
      if (current date) < ends then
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
 * The shell's steps round the script: the copy put where Office reads it, and the PDF brought back, or removed where ao
 * no longer waits for it. ao asks the shell, since macOS may stop whoever reaches into that folder until the person at
 * the screen allows it. Word's windows stall while the display is asleep, and enough stalled ones hang Word, so the
 * display is woken for it and kept on until the limit at most. One look at a time asks a program, as Word does two
 * documents' steps at once and may leave one half closed; a look that ao gave up on while it waited opens nothing.
 */
const STEPS = `lock="\${2%/*}/ao-look-\${2##*.}.lock"
while [ -x /usr/bin/shlock ] && ! /usr/bin/shlock -f "$lock" -p $$; do
  echo waits >&2; [ -f "$1" ] || exit; sleep 1
done
trap '/bin/rm -f "$lock"' EXIT
/bin/cp "$1" "$2" && echo copied >&2 || exit
case "$3" in *.docx) /usr/bin/caffeinate -u -t "$7" & awake=$! ;; esac
"$8" -e "$6" "$2" "$3" "$4" "$7"
[ -z "$awake" ] || kill "$awake"
/bin/rm -f "$2"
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
  const dir = mkdtempSync(join(tmpdir(), "ao-look-"));
  const [copy, made, back] = [join(shared, name), join(shared, `${name}.pdf`), join(dir, "pages.pdf")];
  const secs = Math.max(1, Math.floor(ms / 1000));
  try {
    writeFileSync(join(dir, name), input.bytes);
    const args = [join(dir, name), copy, name, made, back, officeScript(app), String(secs), on.osascript];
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
  if (ran.late) {
    const detail = !said.includes("copied")
      ? said.includes("waits")
        ? `${app} was still drawing for another look after ${secs} s.`
        : `macOS had not let ao put a copy where ${app} reads files after ${secs} s: it may be asking the person at the screen.`
      : `${app} ${opened ? "opened it, but had not written its pages" : "had not opened it"} after ${secs} s. It answers nothing while it shows a dialog, as one that offers to repair a file, while macOS asks the person at the screen to let ao control it, or while the Mac is busy. ao closes its copy there, ${copy}, once ${app} answers.`;
    return { code: "deadline", detail };
  }
  const [, number, why] = said.map((l) => /^fault (-?\d+) (.*)$/u.exec(l)).find((m) => m !== null) ?? [];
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
  const dir = mkdtempSync(join(tmpdir(), "ao-look-log-"));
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
