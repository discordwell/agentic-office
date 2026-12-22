// The command line's converter: the product's conversion route answered by LibreOffice on this machine, with a
// private profile that runs no macro, loads no linked picture and reaches no server. Each conversion runs in a process
// group of its own, which ends with it, at its deadline, once it does nothing (at-work.ts), or when ao answers or is
// killed.
import { spawn } from "node:child_process";
import { createHash } from "node:crypto";
import {
  accessSync,
  constants,
  existsSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { delimiter, join } from "node:path";
import { pathToFileURL } from "node:url";
import type { AoLimit } from "@agentic-office/runtime/ao";
import type { ConvertRequest, ConvertTransport } from "@agentic-office/service/render";
import { watchWork } from "./at-work.ts";
import { copyFolder } from "./copy-folder.ts";

/**
 * LibreOffice asks a server for a picture or a page style that a .doc, .xls, .ods, .odp or web page links, whatever
 * BlockUntrustedRefererLinks says (measured on LibreOffice 24.2 with a server on this machine). So every request goes to
 * a proxy that is not there, the discard port of this machine, which refuses it at once.
 */
const NO_NETWORK = [
  ["ooInetProxyType", "2"],
  ["ooInetHTTPProxyName", "127.0.0.1"],
  ["ooInetHTTPProxyPort", "9"],
  ["ooInetHTTPSProxyName", "127.0.0.1"],
  ["ooInetHTTPSProxyPort", "9"],
  ["ooInetNoProxy", ""],
]
  .map(([name, value]) => `<prop oor:name="${name}" oor:op="fuse"><value>${value}</value></prop>`)
  .join("");

const PROFILE = `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings">${NO_NETWORK}</item>
</oor:items>
`;

/**
 * The pipe soffice makes for a profile, which a killed soffice leaves behind. LibreOffice puts it in /tmp whatever
 * TMPDIR says, named by the MD5 of the profile URL's UTF-16 code units, each byte in hex with no leading zero
 * (measured on LibreOffice 26.8).
 */
function pipeOf(profileUrl: string): string {
  const md5 = createHash("md5").update(Buffer.from(profileUrl, "utf16le")).digest();
  const hex = [...md5].map((byte) => byte.toString(16)).join("");
  return `/tmp/OSL_PIPE_${process.getuid?.() ?? 0}_SingleOfficeIPC_${hex}`;
}

/** The folders macOS keeps programs in, the user's before the system's. */
export const appFolders = (env: Readonly<Record<string, string | undefined>>): string[] => [
  join(env["HOME"] ?? "/", "Applications"),
  "/Applications",
];

/**
 * $SOFFICE, else the first soffice on the PATH, else on macOS the one in an installed LibreOffice.app: LibreOffice's
 * macOS installer puts soffice on no PATH. Null when there is none.
 */
export function sofficeOf(
  env: Readonly<Record<string, string | undefined>>,
  platform: NodeJS.Platform = process.platform,
): string | null {
  const named = env["SOFFICE"];
  if (named !== undefined && named !== "") return named;
  const onPath = (env["PATH"] ?? "").split(delimiter).map((dir) => join(dir, "soffice"));
  const apps =
    platform !== "darwin"
      ? []
      : appFolders(env).map((dir) => join(dir, "LibreOffice.app/Contents/MacOS/soffice"));
  return [...onPath, ...apps].find(runnable) ?? null;
}

function runnable(path: string): boolean {
  try {
    accessSync(path, constants.X_OK);
    return true;
  } catch {
    return false;
  }
}

/** The process groups of the conversions running, each ended with all it started: oosplash leaves soffice.bin. */
const running = new Set<number>();
export const endGroup = (pid: number): void => {
  try {
    process.kill(-pid, "SIGKILL");
  } catch {
    // The group is gone already.
  }
  running.delete(pid);
};

/** Ends every conversion still running, so nothing is left when ao answers or exits. */
export function endConversions(): void {
  for (const pid of running) endGroup(pid);
}

/**
 * soffice under a shell that removes soffice's pipe ($1) and ends its whole group once ao's end of the shell's input
 * closes, as it does when ao is killed: ao installs no signal handler, so no exit hook ends the group then.
 */
const WATCHED =
  'exec 3<&0; p=$1; shift; "$@" < /dev/null & c=$!; { /bin/cat <&3 > /dev/null; rm -f "$p"; kill -KILL 0; } & wait $c';

/** How a conversion ended: by itself, at its deadline, or as it did nothing for that many seconds. */
type Ended = "itself" | "late" | { readonly silent: number };

/** A conversion that does nothing for this long is given up. */
const SILENT_S = 5;
/** With a longer limit than ao's own 90 s, a larger share of it: a program that has its work done elsewhere needs it. */
const silenceOf = (ms: number): number => Math.max(SILENT_S, Math.round(ms / 18_000));

/**
 * soffice in a process group of its own, ended whole when it exits, at `ms`, or once it does nothing. `dir`: where its
 * own temporary files go, which it leaves behind when it is ended.
 */
function convertIn(
  soffice: string,
  args: readonly string[],
  pipe: string,
  dir: string,
  ms: number,
): Promise<Ended> {
  return new Promise((resolve) => {
    const child = spawn("/bin/sh", ["-c", WATCHED, "soffice", pipe, soffice, ...args], {
      detached: true,
      env: { ...process.env, TMPDIR: dir },
      stdio: ["pipe", "ignore", "ignore"],
    });
    const group = child.pid;
    let how: Ended = "itself";
    let timer: NodeJS.Timeout | undefined;
    let unwatch = (): void => undefined;
    const done = (): void => {
      clearTimeout(timer);
      unwatch();
      if (group !== undefined) endGroup(group);
      resolve(how);
    };
    child.once("error", done);
    child.once("exit", done);
    if (group === undefined) return;
    running.add(group);
    const end = (as: Ended): void => {
      how = as;
      endGroup(group);
    };
    timer = setTimeout(() => end("late"), ms);
    const silent = silenceOf(ms);
    unwatch = watchWork(group, silent, () => end({ silent }));
  });
}

/** The calls, by their limit, in which soffice did nothing, and what is said of it. */
const unanswered = new WeakMap<AoLimit, string>();

/**
 * Why the call of this limit has no answer from LibreOffice, where it was started and did nothing; null where it
 * answered, was not asked, or worked until its time was over.
 */
export const noAnswerIn = (limit: AoLimit): string | null => unanswered.get(limit) ?? null;

/** LibreOffice's PDF export filter for a file, by its extension: the export options are that filter's. */
const FILTERS: readonly (readonly [RegExp, string])[] = [
  [/\.(?:pptx|ppt|odp)$/iu, "impress_pdf_Export"],
  [/\.(?:xlsx|xls|ods)$/iu, "calc_pdf_Export"],
  [/\.(?:docx|doc|odt|rtf)$/iu, "writer_pdf_Export"],
];

/**
 * What --convert-to names for each of today's Office forms, by its route's last segment, and its media type. A Word
 * file's filter goes by its name, since LibreOffice picks none by the ending for a web page.
 */
const OFFICE: Readonly<Record<string, { readonly to: string; readonly type: string }>> = {
  docx: { to: "docx:MS Word 2007 XML", type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
  xlsx: { to: "xlsx", type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
  pptx: { to: "pptx", type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" },
};

/**
 * What --convert-to names: "pdf", or with the form's export options (filter data as JSON, render/targets.ts) the
 * file's export filter and those options. Options for a file no filter is known for: null, refused as a bad form.
 */
function convertTo(form: ConvertRequest["form"], name: string): string | null {
  const options = form.find((f) => f.name === "options" && "value" in f);
  if (options === undefined || !("value" in options)) return "pdf";
  const filter = FILTERS.find(([re]) => re.test(name))?.[1];
  return filter === undefined ? null : `pdf:${filter}:${options.value}`;
}

/** What a route's last segment asks for: the ending of the file it gives, its type and what --convert-to names; or null. */
function asked(path: string, form: ConvertRequest["form"], name: string) {
  const ending = /\/(\w+)$/u.exec(path)?.[1] ?? "";
  if (ending === "pdf") {
    const to = convertTo(form, name);
    return to === null ? null : { ending, type: "application/pdf", to };
  }
  const office = Object.hasOwn(OFFICE, ending) ? OFFICE[ending] : undefined;
  return office === undefined ? null : { ending, ...office };
}

/**
 * The conversion route as soffice answers it: a PDF, or an old file in today's Office form, 422 for a file that did not
 * convert, nothing at the deadline or at the call's limit, whichever comes first, or once soffice does nothing: the
 * call's other conversions are then not begun. The form's export options go to LibreOffice's PDF export filter.
 */
export function sofficeTransport(soffice: string, limit: AoLimit | null = null): ConvertTransport {
  return {
    async send(request) {
      const field = request.form[0];
      if (field === undefined || !("file" in field))
        return { status: 400, contentType: null, bytes: new Uint8Array(0) };
      const to = asked(request.path, request.form, field.file.name);
      if (to === null) return { status: 400, contentType: null, bytes: new Uint8Array(0) };
      const ms = Math.min(request.deadlineMs, limit?.left() ?? request.deadlineMs);
      if (ms <= 0 || (limit !== null && unanswered.has(limit))) return { timedOut: true };
      const dir = copyFolder("ao-look-");
      const url = pathToFileURL(join(dir, "profile")).href;
      try {
        const input = join(dir, field.file.name);
        writeFileSync(input, field.file.bytes);
        mkdirSync(join(dir, "profile/user"), { recursive: true });
        writeFileSync(join(dir, "profile/user/registrymodifications.xcu"), PROFILE);
        const profile = `-env:UserInstallation=${url}`;
        const args = ["--headless", "--norestore", "--nologo", "--nodefault", "--nolockcheck"];
        const out = join(dir, "out");
        const at = [...args, profile, "--convert-to", to.to, "--outdir", out, input];
        const ended = await convertIn(soffice, at, pipeOf(url), dir, ms);
        if (typeof ended === "object" && limit !== null)
          unanswered.set(limit, `LibreOffice does not answer here (${soffice} was started, did nothing for ${ended.silent} s and was ended)`);
        if (ended !== "itself") return { timedOut: true };
        const made = join(out, field.file.name.replace(/\.[^.]+$/u, `.${to.ending}`));
        return existsSync(made)
          ? { status: 200, contentType: to.type, bytes: new Uint8Array(readFileSync(made)) }
          : { status: 422, contentType: null, bytes: new Uint8Array(0) };
      } finally {
        rmSync(dir, { recursive: true, force: true });
        rmSync(pipeOf(url), { force: true });
      }
    },
  };
}
