// The command line's converter: the product's conversion route answered by LibreOffice on this machine, with a
// private profile that runs no macro and loads no linked picture. Each conversion runs in a process group of its
// own, which ends with it, at its deadline, or when ao answers or is killed.
import { spawn } from "node:child_process";
import { createHash } from "node:crypto";
import {
  accessSync,
  constants,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { pathToFileURL } from "node:url";
import type { AoLimit } from "@agentic-office/runtime/ao";
import type { ConvertRequest, ConvertTransport } from "@agentic-office/service/render";

const PROFILE = `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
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

/**
 * $SOFFICE, else the first soffice on the PATH, else on macOS the one in an installed LibreOffice.app, the user's
 * before the system's: LibreOffice's macOS installer puts soffice on no PATH. Null when there is none.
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
      : [join(env["HOME"] ?? "/", "Applications"), "/Applications"].map((dir) =>
          join(dir, "LibreOffice.app/Contents/MacOS/soffice"),
        );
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
const endGroup = (pid: number): void => {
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

/** soffice in a process group of its own, ended whole when it exits or at `ms`; true when `ms` came first. */
function convertIn(
  soffice: string,
  args: readonly string[],
  pipe: string,
  ms: number,
): Promise<boolean> {
  return new Promise((resolve) => {
    const child = spawn("/bin/sh", ["-c", WATCHED, "soffice", pipe, soffice, ...args], {
      detached: true,
      stdio: ["pipe", "ignore", "ignore"],
    });
    let late = false;
    let timer: NodeJS.Timeout | undefined;
    const done = (): void => {
      clearTimeout(timer);
      if (child.pid !== undefined) endGroup(child.pid);
      resolve(late);
    };
    child.once("error", done);
    child.once("exit", done);
    if (child.pid === undefined) return;
    running.add(child.pid);
    timer = setTimeout(() => {
      late = true;
      if (child.pid !== undefined) endGroup(child.pid);
    }, ms);
  });
}

/** LibreOffice's PDF export filter for a file, by its extension: the export options are that filter's. */
const FILTERS: readonly (readonly [RegExp, string])[] = [
  [/\.(?:pptx|ppt|odp)$/iu, "impress_pdf_Export"],
  [/\.(?:xlsx|xls|ods)$/iu, "calc_pdf_Export"],
  [/\.(?:docx|doc|odt|rtf)$/iu, "writer_pdf_Export"],
];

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

/**
 * The conversion route as soffice answers it: a PDF, 422 for a file that did not convert, nothing at the deadline or
 * at the call's limit, whichever comes first. The form's export options go to LibreOffice's export filter.
 */
export function sofficeTransport(soffice: string, limit: AoLimit | null = null): ConvertTransport {
  return {
    async send(request) {
      const field = request.form[0];
      if (field === undefined || !("file" in field) || !request.path.endsWith("/pdf"))
        return { status: 400, contentType: null, bytes: new Uint8Array(0) };
      const to = convertTo(request.form, field.file.name);
      if (to === null) return { status: 400, contentType: null, bytes: new Uint8Array(0) };
      const ms = Math.min(request.deadlineMs, limit?.left() ?? request.deadlineMs);
      if (ms <= 0) return { timedOut: true };
      const dir = mkdtempSync(join(tmpdir(), "ao-look-"));
      const url = pathToFileURL(join(dir, "profile")).href;
      try {
        const input = join(dir, field.file.name);
        writeFileSync(input, field.file.bytes);
        mkdirSync(join(dir, "profile/user"), { recursive: true });
        writeFileSync(join(dir, "profile/user/registrymodifications.xcu"), PROFILE);
        const profile = `-env:UserInstallation=${url}`;
        const args = ["--headless", "--norestore", "--nologo", "--nodefault", "--nolockcheck"];
        const out = join(dir, "out");
        const at = [...args, profile, "--convert-to", to, "--outdir", out, input];
        if (await convertIn(soffice, at, pipeOf(url), ms)) return { timedOut: true };
        const pdf = join(out, field.file.name.replace(/\.[^.]+$/u, ".pdf"));
        return existsSync(pdf)
          ? {
              status: 200,
              contentType: "application/pdf",
              bytes: new Uint8Array(readFileSync(pdf)),
            }
          : { status: 422, contentType: null, bytes: new Uint8Array(0) };
      } finally {
        rmSync(dir, { recursive: true, force: true });
        rmSync(pipeOf(url), { force: true });
      }
    },
  };
}
