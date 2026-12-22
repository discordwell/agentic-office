// The launcher's first run with a release that is shipped compressed: it unpacks a .gz, trusts only the SHA-256 of
// what it unpacked, runs nothing else, and keeps nothing of a file it did not run.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import {
  accessSync,
  constants,
  copyFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  rmSync,
  symlinkSync,
  utimesSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { gzipSync } from "node:zlib";
import { afterEach, describe, expect, it } from "vitest";

const LAUNCHER = join(import.meta.dirname, "../../plugin/skills/office/scripts/ao");
const PLATFORM = `${process.platform}-${process.arch}`;
const PROGRAM = Buffer.from('#!/bin/sh\necho "heron $1"\n');
const sha256 = (bytes: Uint8Array): string => createHash("sha256").update(bytes).digest("hex");

let root = "";
afterEach(() => rmSync(root, { recursive: true, force: true }));

interface Run {
  readonly exit: number | null;
  readonly out: string;
  readonly err: string;
  /** The files left in the folder the launcher keeps this program in. */
  readonly kept: string[];
}

/** Runs a launcher whose release.txt names `sha` and a file called `name` that holds `bytes`. */
function launch(
  name: string,
  bytes: Uint8Array,
  sha: string,
  path?: (root: string) => string,
  before?: (data: string) => void,
): Run {
  root = mkdtempSync(join(tmpdir(), "ao-launcher-"));
  const data = join(root, "data");
  before?.(data);
  mkdirSync(join(root, "scripts"));
  copyFileSync(LAUNCHER, join(root, "scripts/ao"));
  writeFileSync(join(root, name), bytes);
  writeFileSync(join(root, "scripts/release.txt"), `${PLATFORM} ${sha} ${join(root, name)}\n`);
  const env = { PATH: path?.(root) ?? process.env["PATH"], CLAUDE_PLUGIN_DATA: data };
  const r = spawnSync("/bin/sh", [join(root, "scripts/ao"), "wades"], { env, encoding: "utf8" });
  const folder = join(data, sha);
  const kept = existsSync(folder) ? readdirSync(folder) : [];
  return { exit: r.status, out: r.stdout, err: r.stderr, kept };
}

/** A PATH that holds the tools the launcher uses but gzip. */
function withoutGzip(under: string): string {
  const bin = join(under, "bin");
  mkdirSync(bin);
  const tools = "awk chmod cp cut dirname id mkdir mv rm sha256sum shasum uname".split(" ");
  for (const tool of tools) {
    const at = (process.env["PATH"] ?? "")
      .split(delimiter)
      .map((d) => join(d, tool))
      .find(runnable);
    if (at !== undefined) symlinkSync(at, join(bin, tool));
  }
  return bin;
}

function runnable(file: string): boolean {
  try {
    accessSync(file, constants.X_OK);
    return true;
  } catch {
    return false;
  }
}

describe("the launcher's first run", () => {
  it("unpacks a .gz and runs the program whose SHA-256 release.txt names", () => {
    expect(launch("heron.gz", gzipSync(PROGRAM), sha256(PROGRAM))).toEqual({
      exit: 0,
      out: "heron wades\n",
      err: "",
      kept: ["ao"],
    });
  });

  it("does not run a .gz that unpacks to another program, and names the SHA-256 of what it unpacked", () => {
    const other = Buffer.from("#!/bin/sh\necho bittern\n");
    const r = launch("heron.gz", gzipSync(other), sha256(PROGRAM));
    expect({ ...r, err: "" }).toEqual({ exit: 2, out: "", err: "", kept: [] });
    expect(r.err).toContain(`SHA-256 ${sha256(other)}, not the ${sha256(PROGRAM)}`);
  });

  it("does not run a .gz that was cut short, and says it could not be unpacked", () => {
    const whole = gzipSync(PROGRAM);
    const r = launch("heron.gz", whole.subarray(0, whole.length - 12), sha256(PROGRAM));
    expect({ ...r, err: "" }).toEqual({ exit: 2, out: "", err: "", kept: [] });
    expect(r.err).toContain("heron.gz could not be unpacked: not run");
  });

  it("says in one sentence that gzip is missing", () => {
    const r = launch("heron.gz", gzipSync(PROGRAM), sha256(PROGRAM), withoutGzip);
    expect(r).toEqual({
      exit: 2,
      out: "",
      err: "ao: the program is unpacked with gzip, which is not on the PATH: install gzip and run ao again\n",
      kept: [],
    });
  });

  it("takes the programs of older versions and their parts away, but for the last two, and nothing else of ao's folder", () => {
    const [programs, parts] = [64, 16].map((n) => ["a", "b", "c", "d"].map((x) => x.repeat(n))) as [string[], string[]];
    const own = ["copies", "sessions", "deadbeef"];
    const { out } = launch("ao", PROGRAM, sha256(PROGRAM), undefined, (data) => {
      for (const [k, name] of [...programs, ...parts, ...own].entries()) {
        mkdirSync(join(data, name), { recursive: true });
        writeFileSync(join(data, name, "ao"), "");
        utimesSync(join(data, name), 1_000_000 + k, 1_000_000 + k);
      }
    });
    expect(out).toBe("heron wades\n");
    expect(readdirSync(join(root, "data")).toSorted()).toEqual([sha256(PROGRAM), ...programs.slice(2), ...parts.slice(1), ...own].toSorted());
  });

  it("runs a plain file as it is, with no gzip on the PATH", () => {
    expect(launch("heron", PROGRAM, sha256(PROGRAM), withoutGzip)).toEqual({
      exit: 0,
      out: "heron wades\n",
      err: "",
      kept: ["ao"],
    });
  });
});
