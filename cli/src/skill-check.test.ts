// The plugin's second form, plugin-check/, picked by installing office-check in place of office: a skill of at most
// 60 words that leaves the writing to the model and names ao look, ao check and ao open. It runs the first form's
// launcher and its table of builds, which the installed copy holds, and the first form's hooks stay the Stop hook alone.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { chmodSync, cpSync, existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";

const REPO = join(import.meta.dirname, "../..");
const CHECK = join(REPO, "plugin-check");
const FORMS = ["plugin", "plugin-check"];
let root = "";
afterEach(() => {
  if (root !== "") rmSync(root, { recursive: true, force: true });
  root = "";
});

const read = (...path: string[]): string => readFileSync(join(REPO, ...path), "utf8");
interface Hooks {
  readonly hooks: Readonly<Record<string, readonly { readonly hooks: readonly { readonly command: string }[] }[]>>;
}
/** The commands a form's hooks run, by event; none where it has no hooks. */
function commandsOf(form: string): Record<string, string[]> {
  if (!existsSync(join(REPO, form, "hooks/hooks.json"))) return {};
  const { hooks } = JSON.parse(read(form, "hooks/hooks.json")) as Hooks;
  return Object.fromEntries(Object.entries(hooks).map(([on, all]) => [on, all.flatMap((h) => h.hooks.map((x) => x.command))]));
}

describe("the plugin's check-first form", () => {
  it("has a skill of at most 60 words, its description among them, that names each of the four formats", () => {
    const [, head = "", body = ""] = read("plugin-check/skills/office/SKILL.md").split("---");
    const description = /description: "(.*)"/u.exec(head)?.[1] ?? "";
    const words = `${description} ${body}`.split(/\s+/u).filter((w) => w !== "");
    expect(words.length, words.join(" ")).toBeLessThanOrEqual(60);
    for (const named of ["Word", "Excel", "PowerPoint", "PDF", "ao look <file>", "ao check <file> --against", "ao open <file>"])
      expect(description).toContain(named);
  });

  it("is listed in the marketplace beside the first form, at the same version", () => {
    const { plugins } = JSON.parse(read(".claude-plugin/marketplace.json")) as { plugins: { name: string; source: string }[] };
    expect(plugins.map((p) => [p.name, p.source])).toEqual([["office", "./plugin"], ["office-check", "./plugin-check"]]);
    const versions = FORMS.map((f) => (JSON.parse(read(f, ".claude-plugin/plugin.json")) as { version: string }).version);
    expect(versions[1]).toBe(versions[0]);
  });

  it("runs, installed as a copy of its folder, the program its own table names", () => {
    root = mkdtempSync(join(tmpdir(), "ao-check-form-"));
    const copy = join(root, "installed");
    cpSync(CHECK, copy, { recursive: true, dereference: true });
    const program = join(root, "heron");
    writeFileSync(program, '#!/bin/sh\necho "heron $*"\n');
    const sha = createHash("sha256").update(readFileSync(program)).digest("hex");
    const builds = ["linux-x64", "linux-arm64", "darwin-arm64", "darwin-x64"].map((p) => `${p} ${sha} ${program}\n`);
    writeFileSync(join(copy, "skills/office/scripts/release.txt"), builds.join(""));
    chmodSync(join(copy, "bin/ao"), 0o755);
    const env = { PATH: process.env["PATH"] ?? "", HOME: root, TMPDIR: root, CLAUDE_PLUGIN_DATA: join(root, "data") };
    const ran = spawnSync("sh", [join(copy, "bin/ao"), "look", "Reeds.docx"], { encoding: "utf8", env });
    expect({ exit: ran.status, out: ran.stdout, err: ran.stderr }).toEqual({ exit: 0, out: "heron look Reeds.docx\n", err: "" });
  });
});

describe("the hooks of each form", () => {
  it.each(FORMS)("of %s are valid JSON and run scripts it holds", (form) => {
    for (const command of Object.values(commandsOf(form)).flat()) {
      const script = /^sh "\$\{CLAUDE_PLUGIN_ROOT\}\/(hooks\/[a-z-]+\.sh)"/u.exec(command)?.[1] ?? "";
      expect(script, command).not.toBe("");
      expect(existsSync(join(REPO, form, script)), command).toBe(true);
    }
  });

  it("of the first form are its Stop hook alone", () => {
    expect(commandsOf("plugin")).toEqual({ Stop: ['sh "${CLAUDE_PLUGIN_ROOT}/hooks/stop.sh"'] });
  });
});
