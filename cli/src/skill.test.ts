// The plugin: one, as the marketplace lists it, whose skill for ao has at most 60 words, leaves the writing to the model
// and names ao look, ao check and ao open. Its hooks run scripts it holds, and an installed copy of its folder runs the
// program its own table names.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { chmodSync, cpSync, existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { AO_INSTRUCTIONS } from "./mcp.ts";

const REPO = join(import.meta.dirname, "../..");
let root = "";
afterEach(() => {
  if (root !== "") rmSync(root, { recursive: true, force: true });
  root = "";
});

const read = (...path: string[]): string => readFileSync(join(REPO, ...path), "utf8");
interface Hooks {
  readonly hooks: Readonly<Record<string, readonly { readonly hooks: readonly { readonly command: string }[] }[]>>;
}

describe("the plugin", () => {
  it("has a skill of at most 60 words, its description among them, that names each of the four formats, and tracked changes once", () => {
    const [, head = "", body = ""] = read("plugin/skills/office/SKILL.md").split("---");
    const description = /description: "(.*)"/u.exec(head)?.[1] ?? "";
    const words = `${description} ${body}`.split(/\s+/u).filter((w) => w !== "");
    expect(words.length, words.join(" ")).toBeLessThanOrEqual(60);
    for (const named of ["Word", "Excel", "PowerPoint", "PDF", "ao look <file>", "ao check <file> --against", "ao open <file>"])
      expect(description).toContain(named);
    const said = (text: string): number => text.match(/track|redline/giu)?.length ?? 0;
    expect({ description: said(description), body: said(body), mcp: said(AO_INSTRUCTIONS) }).toEqual({ description: 1, body: 0, mcp: 0 });
  });

  it("is the one the marketplace lists", () => {
    const { plugins } = JSON.parse(read(".claude-plugin/marketplace.json")) as { plugins: { name: string; source: string }[] };
    expect(plugins.map((p) => [p.name, p.source])).toEqual([["office", "./plugin"]]);
    expect((JSON.parse(read("plugin/.claude-plugin/plugin.json")) as { name: string }).name).toBe("office");
  });

  it("runs, installed as a copy of its folder, the program its own table names", () => {
    root = mkdtempSync(join(tmpdir(), "ao-plugin-"));
    const copy = join(root, "installed");
    cpSync(join(REPO, "plugin"), copy, { recursive: true, dereference: true });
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

  it("has hooks that run scripts it holds", () => {
    const { hooks } = JSON.parse(read("plugin/hooks/hooks.json")) as Hooks;
    expect(Object.keys(hooks)).toEqual(["UserPromptSubmit", "PreToolUse", "PostToolUse", "PostToolUseFailure", "SessionEnd", "Stop"]);
    // A command that ends in an error, as one that ao check ends with something to mend, has written documents too.
    expect(hooks["PostToolUseFailure"]).toEqual(hooks["PostToolUse"]);
    for (const { command } of Object.values(hooks).flat().flatMap((h) => h.hooks)) {
      const script = /^sh "\$\{CLAUDE_PLUGIN_ROOT\}\/(hooks\/[a-z-]+\.sh)"/u.exec(command)?.[1] ?? "";
      expect(script, command).not.toBe("");
      expect(existsSync(join(REPO, "plugin", script)), command).toBe(true);
    }
  });
});
