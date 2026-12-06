// The CallRenderer for each surface, built from the manifests it may name.
import type { CallRenderer, Surface, ToolManifest, ToolName } from "./manifest.ts";

type Named = Pick<ToolManifest, "name" | "wireName" | "cli">;

export function callRenderer(surface: Surface, tools: readonly Named[]): CallRenderer {
  const byName = new Map<string, Named>(tools.map((t) => [t.name, t]));
  const name = (tool: ToolName): string => {
    const t = byName.get(tool);
    if (t === undefined) throw new Error(`no manifest for tool ${tool}`);
    return surface === "mcp" ? t.wireName : `ao ${t.cli.group} ${t.cli.command}`;
  };
  // Longest first, so "doc.edit" never eats the start of a longer name. "doc.edit." at the end of a sentence still matches.
  const known = [...byName.keys()].sort((a, b) => b.length - a.length);
  const pattern =
    known.length === 0
      ? null
      : new RegExp(
          `(?<![\\w.])(${known.map((n) => n.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|")})(?!\\w)`,
          "g",
        );
  return {
    surface,
    name,
    call(tool, input) {
      const json = JSON.stringify(input);
      // Inside single quotes the shell changes nothing, so only the apostrophe needs '\''.
      return surface === "mcp"
        ? `${name(tool)} ${json}`
        : `${name(tool)} --json '${json.replaceAll("'", "'\\''")}'`;
    },
    names(prose) {
      return pattern === null ? prose : prose.replace(pattern, (m) => name(m as ToolName));
    },
  };
}
