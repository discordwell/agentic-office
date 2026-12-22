// A line's look goes in a [ ] before its marker, `[lang es-ES] # Turnos`, as the folder shows it. Written after the
// marker, `# [lang es-ES] Turnos`, a [ ] whose every word is a look word is that look too, where it was saved as the
// heading's first words. A [ ] there that holds any other word stays the line's words.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const para = (style: string | null, text: string): string =>
  `<w:p>${style === null ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** A stable's notice: a heading and a line in English, the same in Spanish, and a list item. */
function notice(): string {
  return wordFile(
    "Stable.docx",
    [
      para("Heading1", "Tack room hours"),
      para(null, "The tack room is open from seven."),
      para("Heading1", "Turnos del guadarnés"),
      para(null, "El guadarnés abre a las siete."),
      para("ListBullet", "Cierre la puerta al salir."),
    ].join(""),
  );
}

/** body.md with the line that ends in `ends` rewritten by `edit` (its anchor kept), then a save. */
async function rewritten(
  file: string,
  ends: string,
  edit: (afterAnchor: string) => string,
): Promise<{ exit: number; text: string }> {
  const path = join(`${file}.ao`, "body.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.endsWith(ends));
  expect(at).toBeGreaterThanOrEqual(0);
  const line = lines[at] ?? "";
  lines[at] = `${line.slice(0, 9)}${edit(line.slice(9))}`;
  writeFileSync(path, lines.join("\n"));
  return runAo(["save", file], NO_RENDERER);
}

/** The paragraph of the saved file that holds `words`: its text, and the languages its runs are marked with. */
function saved(file: string, words: string): { text: string; langs: string[] } {
  const p = (mainXml(file).match(/<w:p[ >].*?<\/w:p>/gsu) ?? []).find((x) => x.includes(words)) ?? "";
  return {
    text: [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""),
    langs: [...p.matchAll(/<w:lang w:val="([^"]+)"/gu)].map((m) => m[1] ?? ""),
  };
}

describe("a look written after a line's marker", () => {
  it("is the heading's look, not its first words, and the folder shows it before the marker", async () => {
    const file = notice();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const s = await rewritten(file, "# Turnos del guadarnés", () => "# [lang es-ES] Turnos del guadarnés");
    expect(s.exit).toBe(0);
    expect(saved(file, "Turnos del guadarnés")).toEqual({
      text: "Turnos del guadarnés",
      langs: ["es-ES"],
    });
    const body = readFileSync(join(`${file}.ao`, "body.md"), "utf8");
    expect(body).toMatch(/^\{[a-z0-9]{6}\} \[lang es-ES\] # Turnos del guadarnés$/mu);
  });

  it("is the heading's look beside a [ ] before the marker", async () => {
    const file = notice();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const s = await rewritten(
      file,
      "# Turnos del guadarnés",
      () => "[centered] # [lang es-ES] Turnos del guadarnés",
    );
    expect(s.exit, s.text).toBe(0);
    expect(saved(file, "Turnos del guadarnés")).toEqual({
      text: "Turnos del guadarnés",
      langs: ["es-ES"],
    });
    const body = readFileSync(join(`${file}.ao`, "body.md"), "utf8");
    expect(body).toMatch(/^\{[a-z0-9]{6}\} \[lang es-ES · centered\] # Turnos del guadarnés$/mu);
  });

  it("is a list item's look where it follows the item's marker or its label", async () => {
    const file = notice();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const shown = readFileSync(join(`${file}.ao`, "body.md"), "utf8")
      .split("\n")
      .find((l) => l.endsWith("Cierre la puerta al salir."));
    const label = /⟨[^⟩]*⟩/u.exec(shown ?? "")?.[0];
    expect(label).toBeDefined();
    const s = await rewritten(
      file,
      "Cierre la puerta al salir.",
      () => `- ${String(label)} [lang es-ES] Cierre la puerta al salir.`,
    );
    expect(s.exit).toBe(0);
    expect(saved(file, "Cierre la puerta")).toEqual({
      text: "Cierre la puerta al salir.",
      langs: ["es-ES"],
    });
  });

  it("stays the line's words where the [ ] holds a word that is no look word", async () => {
    const file = notice();
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const s = await rewritten(file, "# Tack room hours", () => "# [winter] Tack room hours");
    expect(s.exit).toBe(0);
    expect(saved(file, "Tack room hours")).toEqual({ text: "[winter] Tack room hours", langs: [] });
  });
});
