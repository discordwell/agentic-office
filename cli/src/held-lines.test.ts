// A save that writes some lines and holds new lines back with a refused one names every line it did not write, so the
// agent need not find them by drawing the pages: new lines at the start, middle and end of the body, in a list and in a
// new table, with the refused line first, inside or last in its run.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** Every body.md line number the receipt names, as "body.md line 4" or "body.md lines 2, 5 to 7". */
function named(receipt: string): Set<number> {
  const out = new Set<number>();
  for (const m of receipt.matchAll(/body\.md lines? (\d+(?: to \d+)?(?:, \d+(?: to \d+)?)*)/gu))
    for (const run of (m[1] ?? "").split(", ")) {
      const [a = 0, z = a] = run.split(" to ").map(Number);
      for (let n = a; n <= z; n++) out.add(n);
    }
  return out;
}

/** The new lines of body.md as the agent wrote them, by line number: none anchored, nor the section's own line. */
const newLines = (file: string): Map<number, string> =>
  new Map(
    readFileSync(`${file}.ao/body.md`, "utf8")
      .split("\n")
      .flatMap((l, i) => (/^\{[0-9a-z]{6}\}|^\[|^$/u.test(l) ? [] : [[i + 1, l] as const])),
  );

/** The saved body's words, its runs joined: an edit within a line is written as runs of its own. */
const textOf = (file: string): string => mainXml(file).replaceAll(/<[^>]+>/gu, "");

/** The lines whose words the saved file does not hold. */
const unwritten = (
  file: string,
  lines: Map<number, string>,
  words: (l: string) => string,
): number[] => [...lines].flatMap(([n, l]) => (textOf(file).includes(words(l)) ? [] : [n]));

describe("a save that holds lines back names each one", () => {
  it("new lines held at the start, middle and end of the body, and in a list", async () => {
    const base = ["Alpha.", "Mid.", "Plain one.", "Edit me.", "Plain two.", "Omega."];
    const file = wordFile("Notes.docx", base.map(para).join(""));
    await runAo(["open", file], {});
    const link = (k: string): string => `[${k}](https://example.org/${k})`;
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        l.endsWith(" Alpha.")
          ? [`Start ${link("s")} refused.`, "Start one held.", "Start two held.", l]
          : l.endsWith(" Mid.")
            ? [l, "- Point one held.", `- Point ${link("p")} refused.`, "- Point two held."]
            : l.includes("⟦end of the document⟧")
              ? ["End one held.", "End two held.", `End ${link("e")} refused.`, l]
              : [l.replace(" Edit me.", " Edit me, written.")],
      ),
    );
    const lines = newLines(file);
    const saved = await runAo(["save", file], {});
    const left = unwritten(file, lines, (l) => l.replace(/^- /u, ""));
    expect(textOf(file)).toContain("Edit me, written.");
    expect(left.length).toBeGreaterThanOrEqual(6);
    const unnamed = left.filter((n) => !named(saved.text).has(n));
    expect(unnamed, saved.text).toEqual([]);
  });

  it("rows of a new table held with a refused row", async () => {
    const base = ["Rates follow.", "Plain.", "Edit me.", "End."];
    const file = wordFile("Rates.docx", base.map(para).join(""));
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        l.endsWith(" Rates follow.")
          ? [
              l,
              "| Band held | Rate held |",
              "| Low held | [one](https://example.org/r) |",
              "| High held | Two held |",
            ]
          : [l.replace(" Edit me.", " Edit me, written.")],
      ),
    );
    const lines = newLines(file);
    const saved = await runAo(["save", file], {});
    const left = unwritten(file, lines, (l) => l.split(" | ")[0]?.slice(2) ?? l);
    expect(textOf(file)).toContain("Edit me, written.");
    expect(left.length).toBeGreaterThan(0);
    const unnamed = left.filter((n) => !named(saved.text).has(n));
    expect(unnamed, saved.text).toEqual([]);
  });
});
