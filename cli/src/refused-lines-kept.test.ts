// A save that writes some lines and refuses others leaves each refused line in the folder exactly as the agent wrote
// it, on the line the receipt names, in styles.md as in body.md and header-footer.md: no other line takes its words,
// the lines around it read as the saved file gives them, and a save with no edit after it refuses the same lines with
// the same words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BODY = [
  "# Skerrin crossing notes",
  "The early boat leaves the slipway at 07.40 and comes back at 16.15.",
  "- Prams ride on the lower deck.",
  "- Oars stay in the shed by the steps.",
  "- Crabs are landed at the far quay.",
  "[Letter portrait · margins 72 pt] ⟦end of the document⟧",
];
const NOT_WRITTEN = "Not written, and left in your files as you wrote them:";

const at = (file: string, name: string): string => join(`${file}.ao`, name);
const linesOf = (file: string, name: string): string[] =>
  readFileSync(at(file, name), "utf8").split("\n");
/** The folder file's lines through `change`, written as an agent's editor leaves them; those lines. */
function edited(file: string, name: string, change: (lines: string[]) => string[]): string[] {
  const out = change(linesOf(file, name));
  writeFileSync(at(file, name), out.join("\n"));
  return out;
}

/** A new memo of a heading, a paragraph and a bulleted list, saved once with `footer` its header-footer.md. */
async function memo(footer?: string): Promise<string> {
  const file = written("crossing notes.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  writeFileSync(at(file, "body.md"), `${BODY.join("\n")}\n`);
  if (footer !== undefined) writeFileSync(at(file, "header-footer.md"), `${footer}\n`);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

/** The lines of a receipt's list of refused lines: after its heading, or after a refused save's first line. */
function refusals(receipt: string): string[] {
  const lines = receipt.split("\n");
  const from = lines[0]?.startsWith("Not saved:") ? 0 : lines.indexOf(NOT_WRITTEN);
  const out: string[] = [];
  for (const l of from < 0 ? [] : lines.slice(from + 1)) {
    if (!/^(- | {2})/u.test(l)) break;
    out.push(l);
  }
  return out;
}
/** Each line a receipt says it left as written, "styles.md line 5", as file and number. */
const leftLines = (receipt: string): { readonly name: string; readonly line: number }[] =>
  refusals(receipt).flatMap((l) => {
    const m = /^- (\S+\.md) line (\d+): /u.exec(l);
    return m === null ? [] : [{ name: m[1] ?? "", line: Number(m[2]) }];
  });

/**
 * The partial save of the folder as edited: the folder's line at each number its receipt names holds a line in
 * `wrote` (the refused lines as the agent wrote them), each once; then a save with no edit names the same refusals.
 */
async function keptAsWritten(file: string, wrote: Readonly<Record<string, readonly string[]>>) {
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain(NOT_WRITTEN);
  const named = leftLines(saved.text);
  const held = named.map((n) => linesOf(file, n.name)[n.line - 1]);
  const expected = Object.entries(wrote).flatMap(([name, lines]) =>
    lines.map((l) => ({ name, l })),
  );
  expect(named.map((n) => n.name).sort()).toEqual(expected.map((x) => x.name).sort());
  expect([...held].sort()).toEqual(expected.map((x) => x.l).sort());
  const again = await runAo(["save", file], {});
  expect(again.text).toMatch(/^Not saved: nothing was written/u);
  expect(refusals(again.text)).toEqual(refusals(saved.text));
  return saved.text;
}

const markerOf = (l: string): string => /^(no marker|#+|-|\[[^\]]+\])\s/u.exec(l)?.[1] ?? "";
/** The style a styles.md line of this marker names. */
const styleOn = (lines: readonly string[], marker: string): string =>
  /^\S+(?: marker)?\s+([^·]+?) ·/u.exec(lines.find((l) => markerOf(l) === marker) ?? "")?.[1] ?? "";

it("keeps a list line given another style's name as written, and no other line: an edited list of unused styles is put back", async () => {
  const file = await memo();
  edited(file, "body.md", (ls) => ls.map((l) => l.replace("07.40", "07.55")));
  const before = linesOf(file, "styles.md");
  const plain = styleOn(before, "no marker");
  const list = styleOn(before, "-");
  const wrote = edited(file, "styles.md", (ls) =>
    ls.map((l) =>
      markerOf(l) === "-"
        ? l.replace(`${list} · list ⟨•⟩`, `${plain} · list ⟨1.⟩`)
        : l.includes("on no line yet:")
          ? l.replace(/ · \[[^\]]+\]$/u, "")
          : l,
    ),
  );
  const changed = wrote.filter((l, k) => l !== before[k]);
  expect(changed).toHaveLength(2);
  const refused = changed.filter((l) => markerOf(l) === "-");
  await keptAsWritten(file, { "styles.md": refused });
  const now = linesOf(file, "styles.md");
  const unused = (ls: readonly string[]) => ls.find((l) => l.includes("on no line yet:"));
  expect(unused(now)).toBe(unused(before));
  expect(now.find((l) => markerOf(l) === "no marker")).toBe(
    before.find((l) => markerOf(l) === "no marker"),
  );
  expect(now.filter((l) => markerOf(l) === "-")).toEqual(refused);
  expect(linesOf(file, "body.md").join("\n")).toContain("07.55");
});

it("keeps two refused style lines the agent swapped in the order it wrote them", async () => {
  const file = await memo();
  edited(file, "body.md", (ls) => ls.map((l) => l.replace("07.40", "07.55")));
  const before = linesOf(file, "styles.md");
  const [a, b] = [
    before.findIndex((l) => markerOf(l) === "no marker"),
    before.findIndex((l) => markerOf(l) === "#"),
  ];
  const wrote = edited(file, "styles.md", (ls) => {
    const out = [...ls];
    out[a] = `${ls[b] ?? ""} · hyphenated`;
    out[b] = `${ls[a] ?? ""} · small caps`;
    return out;
  });
  await keptAsWritten(file, { "styles.md": [wrote[a] ?? "", wrote[b] ?? ""] });
  expect(linesOf(file, "styles.md").slice(a, b + 1)).toEqual(wrote.slice(a, b + 1));
});

it("keeps a refused style line the agent added where it added it", async () => {
  const file = await memo();
  edited(file, "body.md", (ls) => ls.map((l) => l.replace("07.40", "07.55")));
  const added = "[Skerrin quote]     Smalt 12 italic";
  const wrote = edited(file, "styles.md", (ls) => {
    const k = ls.findIndex((l) => l.includes("on no line yet:"));
    return [...ls.slice(0, k), added, ...ls.slice(k)];
  });
  await keptAsWritten(file, { "styles.md": [added] });
  expect(linesOf(file, "styles.md").indexOf(added)).toBe(wrote.indexOf(added));
});

it("keeps a refused footer line as written beside a written body edit", async () => {
  const file = await memo("[section 1 · footer · right-aligned] ⟦field PAGE⟧");
  edited(file, "body.md", (ls) => ls.map((l) => l.replace("07.40", "07.55")));
  const wrote = edited(file, "header-footer.md", (ls) =>
    ls.map((l) => l.replace("⟦field PAGE:", "⟦field PAGES:")),
  );
  await keptAsWritten(file, { "header-footer.md": wrote.filter((l) => l.includes("PAGES")) });
  expect(linesOf(file, "body.md").join("\n")).toContain("07.55");
});

it("names a refused line by where it stands once the save laid out the lines above it anew", async () => {
  const file = await memo();
  const body = edited(file, "body.md", (ls) =>
    ls.flatMap((l) =>
      l.includes("Oars stay")
        ? ["| Berth | Craft |", "| East | 4 |", l.replace("⟨•⟩", "⟨x⟩")]
        : l.includes("Prams ride")
          ? ["## Smalt and tar", l]
          : [l],
    ),
  );
  const styles = edited(file, "styles.md", (ls) =>
    ls.map((l) => (markerOf(l) === "-" ? l.replace("list ⟨•⟩", "list ⟨◦⟩") : l)),
  );
  await keptAsWritten(file, {
    "body.md": body.filter((l) => l.includes("⟨x⟩")),
    "styles.md": styles.filter((l) => l.includes("⟨◦⟩")),
  });
});
