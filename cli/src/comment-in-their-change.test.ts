// A comment whose words start or end inside another author's pending change is no change of the file's look: a save
// that adds it, alone or with a tracked edit that puts that author's words back, writes it, in the folder that saved
// that author's change too. The change keeps its author and date on both sides of the comment's marker, and the
// comment its words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  removeCopies();
});

const ORLA = "Orla Wendby";
const DACE = "Dace Prewitt";

/** ao on `file`, its changes and comments dated `day` of December 2026, as a person's edits days apart are. */
function ao(file: string, day: number, ...args: string[]) {
  vi.stubEnv("SOURCE_DATE_EPOCH", String(Date.UTC(2026, 11, day) / 1000));
  return runAo([args[0] ?? "", file, ...args.slice(1)], {});
}

/** A new file of a heading and `lines`, saved and closed. */
async function plain(lines: readonly string[]): Promise<string> {
  const file = written("Mooring terms.docx", new Uint8Array());
  rmSync(file);
  expect((await ao(file, 1, "new")).exit).toBe(0);
  writeFileSync(`${file}.ao/body.md`, ["# Terms", ...lines, ""].join("\n"));
  expect((await ao(file, 1, "save", "--close")).exit).toBe(0);
  return file;
}

/** body.md with `from` replaced by `to`. */
function edit(file: string, from: string, to: string): void {
  const path = `${file}.ao/body.md`;
  const text = readFileSync(path, "utf8");
  expect(text).toContain(from);
  writeFileSync(path, text.replace(from, to));
}

/** body.md with `line` added under the line that holds `words`, after its ↳ lines. */
function under(file: string, words: string, line: string): void {
  const path = `${file}.ao/body.md`;
  const lines = readFileSync(path, "utf8").split("\n");
  let at = lines.findIndex((l) => l.includes(words)) + 1;
  expect(at).toBeGreaterThan(0);
  while (lines[at]?.trimStart().startsWith("↳") === true) at++;
  writeFileSync(path, [...lines.slice(0, at), `  ${line}`, ...lines.slice(at)].join("\n"));
}

/** Each pending change's author and words, in order. */
const changes = (xml: string): string[] =>
  [...xml.matchAll(/<w:(ins|del) w:id="\d+" w:author="([^"]+)"[^>]*>([\s\S]*?)<\/w:\1>/gu)].map(
    (m) =>
      `${m[1]} ${m[2]} "${[...(m[3] ?? "").matchAll(/<w:(?:t|delText)[^>]*>([^<]*)</gu)].map((t) => t[1]).join("")}"`,
  );

describe("a comment on another author's pending words", () => {
  it("is written by a save of the comment alone, in the folder that saved the change", async () => {
    const file = await plain(["Boats are moored bow to the quay.", "Fees fall due each spring."]);
    expect((await ao(file, 2, "open")).exit).toBe(0);
    edit(file, "bow to the quay.", "bow to the quay, unless the harbour lamp is lit.");
    expect((await ao(file, 2, "save", "--track", "--author", ORLA)).exit).toBe(0);
    under(file, "harbour lamp is lit", '↳ comment on "unless the harbour lamp": Which lamp is meant?');
    const out = await ao(file, 3, "save", "--author", DACE);
    expect(out.text).not.toContain("Reject in Word");
    expect(out.exit, out.text).toBe(0);
    expect(partText(file, "/word/comments.xml")).toContain("Which lamp is meant?");
    expect(partText(file, "/word/comments.xml")).toContain(`w:author="${DACE}"`);
    const kept = changes(mainXml(file));
    expect(kept.every((c) => c.startsWith(`ins ${ORLA} `))).toBe(true);
    expect(kept.map((c) => c.slice(`ins ${ORLA} `.length).replaceAll('"', "")).join("")).toBe(
      ", unless the harbour lamp is lit",
    );
  });

  it("is written with a tracked edit that puts that author's words back", async () => {
    const was =
      "The crew shall meet before 3 May 2031 to decide whether to renew this lease. Neither crew is bound to renew it.";
    const now =
      "This lease shall renew itself each year unless either crew gives two months notice, and the fee shall be 900 a year.";
    const file = await plain([was, "Fees fall due each spring."]);
    expect((await ao(file, 2, "open", "--track", "--author", ORLA)).exit).toBe(0);
    edit(file, was, now);
    expect((await ao(file, 2, "save", "--track", "--author", ORLA, "--close")).exit).toBe(0);
    expect((await ao(file, 3, "open", "--track", "--author", DACE)).exit).toBe(0);
    edit(file, now, was);
    under(file, was, '↳ comment on "The crew shall meet before 3 May 2031": As first agreed.');
    const out = await ao(file, 3, "save", "--track", "--author", DACE);
    expect(out.text).not.toContain("Reject in Word");
    expect(out.exit, out.text).toBe(0);
    expect(partText(file, "/word/comments.xml")).toContain("As first agreed.");
    expect(mainXml(file)).toContain(`w:author="${DACE}"`);
  });
});
