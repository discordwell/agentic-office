// Notes through ao's PDF folder. The agent's own notes stay its own to edit, unsigned or reopened after a close
// without --author; another person's note stays read only.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { diskHost, useHost } from "@agentic-office/host/host";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** One Letter page of Helvetica lines, with a note another person signed on it, and what else `drawn` draws. */
function memo(lines: readonly string[], drawn = ""): Uint8Array {
  const text = [
    ...lines.map((l, i) => `BT /F1 11 Tf 72 ${700 - 18 * i} Td (${l}) Tj ET`),
    drawn,
  ].join("\n");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", text),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Annot /Subtype /Text /Rect [560 740 580 760] /Contents (Check the date.) /T (Clerk) >>",
  ]);
}

const LINES = ["Rent rises in May.", "The deposit is two months.", "Repairs are shared."];
const lineOf = (notes: string, ends: string): string =>
  notes.split("\n").find((l) => l.endsWith(ends)) ?? "";
const anchorOf = (line: string): string => /^\{(\w{6})\}/u.exec(line)?.[1] ?? "";

describe("a note ao wrote", () => {
  it("stays the agent's after a close, unsigned or signed, and another's stays read only", async () => {
    const file = written("Memo.pdf", memo(LINES));
    const notes = join(`${file}.ao`, "notes.md");
    await runAo(["open", file], {});
    appendFileSync(notes, 'on page 1 "Rent rises": Ask for the old figure.\n');
    expect((await runAo(["save", file, "--close"], {})).exit).toBe(0);
    await runAo(["open", file], {});
    appendFileSync(notes, 'on page 1 "deposit": Signed one.\n');
    expect((await runAo(["save", file, "--author", "Pat Q. Doe", "--close"], {})).exit).toBe(0);

    await runAo(["open", file], {});
    const text = readFileSync(notes, "utf8");
    const unsigned = lineOf(text, "Ask for the old figure.");
    const signed = lineOf(text, "Signed one.");
    expect(unsigned).not.toContain("(read only)");
    expect(signed).toContain("written by ao as Pat Q. Doe");
    expect(signed).not.toContain("(read only)");
    expect(lineOf(text, "Check the date.")).toContain("by Clerk");
    expect(lineOf(text, "Check the date.")).toContain("(read only)");

    const edited = text
      .split("\n")
      .filter((l) => l !== signed)
      .map((l) => (l === unsigned ? l.replace("Ask for the old figure.", "Ask for May's.") : l))
      .join("\n");
    writeFileSync(notes, edited);
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toContain("a note changed");
    expect(said.text).toContain("a note removed");
    const after = readFileSync(notes, "utf8");
    expect(lineOf(after, "Ask for May's.")).toContain(`{${anchorOf(unsigned)}}`);
    expect(after).not.toContain("Signed one.");
  });
});

describe("a note saved over a host whose actor names a person", () => {
  afterEach(() => useHost(diskHost));
  it("is signed by that person, as the receipt says", async () => {
    useHost({
      ...diskHost,
      actor: () => ({ principal: "local", kind: "agent", author: "Helper agent (Ada Lovelace)" }),
    });
    const file = written("Memo.pdf", memo(LINES));
    await runAo(["open", file], {});
    appendFileSync(join(`${file}.ao`, "notes.md"), 'on page 1 "deposit": Two months?\n');
    const said = await runAo(["save", file, "--close"], {});
    expect(said.exit).toBe(0);
    expect(said.text).toContain('The new notes are signed "Ada Lovelace".');
    await runAo(["open", file], {});
    const notes = readFileSync(join(`${file}.ao`, "notes.md"), "utf8");
    expect(lineOf(notes, "Two months?")).toContain("written by ao as Ada Lovelace");
  });
});

describe("a black box the page draws", () => {
  it("has an anchor in its page's file, and a note on that anchor is about the box", async () => {
    const file = written("Memo.pdf", memo(LINES, "0 g 200 646 120 14 re f"));
    await runAo(["open", file], {});
    const page = readFileSync(join(`${file}.ao`, "pages/01.md"), "utf8");
    const box = /^\{(\w{6})\} \(a black box drawn in the page's content/mu.exec(page)?.[1];
    expect(box).toBeDefined();
    appendFileSync(join(`${file}.ao`, "notes.md"), `printed on {${box ?? ""}}: Kept back.\n`);
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toContain(`a printed note added on page 1, on the black box {${box ?? ""}}`);
    const notes = readFileSync(join(`${file}.ao`, "notes.md"), "utf8");
    expect(lineOf(notes, "Kept back.")).toContain(`on the black box {${box ?? ""}}`);
  });
});

describe("a reply to another's note", () => {
  it("is written in reply to it, and reads back as its reply", async () => {
    const file = written("Memo.pdf", memo(LINES));
    await runAo(["open", file], {});
    const notes = join(`${file}.ao`, "notes.md");
    const clerk = anchorOf(lineOf(readFileSync(notes, "utf8"), "Check the date."));
    appendFileSync(notes, `reply on {${clerk}}: The date is right.\n`);
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toContain("a note added as a reply");
    expect(lineOf(readFileSync(notes, "utf8"), "The date is right.")).toContain(
      `replying to {${clerk}}`,
    );
  });
});

describe("a PDF's last save", () => {
  it("is taken back by ao undo, and the folder is laid out from the file before it", async () => {
    const file = written("Memo.pdf", memo(LINES));
    const before = readFileSync(file);
    await runAo(["open", file], {});
    appendFileSync(join(`${file}.ao`, "notes.md"), 'on page 1 "deposit": Two months?\n');
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const undone = await runAo(["undo", file], {});
    expect(undone.exit).toBe(0);
    expect(readFileSync(file).equals(before)).toBe(true);
    expect(readFileSync(join(`${file}.ao`, "notes.md"), "utf8")).not.toContain("Two months?");
  });
});

describe("ao look on a PDF", () => {
  it("names the drawings' folder on its last line", async () => {
    const file = written("Memo.pdf", memo(LINES));
    const said = await runAo(["look", file], {});
    expect(said.exit).toBe(0);
    expect(said.text.split("\n").at(-1)).toContain(`${file}.pages`);
  });
});

describe("a note's icon far from its words", () => {
  it("is named in the receipt with how far it is", async () => {
    const long = "The tenant pays the rent on the first day of each month by transfer.";
    const file = written("Memo.pdf", memo([long, long, long]));
    await runAo(["open", file], {});
    appendFileSync(
      join(`${file}.ao`, "notes.md"),
      'icon on page 1 "rent on the" #2: Which account?\n',
    );
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(
      /a note added on page 1, on "rent on the"; its icon is [^;\n]+, \d\.\d in away/u,
    );
  });
});
