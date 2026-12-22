// A file that does not open is answered in one line, whatever the command: what is wrong with it and what makes it
// open, no trace of the program's own, and no folder left beside it.
import { existsSync, readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { docxStarter, pptxStarter, xlsxStarter } from "@agentic-office/service/core";
import { compoundFile } from "../../engine/service/src/core/opc/packages.fixture.ts";
import { deckBytes } from "../../engine/service/src/core/pml/deck.fixture.ts";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);

const bytes = (text: string): Uint8Array => new TextEncoder().encode(text);
const WHOLE = { docx: docxStarter("letter").slice(), xlsx: xlsxStarter(), pptx: pptxStarter() } as const;
const IS = { docx: ["a Word file", "Word"], xlsx: ["a workbook", "Excel"], pptx: ["a deck", "PowerPoint"] } as const;

/** The one line a command answers such a file with. */
async function told(args: readonly string[]): Promise<string> {
  const out = await ao(...args);
  expect(out.exit).toBe(2);
  expect(out.text.trimEnd().split("\n")).toHaveLength(1);
  expect(out.text).not.toMatch(/ver-|central directory|OLE2|\bat \w+ \(/u);
  return out.text;
}

describe.each(["docx", "xlsx", "pptx"] as const)("a .%s that does not open", (kind) => {
  const [what, program] = IS[kind];
  const files = {
    cut: [WHOLE[kind].slice(0, Math.round(WHOLE[kind].length * 0.7)), "is cut short, as a download that stopped leaves a file"],
    empty: [new Uint8Array(), "is empty, 0 bytes"],
    page: [bytes("<html><body>Sign in to go on</body></html>"), `is not ${what}, though its name says so: it holds plain text`],
    print: [bytes("%PDF-1.7\n"), `is not ${what}, though its name says so: it is a PDF`],
    locked: [compoundFile(["EncryptionInfo", "EncryptedPackage"]), `opens only with a password, and ao opens no such file. Open it in ${program}, save a copy without the password`],
  } as const;

  it.each(Object.entries(files))("is told so by ao open and ao look: %s", async (name, [was, says]) => {
    const file = written(`${name}.${kind}`, was);
    for (const verb of ["open", "look"]) expect(await told([verb, file])).toContain(`ao: ${name}.${kind} ${says}`);
    expect(readdirSync(dirname(file))).toEqual([`${name}.${kind}`]);
  });
});

describe("a file that does not open", () => {
  it("gives no look to a new one, and nothing is made", async () => {
    for (const kind of ["docx", "pptx"] as const) {
      const like = written(`minutes.${kind}`, compoundFile(["EncryptionInfo", "EncryptedPackage"]));
      const file = join(dirname(like), `new.${kind}`);
      expect(await told(["new", file, "--like", like])).toMatch(/opens only with a password.*Nothing was made\.$/u);
      expect(existsSync(file)).toBe(false);
    }
  });

  it("is not searched as one that holds none of the words", async () => {
    for (const kind of ["docx", "pptx"] as const)
      expect(await told(["find", written(`log.${kind}`, WHOLE[kind].slice(0, 900)), "tide"])).toContain(`log.${kind} is cut short`);
  });

  it("is told what reading it shows, and how it opens", async () => {
    const strict = written("Strict.pptx", deckBytes({ slides: [{ id: 256, part: 1, shapes: "" }], strict: true }));
    const says = "is a Strict Open XML file, a form ao does not read: open it in PowerPoint or LibreOffice, save it as PowerPoint Presentation (.pptx), and give ao that copy";
    expect(await told(["open", strict])).toContain(`Strict.pptx ${says}`);
    expect(readdirSync(dirname(strict))).toEqual(["Strict.pptx"]);
    expect(await told(["new", join(dirname(strict), "new.pptx"), "--like", strict])).toContain(`Strict.pptx gives no look: it ${says}`);
  });

  it("of an older form under a new name is told what it is", async () => {
    const old = written("Skiffs.docx", bytes(String.raw`{\rtf1\ansi Skiffs for June}`));
    expect(await told(["open", old])).toContain("Skiffs.docx is a Rich Text file, though its name says .docx. Name it Skiffs.rtf, and ao new --from makes a Word file from it");
  });
});
