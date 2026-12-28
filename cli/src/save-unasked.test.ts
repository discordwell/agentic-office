// A save proves what it left alone. A part of the file that no line asked for and that changed all the same refuses the
// save, and nothing is written; the receipt once left that part out of what it calls unchanged, and said no more of it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import type { DocSession, FinishInput } from "@agentic-office/contracts";
import type { SaveResult } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { removeCopies } from "./testing/files.ts";
import { para, table } from "./testing/nested.ts";
import { statedTurn, type Stated } from "./testing/stated.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const letter = (): string =>
  wordFile(
    "Letter.docx",
    [para("The meeting is on Monday."), table([[para("Oars"), para("Loft")], [para("Ropes"), para("Shed")]], 4500), para("Bring the plans of the shed.")].join(""),
    para("Heron Rowers"),
  );

/** The session with one more operation in every batch it is sent: what a fault of the save's own would write. */
const straying = (doc: DocSession, more: () => DocOp): DocSession =>
  new Proxy(doc, {
    get: (of, key) => {
      const own = Reflect.get(of, key) as unknown;
      if (typeof own !== "function") return own;
      if (key !== "apply") return own.bind(of) as unknown;
      const apply: DocSession["apply"] = (file, batch, call) =>
        of.apply(file, { ...batch, ops: [...batch.ops, more()] }, call);
      return apply;
    },
  });

/** The anchor of the first line of this file of the folder that holds these words. */
const anchorAt = (file: string, path: string, words: string): AnchorId => {
  const line = readFileSync(join(`${file}.ao`, path), "utf8").split("\n").find((l) => l.includes(words)) ?? "";
  return (/^\{([0-9a-z]{6})\}/u.exec(line)?.[1] ?? "") as AnchorId;
};
/** One word of the first paragraph changed and saved. */
async function saved(t: Stated, anchor: AnchorId): Promise<SaveResult> {
  t.edit((lines) => lines.map((l) => l.replace("Monday", "Tuesday")));
  const claim: FinishInput = { outcome: "edited", changes: [{ anchor, now: "Tuesday", summary: "the new day" }] };
  return t.save(claim);
}

const STRAYS = [
  ["a page header", "header-footer.md", "Heron Rowers", "a page header (header-footer.md line 1)"],
  ["another paragraph", "body.md", "Bring the plans", "the body (body.md line 5)"],
] as const;

describe("a save whose writing changes what no line asks for", () => {
  for (const [name, path, words, part] of STRAYS)
    it(`writes nothing, and names it: ${name}`, async () => {
      const file = letter();
      const was = readFileSync(file);
      const t = await statedTurn(file, "direct", {}, (doc) =>
        straying(doc, () => ({ op: "set_paragraph", anchor: anchorAt(file, path, words), align: "center" })),
      );
      const r = await saved(t, anchorAt(file, "body.md", "Monday"));
      expect(r.outcome).toBe("refused");
      expect(t.text(r)).toContain(`The save would have changed ${part} too, which no line asks for. Nothing was saved.`);
      expect(readFileSync(file).equals(was)).toBe(true);
      expect(t.body()).toContain("Tuesday");
    });
});
