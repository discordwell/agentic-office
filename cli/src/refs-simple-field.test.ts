// A cross-reference as other tools write one, a w:fldSimple round its result: a save that changes numbers writes the
// new one into it too.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { line, pierRules, refsShown } from "./testing/numbered-refs.ts";
import { run } from "./testing/toc.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const file = (): string =>
  pierRules(
    line(`${run("Lamps, clause ")}<w:fldSimple w:instr=" REF _Ref104 \\r \\h ">${run("4")}</w:fldSimple>${run(", are lit.")}`),
  );
/** "Swimming" and its text taken out, so that clause 4 is clause 3. */
const shorter = (lines: string[]): string[] =>
  lines.filter((l) => !l.endsWith("Swimming") && !l.includes("No one swims"));

describe("a cross-reference in a simple field", () => {
  for (const track of [[], ["--track"]] as const)
    it(`takes its clause's new number${track.length === 0 ? "" : ", tracked"}`, async () => {
      const f = file();
      expect((await runAo(["open", f], {})).exit).toBe(0);
      editBody(f, shorter);
      const { exit, text } = await runAo(["save", f, ...track], {});
      expect(exit, text).toBe(0);
      expect(refsShown(f).at(-1)).toBe("3");
      const field = /<w:fldSimple [^>]*>(.*?)<\/w:fldSimple>/su.exec(mainXml(f))?.[1] ?? "";
      expect(field.replace(/<w:del [\s\S]*?<\/w:del>/gu, "").replace(/<[^>]*>/gu, "")).toBe("3");
    });
});
