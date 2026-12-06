// A paragraph taken out with a comment an earlier save put on it takes the comment's thread with it. The save's record
// never places that thread nowhere (nth 0), which its schema refuses and which would leave the folder unreadable.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;

describe("a paragraph taken out with a comment on it", () => {
  it("takes the thread with it, and the folder goes on", async () => {
    const file = wordFile(
      "Terms.docx",
      `${para("Alpha.")}${para("Pay within 45 days.")}${para("End.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.endsWith("Pay within 45 days.") ? [l, '↳ comment on "45 days": Check the terms.'] : [l],
      ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.filter((l) => !l.includes("45 days")));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(mainXml(file)).not.toContain("45 days");
    expect((await runAo(["open", file], {})).exit).toBe(0);
  });
});
