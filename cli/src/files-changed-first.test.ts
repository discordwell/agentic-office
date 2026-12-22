// A save that takes a Word file's text past one body file's size, or under it, changes the folder's files: its first line
// says so, with the names, since the agent's next edit goes to one of them; one written to a file that went is named too.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { inFolderOrder } from "@agentic-office/service/folder";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const entry = (n: number): string =>
  `Entry ${n} of the ferry log gives the hour, the tide and the number of boats at the slip.`;
const part = (title: string, from: number): string =>
  [
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${title}</w:t></w:r></w:p>`,
    ...[...Array(50).keys()].map((k) => `<w:p><w:r><w:t>${entry(from + k)}</w:t></w:r></w:p>`),
  ].join("");
const MORE = [...Array(40).keys()].map((k) => entry(900 + k));

describe("a save that lays the text out in other files", () => {
  for (const track of [[], ["--track"]])
    it(`names them in its first line${track.length > 0 ? ", tracked" : ""}`, async () => {
      const file = wordFile("Ferry log.docx", part("Spring", 100) + part("Autumn", 200));
      await runAo(["open", file, ...track], {});
      expect(bodyFiles(file)).toEqual(["body.md"]);
      editBody(file, inserted(entry(149), ...MORE));
      const split = await runAo(["save", file], {});
      expect(split.exit, split.text).toBe(0);
      const parts = bodyFiles(file).sort(inFolderOrder);
      expect(parts.length).toBeGreaterThan(1);
      expect(split.text.split("\n")[0]).toMatch(/^Saved Ferry log\.docx: 40 changes, /u);
      expect(split.text.split("\n")[0]).toContain(
        ` No longer in the folder: body.md. The text no longer fits one file, and is in ${parts.join(", ")}.`,
      );
      expect(split.text.match(/No longer in the folder/gu)).toHaveLength(1);
      if (track.length > 0) return;
      editBody(file, (lines) => lines.filter((l) => !/Entry 9\d\d /u.test(l)));
      const joined = await runAo(["save", file], {});
      expect(bodyFiles(file)).toEqual(["body.md"]);
      expect(joined.text.split("\n")[0]).toContain(
        ` No longer in the folder: ${parts.join(", ")}. The text fits one file, and is in body.md.`,
      );
    });

  it("says so of a body file written again that the folder no longer has, and closes nothing over it", async () => {
    const file = wordFile("Ferry log.docx", part("Spring", 100) + part("Autumn", 200));
    await runAo(["open", file], {});
    const old = join(`${file}.ao`, "body.md");
    editBody(file, inserted(entry(149), ...MORE));
    const typed = readFileSync(old, "utf8");
    await runAo(["save", file], {});
    const parts = bodyFiles(file).sort(inFolderOrder);
    writeFileSync(old, typed.replace(entry(203), "Entry 203 was lost at sea."));
    const again = await runAo(["save", file, "--close"], {});
    expect(again.exit).toBe(1);
    expect(again.text).toContain(
      `Not read: body.md, as the folder has the text in ${parts.join(", ")}; what you wrote there is not in Ferry log.docx.`,
    );
    expect(readFileSync(old, "utf8")).toContain("Entry 203 was lost at sea.");
    rmSync(old);
    const last = parts.at(-1) ?? "";
    const at = join(`${file}.ao`, last);
    writeFileSync(at, readFileSync(at, "utf8").replace(entry(203), "Entry 203 was lost at sea."));
    const right = await runAo(["save", file], {});
    expect(right.exit, right.text).toBe(0);
    expect(right.text).not.toContain("Not read");
  });

  it("says nothing of files in a save that changes none", async () => {
    const file = wordFile("Ferry log.docx", part("Spring", 100));
    await runAo(["open", file], {});
    editBody(file, inserted(entry(149), entry(900)));
    expect((await runAo(["save", file], {})).text).not.toContain("No longer in the folder");
  });
});
