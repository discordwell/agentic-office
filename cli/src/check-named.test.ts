// ao check on a file whose name gives one version while its own pages give another.
import { renameSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const rules = (version: string, ...lines: string[]): string => ["Rules of the boat house", version, "The key hangs in the porch.", ...lines].map((t) => para(t)).join("");
/** The lines of a check of a file that holds `now` under `name`, against one that held `was` under its own. */
async function checked([was, old]: readonly [string, string], [name, now]: readonly [string, string]): Promise<string[]> {
  const [before, file] = [wordFile(was, old), wordFile("now.docx", now)];
  const at = join(dirname(file), name);
  renameSync(file, at);
  return (await runAo(["check", at, "--against", before], { ...process.env })).text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a new version whose pages still give the old one, and a file that kept the old one's name", async () => {
  const old = ["Boat house rules v5.docx", rules("Version 5, May 2031")] as const;
  const more = "The slip is swept on Fridays.";
  expect(await checked(old, ["Boat house rules v6.docx", rules("Version 5, May 2031", more)])).toEqual([
    `- the text ("Version 5, May 2031"): the file's name says 6, and it still calls itself 5 there. Write the version it is now there, or name the file by the one it is.`,
  ]);
  expect(await checked(["Slip plan P2.docx", rules("Revision P2")], ["Slip plan P2.docx", rules("Revision P4", more)])).toEqual([
    `- the file's name: it still says P2, and the file calls itself P4 now: the text ("Revision P4"). Save it under a name that says P4, with the P2 file as it was beside it, unless the request says to keep the name.`,
  ]);
  expect(await checked(["Slip rules - draft 3.docx", rules("Draft 3, May 2031")], ["Slip rules - draft 4.docx", rules("Draft 3, May 2031", more)])).toEqual([
    expect.stringContaining("the file's name says 4, and it still calls itself 3 there"),
  ]);
  expect(await checked(["Boat house rules v5.docx", rules("Kept by A. Orr. Booklet version 5.")], ["Boat house rules v6.docx", rules("Kept by A. Orr. Booklet version 5.", more)])).toEqual([
    `- the text ("Kept by A. Orr. Booklet version 5."): the file's name says 6, and it still calls itself 5 there. Write the version it is now there, or name the file by the one it is.`,
  ]);
  // Both in step; a record that goes on; a number of the thing's own, which no page calls a version.
  expect(await checked(old, ["Boat house rules v6.docx", rules("Version 6, June 2031", more)])).toEqual([]);
  expect(await checked(["Pump P2.docx", rules("Pump P2 stands by the slip.")], ["Pump P3.docx", rules("Pump P2 stands by the slip.", more)])).toEqual([]);
});
