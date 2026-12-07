// A save opens a turn for each step it takes, and each turn reads the file and renders the folder: a save of a file
// with no table of contents takes no step for one.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { editBody, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it("a save of a file with no table of contents opens its own turn and the folder's layout, no more", async () => {
  const file = wordFile("Memo.docx", [para("Memo", "Heading1"), para("Words.")].join(""));
  await runAo(["open", file], {});
  const turns = (): number => readHost(pathsOf(file))?.turns ?? 0;
  const before = turns();
  editBody(file, (lines) => lines.map((l) => l.replace("Words.", "New words.")));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(turns() - before).toBe(2);
});
