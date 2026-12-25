// ao check on a Word file where a change of the words before it took the full stop between two sentences along; and
// nothing where the stop still stands, where the sentences were made one, or where the capital begins a name.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const notice = (hours: string): string =>
  wordFile("Ferry notice.docx", ["The ferry runs again from May.", `It crosses every day ${hours}`, "Bring your own oars. We lend none."].map((t) => para(t)).join(""));
const OLD = "from 9 a.m. to 5 p.m. The last boat waits for the bus. Penhale Quay is closed.";
async function said(hours: string, old = OLD): Promise<string[]> {
  const { text } = await runAo(["check", notice(hours), "--against", notice(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("run into each other"));
}

it("names two sentences whose full stop went with the words before it", async () => {
  expect(await said("from 9am to 5pm The last boat waits for the bus. Penhale Quay is closed.")).toEqual([
    '- the paragraph "It crosses every day from 9am to 5pm The last b…": two sentences run into each other, "5pm The last", as the full stop between them went with the words before it. Put one after "5pm".',
  ]);
});

it("says nothing where they are parted still, or are one sentence now, or a name follows", async () => {
  expect(await said("from 9am to 5pm. The last boat waits for the bus. Penhale Quay is closed.")).toEqual([]);
  expect(await said("from 9am to 5pm, and the last boat waits for the bus. Penhale Quay is closed.")).toEqual([]);
  expect(await said("from 9 a.m. to 5 p.m. The last boat waits for the bus at Penhale Quay is closed.")).toEqual([]);
  expect(await said("from 9am to 5pm The last boat waits for the bus.", "from 9 a.m. to 5 p.m. The last boat waits, as in The last boat home.")).toEqual([]);
});
