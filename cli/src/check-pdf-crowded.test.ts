// ao check on lines of a PDF's page that are set so close that they stand in one another: a title in large letters on
// the line height of small ones, or the text that begins in such a title's foot.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const lines = async (args: readonly string[]): Promise<string[]> => (await runAo(["check", ...args], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
const alone = (...drawn: readonly string[]): Promise<string[]> => lines([written("Yields.pdf", drawnPdf([drawn]))]);

const TITLE = "Yields of the upper and the lower fields";
const SECOND = "by crop and store, for the past year";
const TEXT = "The gate is shut at dusk, and the last one out hangs up the key.";

it("names a title whose two lines stand in one another, and none set a line apart", async () => {
  expect(await alone(words(72, 100, TITLE, "F 20"), words(72, 112, SECOND, "F 20"))).toEqual([
    `- page 1: the lines "${TITLE}" and "${SECOND}" stand in one another. Set them further apart (ReportLab: a style that sets \`fontSize\` needs a \`leading\` of about 1.2 times it).`,
  ]);
  expect(await alone(words(72, 100, TITLE, "F 20"), words(72, 118, SECOND, "F 20"))).toEqual([]);
});

it("names the text that begins in a title's foot, each by its own words", async () => {
  expect(await alone(words(72, 100, TITLE, "F 20"), words(72, 104, TEXT, "F 10"))).toEqual([expect.stringContaining(`the lines "${TITLE}" and "The gate is shut at dusk, and the last one out`)]);
  expect(await alone(words(72, 100, TITLE, "F 20"), words(72, 116, TEXT, "F 10"))).toEqual([]);
});

it("says nothing of lines that stood so in the file as it was", async () => {
  const close = [words(72, 100, TITLE, "F 20"), words(72, 112, SECOND, "F 20")];
  const old = written("Yields, as sent.pdf", drawnPdf([close]));
  expect(await lines([written("Yields.pdf", drawnPdf([[...close, words(72, 300, TEXT, "F 10")]])), "--against", old])).toEqual([]);
  expect(await lines([written("Yields.pdf", drawnPdf([[...close, words(72, 300, "The lower store, by month and crop", "F 20"), words(72, 312, SECOND, "F 20")]])), "--against", old])).toEqual([expect.stringMatching(/stand in one another\. Set the new words clear of the others\.$/u)]);
});
