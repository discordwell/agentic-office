// A word the file holds in two runs, as an earlier edit leaves one, is struck whole and the new word stands whole
// after it when it is replaced with changes tracked: no letter of the old one stands beside the new, and the words are
// the old ones once the changes are refused.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { run } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** Each paragraph's words as the file holds them: "del " before what is struck, "ins " before what is new. */
const pieces = (xml: string): string[][] =>
  (xml.match(/<w:p>(?:(?!<\/w:p>).)*<\/w:p>/gsu) ?? []).map((p) =>
    [...p.matchAll(/<w:(ins|del) [^>]*[^/]>(.*?)<\/w:\1>|<w:r>.*?<\/w:r>/gsu)]
      .map((m) => ({ kind: m[1] === undefined ? "" : `${m[1]} `, words: m[0].replace(/<[^>]*>/gu, "") }))
      .filter((x) => x.words !== "")
      .reduce<{ kind: string; words: string }[]>((all, x) => {
        const last = all.at(-1);
        if (last?.kind === x.kind) last.words += x.words;
        else all.push(x);
        return all;
      }, [])
      .map((x) => `${x.kind}${x.words}`),
  );

/** The words with every change refused. */
const refused = (paras: readonly string[][]): string[] =>
  paras.map((p) => p.filter((x) => !x.startsWith("ins ")).map((x) => x.replace(/^del /u, "")).join(""));

it("strikes a word of two runs whole and puts the new one after it, at each place it stands", async () => {
  const file = wordFile(
    "Moorings.docx",
    [
      `<w:p>${run("The slip")}${run("way is dredged in May.")}</w:p>`,
      `<w:p>${run("Boats leave the ")}${run("slip")}${run("way")}${run(" by noon.")}</w:p>`,
      `<w:p>${run("The slipway office opens at eight.")}</w:p>`,
    ].join(""),
  );
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) => lines.map((l) => l.replaceAll("slipway", "basin")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const now = pieces(mainXml(file)).slice(0, 3);
  expect(now).toEqual([
    ["The ", "del slipway", "ins basin", " is dredged in May."],
    ["Boats leave the ", "del slipway", "ins basin", " by noon."],
    ["The ", "del slipway", "ins basin", " office opens at eight."],
  ]);
  expect(refused(now)).toEqual([
    "The slipway is dredged in May.",
    "Boats leave the slipway by noon.",
    "The slipway office opens at eight.",
  ]);
});
