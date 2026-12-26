// A block that stands at its own place on the page is one frame that several paragraphs share: Word joins neighbours
// whose frames are the same. A new line among them, or in the place of one of them, takes the frame, since without it
// Word parts the block and draws the rest of it elsewhere; a line beside the block takes none.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const FRAME =
  '<w:framePr w:w="9000" w:hSpace="180" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="1440" w:y="11000"/>';
const p = (t: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const NOTICE = ["Notice of the keeper", "The ferry was inspected in May", "2019.", "Signed at the pier"];
const ferry = (): string =>
  wordFile(
    "Ferry rules.docx",
    [
      p("Rules of the ferry"),
      p("Dogs travel on deck."),
      ...NOTICE.map((t) => p(t, FRAME)),
      p("The last word of the rules."),
    ].join(""),
  );

/** Each paragraph's words, with "| " before those that carry the block's frame. */
const lines = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu)].map(
    (m) =>
      `${m[0].includes(FRAME) ? "| " : ""}${[...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("")}`,
  );

/** The paragraphs once `change` was made to the lines of the body and saved. */
async function saved(change: (body: string) => string): Promise<string[]> {
  const file = ferry();
  await runAo(["open", file], {});
  editBody(file, (all) => change(all.join("\n")).split("\n"));
  const said = await runAo(["save", file], {});
  expect(said.text).toContain("Saved");
  return lines(file);
}

const lineOf = (words: string): RegExp => new RegExp(`^\\{[0-9a-z]{6}\\}.*${words}.*$`, "mu");

describe("a new line among lines that share a frame", () => {
  it("takes the frame when it stands between two of them", async () => {
    const now = await saved((b) =>
      b.replace(lineOf("Signed at the pier"), (l) => `It was inspected again in June.\n${l}`),
    );
    expect(now).toEqual([
      "Rules of the ferry",
      "Dogs travel on deck.",
      "| Notice of the keeper",
      "| The ferry was inspected in May",
      "| 2019.",
      "| It was inspected again in June.",
      "| Signed at the pier",
      "The last word of the rules.",
    ]);
  });

  it("takes the frame when it is written in the place of the first, a middle or the last of them", async () => {
    for (const k of [0, 2, 3]) {
      const now = await saved((b) => b.replace(lineOf(NOTICE[k] ?? ""), "Words written anew here."));
      expect(now).toEqual([
        "Rules of the ferry",
        "Dogs travel on deck.",
        ...NOTICE.map((t, i) => `| ${i === k ? "Words written anew here." : t}`),
        "The last word of the rules.",
      ]);
    }
  });

  it("takes none before the first or after the last of them", async () => {
    const now = await saved((b) =>
      b
        .replace(lineOf("Notice of the keeper"), (l) => `Cats travel below.\n${l}`)
        .replace(lineOf("The last word"), (l) => `Bicycles travel free.\n${l}`),
    );
    expect(now).toEqual([
      "Rules of the ferry",
      "Dogs travel on deck.",
      "Cats travel below.",
      ...NOTICE.map((t) => `| ${t}`),
      "Bicycles travel free.",
      "The last word of the rules.",
    ]);
  });
});
