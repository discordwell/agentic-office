// Words a save takes from one line to another, as when a paragraph is cut in two or two are made one: where one of
// the two lines cannot be saved, the other waits with it, so the file never loses the words or holds them twice.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { decided, par, run, wordsOf } from "./testing/word-links.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const FERRY = "The ferry leaves at noon and docks again before supper.";
const COAT = "Bring a coat and a flask of tea.";
const FARES = "Fares are paid on board.";
/** Refused: the document has no such style. */
const BAD = "[Nosuch] ";

const paragraphs = (xml: string): string[] => xml.split("</w:p>").slice(0, -1).map(wordsOf);
const anchorOf = (line = ""): string => line.slice(0, 9);

describe.each(SAVES)("saved $how", ({ flags }) => {
  /** The three paragraphs with the first two lines rewritten and the last one changed, saved in part. */
  async function saved(
    edit: (ferry: string, coat: string) => string[],
  ): Promise<{ readonly now: string[]; readonly text: string; readonly body: string[]; readonly typed: string[] }> {
    const file = wordFile("Ferry times.docx", [FERRY, COAT, FARES].map((t) => par(run(t))).join(""));
    await runAo(["open", file], {});
    editBody(file, ([ferry = "", coat = "", fares = "", ...rest]) => [
      ...edit(ferry, coat),
      fares.replace("on board", "at the pier"),
      ...rest,
    ]);
    const typed = bodyLines(file);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(1);
    const now = paragraphs(decided(file, "accept"));
    return { now, text: out.text, body: bodyLines(file), typed };
  }
  const SAVED = "Fares are paid at the pier.";

  it("a paragraph cut in two whose second half is refused stays whole", async () => {
    const r = await saved((ferry, coat) => [
      ferry.replace(" and docks again before supper.", "."),
      `${BAD}It docks again before supper.`,
      coat,
    ]);
    expect(r.now).toEqual([FERRY, COAT, SAVED]);
    expect(r.text).toContain("also left as you wrote them");
    expect(r.body).toContain(r.typed[0]);
    expect(r.body).toContain(`${BAD}It docks again before supper.`);
  });

  it("a paragraph cut in two whose first half is refused stays whole", async () => {
    const r = await saved((ferry, coat) => [
      `${BAD}The ferry leaves at noon.`,
      ferry.replace("The ferry leaves at noon and docks", "It docks"),
      coat,
    ]);
    expect(r.now).toEqual([FERRY, COAT, SAVED]);
  });

  it("a paragraph whose words another takes, which is refused, is not taken out", async () => {
    const r = await saved((ferry) => [`${anchorOf(ferry)}${BAD}${FERRY} ${COAT}`]);
    expect(r.now).toEqual([FERRY, COAT, SAVED]);
  });

  it("a sentence taken to another paragraph, which is refused, stays where it was", async () => {
    const r = await saved((ferry, coat) => [
      ferry.replace(" and docks again before supper.", "."),
      coat.replace("coat", "scarf"),
      `${BAD}Later it docks again before supper as well.`,
    ]);
    expect(r.now[0]).toBe(FERRY);
  });

  it("a line beside a refused one that took no words from it is saved", async () => {
    const r = await saved((ferry, coat) => [
      ferry.replace("noon", "dusk"),
      `${BAD}Dogs ride free.`,
      coat,
    ]);
    expect(r.now).toEqual([FERRY.replace("noon", "dusk"), COAT, SAVED]);
  });
});
