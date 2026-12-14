// Words on tracked changes are paid for by every session that reads the Word guide, and most documents and requests
// never touch them. So the guide says them only in the tracked state: the folder shows a pending change, the file's
// Track Changes setting is on, or --track asked. Outside it, one line names the switch a request for tracked changes
// takes; a session that asks for it part way gets the tracked lines from the command that asks.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const P = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const BY = 'w:author="Wren Ostby" w:date="2026-10-01T00:00:00Z"';
const PLAIN = [
  P("The orchard walk starts at nine."),
  P("Bring boots and a flask."),
  P("We meet by the north gate."),
].join("");

const guide = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
/** The lines of a guide that speak of tracked changes. */
const trackedLines = (text: string): string[] =>
  text.split("\n").filter((l) => /track|redline|pending|accept|reject/iu.test(l));

describe("words on tracked changes", () => {
  it("a plain file's guide names only the switch a request for tracked changes takes", async () => {
    const file = wordFile("Walk.docx", PLAIN);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(trackedLines(guide(file))).toEqual([expect.stringContaining("--track")]);
  });

  it("a change pending only in the header puts the guide in the tracked state, its accept line shown by it", async () => {
    const header = `<w:p><w:r><w:t xml:space="preserve">Walks </w:t></w:r><w:ins w:id="3" ${BY}><w:r><w:t>for members</w:t></w:r></w:ins></w:p>`;
    const file = wordFile("Walk.docx", PLAIN, header);
    await runAo(["open", file], {});
    expect(guide(file)).toMatch(
      /^To accept or reject a pending change.*↳ accept insertion by Wren Ostby, [^:]*: "for members"/mu,
    );
    const parts = join(`${file}.ao`, "header-footer.md");
    writeFileSync(parts, readFileSync(parts, "utf8").replace("↳ pending ", "↳ accept "));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const xml = mainXml(file, "/word/header1.xml");
    expect({ kept: xml.includes("for members"), pending: xml.includes("<w:ins ") }).toEqual({
      kept: true,
      pending: false,
    });
  });
});
