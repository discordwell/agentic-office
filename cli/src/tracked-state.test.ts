// Words on tracked changes are paid for by every session that reads the Word guide, and most documents and requests
// never touch them. So the guide says them only in the tracked state: the folder shows a pending change, the file's
// Track Changes setting is on, or --track asked. Outside it, one line names the switch a request for tracked changes
// takes; a session that asks for it part way gets the tracked lines from the command that asks.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const P = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const BY = 'w:author="Wren Ostby" w:date="2026-10-01T00:00:00Z"';
const PLAIN = [
  P("The orchard walk starts at nine."),
  P("Bring boots and a flask."),
  P("We meet by the north gate."),
].join("");
/** PLAIN as another author left it: one insertion and one deletion pending. */
const CHANGED = [
  `<w:p><w:r><w:t xml:space="preserve">The orchard walk starts at </w:t></w:r><w:ins w:id="1" ${BY}><w:r><w:t xml:space="preserve">half past </w:t></w:r></w:ins><w:r><w:t>nine.</w:t></w:r></w:p>`,
  `<w:p><w:r><w:t>Bring boots</w:t></w:r><w:del w:id="2" ${BY}><w:r><w:delText xml:space="preserve"> and a flask</w:delText></w:r></w:del><w:r><w:t>.</w:t></w:r></w:p>`,
  P("We meet by the north gate."),
].join("");

/** The file with its Track Changes setting on, as Word writes it in settings.xml. */
function tracking(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = "/word/settings.xml" as PartName;
  const read = partXml(opened.doc, part);
  const text = read?.ok === true ? read.xml.text : "";
  const on = text.replace("<w:defaultTabStop", "<w:trackRevisions/><w:defaultTabStop");
  if (on === text) throw new Error("no w:defaultTabStop in settings.xml");
  const r = replaceParts(opened.doc, [{ part, text: on }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

const guide = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
/** The lines of a guide that speak of tracked changes. */
const trackedLines = (text: string): string[] =>
  text.split("\n").filter((l) => /track|redline|pending|accept|reject/iu.test(l));

/** The tracked state's lines a guide holds, its mode line by what it must say. */
function tracked(text: string, mode: RegExp): Record<string, boolean> {
  const has = (re: RegExp): boolean => text.split("\n").some((l) => re.test(l));
  return {
    mode: has(mode),
    review: has(/^To accept or reject a pending change.*↳ (your )?accept /u),
    comment: has(/comment in the file only if asked, with tracked edits/u),
    unnamed: has(/a part the request does not name .*tracked/u),
    madeFrom: has(/a file you make something from .*tracked/u),
  };
}
const ON = { mode: true, review: false, comment: true, unnamed: true, madeFrom: true };
const NONE = { mode: false, review: false, comment: false, unnamed: false, madeFrom: false };
const ASKED = /^Tracked changes on, as --track asked: .*"Agent"/u;

describe("words on tracked changes", () => {
  it("a plain file's guide names only the switch a request for tracked changes takes", async () => {
    const file = wordFile("Walk.docx", PLAIN);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(trackedLines(guide(file))).toEqual([expect.stringContaining("--track")]);
  });

  it.each([
    {
      where: "its Track Changes setting is on",
      made: () => tracking(wordFile("Walk.docx", PLAIN)),
      args: [],
      mode: /^Tracked changes on, as the file's Track Changes setting is: .*"Agent"/u,
      review: false,
    },
    {
      where: "it holds another author's changes",
      made: () => wordFile("Walk.docx", CHANGED),
      args: [],
      mode: /^Tracked changes off: ao save --track tracks edits, --author "Name" names them/u,
      review: true,
    },
    {
      where: "--track asked at its open",
      made: () => wordFile("Walk.docx", PLAIN),
      args: ["--track"],
      mode: ASKED,
      review: false,
    },
  ])(
    "a file's guide holds the tracked lines where $where",
    async ({ made, args, mode, review }) => {
      const file = made();
      expect((await runAo(["open", file, ...args], {})).exit).toBe(0);
      expect(tracked(guide(file), mode)).toEqual({ ...ON, review });
    },
  );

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

  it("a plain session gets the tracked lines at the save that asks --track", async () => {
    const file = wordFile("Walk.docx", PLAIN);
    await runAo(["open", file], {});
    expect(tracked(guide(file), ASKED)).toEqual(NONE);
    editBody(file, (lines) => lines.map((l) => l.replace("north gate", "south gate")));
    const out = await runAo(["save", file, "--track"], {});
    expect(out.exit).toBe(0);
    expect(out.text).toMatch(/^Read again before editing, laid out anew: README\.md/mu);
    expect(tracked(guide(file), ASKED)).toEqual({ ...ON, review: true });
    expect(mainXml(file)).toMatch(/<w:ins\b[^>]*w:author="Agent"/u);
  });

  it("a plain session gets them at a save that asks --track with nothing to save", async () => {
    const file = wordFile("Walk.docx", PLAIN);
    await runAo(["open", file], {});
    expect(tracked(guide(file), ASKED)).toEqual(NONE);
    const out = await runAo(["save", file, "--track"], {});
    expect(out.text).toMatch(/^Read again before editing, laid out anew: README\.md/mu);
    expect(tracked(guide(file), ASKED)).toEqual(ON);
  });

  it("a plain session gets them printed by an open that asks --track", async () => {
    const file = wordFile("Walk.docx", PLAIN);
    await runAo(["open", file], {});
    expect(tracked(guide(file), ASKED)).toEqual(NONE);
    const out = await runAo(["open", file, "--track"], {});
    expect(out.exit).toBe(0);
    expect(tracked(out.text, ASKED)).toEqual(ON);
  });
});
