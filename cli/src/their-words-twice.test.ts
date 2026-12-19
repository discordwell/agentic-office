// Another author's pending insertion whose words also stand earlier in its paragraph ("the " twice), decided on its ↳
// line by the same save that deletes the paragraph, empties its cell or rewrites its words. The save decides her
// insertion where it stands, not the first place its words stand, so it writes the whole save, directly or tracked.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { ins, lineOf, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TILDA = 'w:author="Tilda Hask" w:date="2026-11-20T10:00:00Z"';
/** "Feed the goats and the geese.", the second "the " Tilda Hask's pending insertion. */
const FEED = p(r("Feed the goats and "), ins(7, TILDA, "the "), r("geese."));
const ONE_CELL = (inner: string): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const IN_BODY = [p(r("Paddock rules.")), FEED, p(r("Ask at the gate."))].join("");
const IN_CELL = [
  p(r("Paddock rules.")),
  ONE_CELL(p(r("Hay is in the loft.")) + FEED),
  p(r("Ask at the gate.")),
].join("");

const isArrow = (l: string): boolean => /^\s*↳/u.test(l);
const decide =
  (choice: "accept" | "reject") =>
  (l: string): string =>
    isArrow(l) && l.includes("Tilda Hask") ? l.replace("↳ pending ", `↳ ${choice} `) : l;
/** The main part's words once every change is accepted. */
const accepted = (file: string): string =>
  mainXml(file)
    .replace(/<w:del [^>]*\/>/gu, "")
    .replace(/<w:del [^>]*>[\s\S]*?<\/w:del>/gu, "")
    .replace(/<[^>]+>/gu, "")
    .trim();
/** The words each deletion of the saving author holds. */
const ownDeleted = (file: string): string[] =>
  marks(mainXml(file)).flatMap((m) => (m.startsWith("del Agent ") ? [/"(.*)"/u.exec(m)?.[1] ?? m] : []));
const hers = (file: string): string[] => marks(mainXml(file)).filter((m) => m.includes("Tilda Hask"));

async function saved(body: string, track: boolean, edit: (ls: string[]) => string[]) {
  const file = wordFile("Paddock.docx", body);
  const mode = track ? ["--track"] : [];
  expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
  editBody(file, edit);
  return { file, out: await runAo(["save", file, ...mode], {}) };
}

describe("a paragraph deleted, its ↳ line rejecting her insertion whose words stand twice in it", () => {
  const gone = (ls: string[]): string[] =>
    ls.filter((l) => isArrow(l) || !l.includes("Feed the goats")).map(decide("reject"));

  it("tracked: one save rejects her words where they stand and deletes the paragraph as tracked", async () => {
    const { file, out } = await saved(IN_BODY, true, gone);
    expect(out.exit, out.text).toBe(0);
    expect(out.text.split("\n")[0]).toMatch(/tracked as "Agent"/u);
    expect(out.text).toContain('deleted "Feed the goats and the geese."');
    expect(out.text).toContain("rejected rev:7, insertion by Tilda Hask");
    expect(hers(file)).toEqual([]);
    expect(ownDeleted(file).join("")).toBe("Feed the goats and geese.");
    expect(accepted(file)).toBe("Paddock rules.Ask at the gate.");
  });

  it("directly: one save rejects her words and deletes the paragraph", async () => {
    const { file, out } = await saved(IN_BODY, false, gone);
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain("rejected rev:7, insertion by Tilda Hask");
    expect(marks(mainXml(file))).toEqual([]);
    expect(accepted(file)).toBe("Paddock rules.Ask at the gate.");
  });
});

describe("a one-cell row emptied, its ↳ line deciding her insertion whose words stand twice in it", () => {
  const emptied =
    (choice: "accept" | "reject") =>
    (ls: string[]): string[] =>
      ls.map((l) =>
        !isArrow(l) && l.includes("Hay is in the loft") ? `${l.slice(0, 8)} |  |` : decide(choice)(l),
      );

  it.each([
    ["reject", ["Hay is in the loft.", "Feed the goats and geese."]],
    ["accept", ["Hay is in the loft.", "Feed the goats and the geese."]],
  ] as const)("tracked, with %s: one save decides it and empties the cell as tracked", async (choice, deleted) => {
    const { file, out } = await saved(IN_CELL, true, emptied(choice));
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(`${choice}ed rev:7, insertion by Tilda Hask`);
    expect(hers(file)).toEqual([]);
    expect(ownDeleted(file).join("")).toBe(deleted.join(""));
    expect(accepted(file)).toBe("Paddock rules.Ask at the gate.");
  });

  it.each(["reject", "accept"] as const)(
    "directly, with %s: one save decides it and empties the cell",
    async (choice) => {
      const { file, out } = await saved(IN_CELL, false, emptied(choice));
      expect(out.exit, out.text).toBe(0);
      expect(out.text).toContain(`${choice}ed rev:7, insertion by Tilda Hask`);
      expect(marks(mainXml(file))).toEqual([]);
      expect(accepted(file)).toBe("Paddock rules.Ask at the gate.");
    },
  );
});

describe("a paragraph rewritten, its ↳ line rejecting her insertion whose words stand twice in it", () => {
  const rewritten = (ls: string[]): string[] =>
    ls.map((l) =>
      !isArrow(l) && l.includes("Feed the goats")
        ? `${l.slice(0, 8)} Count the geese.`
        : decide("reject")(l),
    );

  it.each([
    ["tracked", true],
    ["directly", false],
  ] as const)("%s: one save rejects her words and the line reads as written", async (_, track) => {
    const { file, out } = await saved(IN_BODY, track, rewritten);
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain("rejected rev:7, insertion by Tilda Hask");
    expect(hers(file)).toEqual([]);
    expect(accepted(file)).toBe("Paddock rules.Count the geese.Ask at the gate.");
    expect(lineOf(file, "the geese")).toMatch(/\} Count the geese\.$/u);
    if (!track) expect(marks(mainXml(file))).toEqual([]);
  });
});
