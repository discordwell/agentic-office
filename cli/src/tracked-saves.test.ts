// Tracked changes through the command: an open, a save and a close of a Word file with them, what the folder's guide says
// of them and when, whose they are, and what a save says beside its changes. Which mark each edit leaves is told in
// calls/src/word.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(() => {
  delete process.env["SOURCE_DATE_EPOCH"];
  removeCopies();
});

async function ao(...words: string[]): Promise<string> {
  const r = await runAo(words, {});
  expect(r.exit, r.text).toBe(0);
  return r.text;
}
const plain = (file: string): string[] => bodyLines(file).map((l) => l.replace(/^\{\w{6}\} ?/u, ""));
const swap = (from: string, to: string) => (lines: string[]) => lines.map((l) => (l.includes("↳") ? l : l.replace(from, to)));
const BY = 'w:author="Tove Berg" w:date="2031-03-02T09:00:00Z"';
const THEIRS = `<w:p><w:r><w:t xml:space="preserve">Kites go up </w:t></w:r><w:ins w:id="1" ${BY}><w:r><w:t>at noon</w:t></w:r></w:ins><w:r><w:t>.</w:t></w:r></w:p>`;
const SPARE = para("Bring a spare line.");
const kites = (first = para("Kites go up at noon.")): string => wordFile("Kites.docx", `${first}${SPARE}`);
const setOn = (file: string): string => {
  editStyles(file, (xml) => xml.replace("<w:defaultTabStop", "<w:trackRevisions/><w:defaultTabStop"), "/word/settings.xml");
  return file;
};

it("a file is opened, changed by one author, decided on by another and closed, and its tracked changes are in it", async () => {
  const file = kites();
  await ao("open", file);
  editBody(file, swap("noon", "one"));
  expect(await ao("save", file, "--track", "--author", "Ann Teal")).toMatch(/1 change, tracked as "Ann Teal"/u);
  expect(mainXml(file)).toMatch(/<w:del [^>]*w:author="Ann Teal"[^]*noon[^]*<w:ins [^>]*w:author="Ann Teal"[^]*one/u);
  await ao("close", file);
  expect(existsSync(`${file}.ao`)).toBe(false);
  await ao("open", file);
  editBody(file, (ls) => ls.map((l) => l.replace(/(↳) pending (.* by Ann Teal)/u, "$1 accept $2")));
  expect(await ao("save", file, "--author", "Tove Berg")).toMatch(/accept/u);
  expect(mainXml(file)).not.toMatch(/<w:(?:ins|del) /u);
  expect(plain(file)[0]).toBe("Kites go up at one.");
});

it("the changes of a file whose Track Changes setting is on are tracked unasked, and those of one that merely holds some are not", async () => {
  const [on, off] = [setOn(kites()), kites(THEIRS)];
  for (const file of [on, off]) {
    await ao("open", file);
    editBody(file, swap("spare", "second"));
    await ao("save", file);
  }
  expect([on, off].map((file) => /<w:del /u.test(mainXml(file)))).toEqual([true, false]);
});

describe("the folder's guide", () => {
  const says = (file: string): boolean[] => {
    const guide = readFileSync(`${file}.ao/README.md`, "utf8");
    return [/^Tracked changes on/mu, /^Tracked changes off/mu, /^To accept or reject a pending change/mu].map((re) => re.test(guide));
  };
  it("speaks of tracked changes where they are met: the file's setting, another's changes, an open that asks for them", async () => {
    const said: boolean[][] = [];
    for (const [file, ...flags] of [[kites()], [setOn(kites())], [kites(THEIRS)], [kites(), "--track"]] as const) {
      await ao("open", file, ...flags);
      said.push(says(file));
    }
    expect(said).toEqual([[false, false, false], [true, false, false], [false, true, true], [true, false, false]]);
  });
  it("speaks of them from the first save that asks for them, which says that it is to be read again", async () => {
    const file = kites();
    await ao("open", file);
    editBody(file, swap("noon", "one"));
    expect(await ao("save", file, "--track")).toMatch(/^Read again before editing, laid out anew: README\.md/mu);
    expect(says(file)).toEqual([true, false, true]);
  });
});

describe("a tracked save says", () => {
  it("once that the file's own setting is off, which it leaves so", async () => {
    const file = kites();
    const settings = mainXml(file, "/word/settings.xml");
    await ao("open", file);
    editBody(file, swap("noon", "one"));
    expect(await ao("save", file, "--track")).toContain("The file's own Track Changes setting is off");
    editBody(file, swap("spare", "second"));
    expect(await ao("save", file, "--track")).not.toContain("Track Changes setting is off");
    expect(mainXml(file, "/word/settings.xml")).toBe(settings);
  });
  it("whose name its comments carry, and how many changes and comments wait in the file", async () => {
    const file = kites(THEIRS);
    await ao("open", file);
    editBody(file, inserted("Bring", '  ↳ comment on "spare": How long?'));
    const said = await ao("save", file, "--track", "--author", "Ann Teal");
    expect(said).toContain('1 new comment is signed "Ann Teal"');
    expect(said).toMatch(/1 insertion[^\n]*1 comment/u);
  });
  it("that a change Word has no tracked form for was made directly", async () => {
    const file = kites();
    await ao("open", file);
    editBody(file, (ls) => ls.map((l) => l.replace(/\] ⟦end of/u, " · page numbers from 3] ⟦end of")));
    expect((await ao("save", file, "--track")).split("\n")[0]).toMatch(/made directly, as Word has no tracked form/u);
    expect(mainXml(file)).toContain('w:start="3"');
  });
});

it("a save that refuses some lines writes the others, and leaves those as they were typed, in each file of the folder", async () => {
  const file = kites();
  await ao("open", file);
  const styles = `${file}.ao/styles.md`;
  const look = readFileSync(styles, "utf8").replace(/^(no marker +Normal · .*)$/mu, "$1 · tartan");
  writeFileSync(styles, look);
  editBody(file, (ls) => ls.map((l) => l.replace("noon", "one").replace("} Bring", "} [no such style] Bring")));
  const said = (await runAo(["save", file, "--track"], {})).text;
  expect(said).toMatch(/styles\.md line \d+/u);
  expect(said).toMatch(/body\.md line 4/u);
  expect(readFileSync(styles, "utf8").split("\n").filter((l) => l.includes("tartan"))).toHaveLength(1);
  expect(plain(file)).toContain("[no such style] Bring a spare line.");
  expect(mainXml(file)).toMatch(/<w:ins [^]*one/u);
});

it("a tracked change is dated by SOURCE_DATE_EPOCH where that is a time, else by the clock", async () => {
  for (const [epoch, day] of [["1900000000", "2030-03-17"], ["soon", new Date().toISOString().slice(0, 10)]]) {
    process.env["SOURCE_DATE_EPOCH"] = epoch;
    const file = kites();
    await ao("open", file);
    editBody(file, swap("noon", "one"));
    await ao("save", file, "--track");
    expect(/<w:ins [^>]*w:date="([\d-]+)T/u.exec(mainXml(file))?.[1]).toBe(day);
  }
});

describe("a new file's language", () => {
  const SPANISH = ["La sala abre a las nueve y cierra a las seis de la tarde.", "Las llaves están en la caja de la entrada."];
  const saved = async (lines: readonly string[], more: (file: string) => void = () => {}): Promise<[string, string | undefined]> => {
    const file = written("Shed.docx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the"))]);
    more(file);
    const said = await ao("save", file);
    return [said, /<w:docDefaults>[^]*?<w:lang [^>]*?w:val="([^"]*)"/u.exec(mainXml(file, "/word/styles.xml"))?.[1]];
  };
  it("is the one its words are plainly in, which the save says", async () => {
    const [said, tag] = await saved(SPANISH);
    expect([tag, said.includes("The document's language is es-ES")]).toEqual(["es-ES", true]);
  });
  it("stays English for English words, and the one that was typed for others", async () => {
    expect((await saved(["The shed is open to all members of the club from nine to five."]))[1]).toBe("en-US");
    const typed = (file: string): void => writeFileSync(`${file}.ao/styles.md`, readFileSync(`${file}.ao/styles.md`, "utf8").replace(/language "[^"]*"/u, 'language "es-MX"'));
    expect((await saved(SPANISH, typed))[1]).toBe("es-MX");
  });
  it("is left alone in a file of another program's", async () => {
    const file = wordFile("Sala.docx", SPANISH.map((l) => para(l)).join(""));
    const styles = mainXml(file, "/word/styles.xml");
    await ao("open", file);
    editBody(file, swap("nueve", "diez"));
    await ao("save", file);
    expect(mainXml(file, "/word/styles.xml")).toBe(styles);
  });
});

describe("the dates that a save wrote and the user's files give nowhere", () => {
  const named = (said: string): string[] =>
    [...(/^Dates this save wrote that the file gives nowhere.*:\n((?:- .*\n?)+)/mu.exec(said)?.[1] ?? "").matchAll(/^- .*?"([^"]*)"/gmu)].map((m) => m[1] ?? "");
  it("are named, and not one that another author's change carries, or another file of the session", async () => {
    const env = { CLAUDE_CODE_SESSION_ID: "7c1d2f0e-2222-4333-8444-555566667777" };
    const other = wordFile("Winds.docx", para("The gale was on 11 October 2030."));
    await runAo(["open", other], env);
    const file = kites(THEIRS);
    await runAo(["open", file], env);
    editBody(file, swap("spare line", "line on 2 March 2031, on 11 October 2030 and on 9 May 2032"));
    expect(named((await runAo(["save", file], env)).text)).toEqual(["9 May 2032"]);
  });
  it("do not count the day of the save's own tracked change as given, and stand once however many lines give them", async () => {
    process.env["SOURCE_DATE_EPOCH"] = "1900000000";
    const file = kites();
    await ao("open", file);
    editBody(file, swap("noon", "one"));
    await ao("save", file, "--track");
    editBody(file, (ls) => swap("Bring", "By 17 March 2030 bring")(ls).flatMap((l) => (l.includes("spare") && !l.includes("↳") ? [l, "All is over on 17 March 2030."] : [l])));
    expect(named(await ao("save", file))).toEqual(["17 March 2030"]);
  });
});
