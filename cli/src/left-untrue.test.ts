// What a save left untrue in the lines it did not change: the date it moved in the text and not in a footnote, the
// name it changed and a picture's alt text still says, the figure of a table a sentence still quotes, the total its
// rows no longer add up to. Each is named with its words and what to write; where the save left nothing, or where the
// same value may speak of another thing, the receipt says nothing.
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { pathsOf, readJson, writeJson } from "@agentic-office/host/state";
import { runAo } from "./cli.ts";
import { textsNow } from "./layout.ts";
import { wordLeftUntrue } from "./left-untrue.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { editCore, left, next, noted, open, para, picture, put, table } from "./testing/untrue.ts";
import { wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

describe("a value a save changed in some places and left in others", () => {
  it("names the footnote that still gives the old date, with its words and the new date", async () => {
    const file = wordFileWithNotes(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        noted("The yard takes no sample after 14 May 2032", 1),
        para("The results follow in June."),
      ].join(""),
      ["Bring them to the gate, until 3 pm on 14 May 2032."],
    );
    expect(await left(file, put("14 May 2032", "28 May 2032"))).toEqual([
      '"14 May 2032", changed to "28 May 2032" in 2 places, still stands in notes.md line 1 ("Bring them to the gate, until 3 pm on 14 May 2032."). Write "28 May 2032" there, unless it means another date.',
    ]);
  });

  it("knows the date in its other forms, and gives the new one in each", async () => {
    const file = wordFile(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        para("The yard takes no sample after 14 May 2032."),
        para("The gate shuts on the afternoon of the 14th of May."),
        table("Step | Day", "Samples close | 14/05/2032", "Results out | 11/06/2032"),
      ].join(""),
    );
    expect(await left(file, put("14 May 2032", "28 May 2032"))).toEqual([
      '"14 May 2032", changed to "28 May 2032" in 2 places, still stands in body.md line 3 ("The gate shuts on the afternoon of the 14th of May.") and body.md line 6 ("Samples close | 14/05/2032"). Write "28th of May" and "28/05/2032" there, unless it means another date.',
    ]);
  });

  it("names a picture's alt text that still says it, by its line", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [
        para("Ask Ulvar Brisk for the key."),
        para("Ulvar Brisk signs the book each night."),
        picture("The gate, with Ulvar Brisk beside it"),
      ].join(""),
    );
    const words = (lines: string[]): string[] =>
      lines.map((l) => (l.includes("⟦picture") ? l : l.replace("Ulvar Brisk", "Ysolt Fenn")));
    expect(await left(file, words)).toEqual([
      `"Ulvar Brisk", changed to "Ysolt Fenn" in 2 places, still stands in a picture's alt text (body.md line 3) ("The gate, with Ulvar Brisk beside it"). Write "Ysolt Fenn" there, unless it means another name.`,
    ]);
  });

  it("names a property no line of the folder writes, and none of who wrote the file", async () => {
    const file = editCore(
      wordFile(
        "Yard rules.docx",
        [para("Ask Ulvar Brisk for the key."), para("Ulvar Brisk signs the book each night.")].join(""),
        undefined,
        "Yard rules",
      ),
      (xml) =>
        xml.replace(
          "</cp:coreProperties>",
          "<cp:keywords/><dc:description>Kept in the hut.\nChanges go to Ulvar Brisk</dc:description><cp:category/></cp:coreProperties>",
        ),
    );
    expect(await left(file, put("Ulvar Brisk", "Ysolt Fenn"))).toEqual([
      `"Ulvar Brisk", changed to "Ysolt Fenn" in 2 places, still stands in the file's description (docProps/core.xml) ("Kept in the hut. Changes go to Ulvar Brisk"). No line of the folder holds it: change it in the saved file's XML, or say in your reply that it stays.`,
    ]);
  });

  it("names a surname left alone in a table's cell once the sentences have another", async () => {
    const file = wordFile(
      "Yard watch.docx",
      [para("Quillan keeps the key of the yard."), para("Ask Quillan for the key of the bell."), table("Task | Who", "Key of the yard | Quillan")].join(""),
    );
    expect(await left(file, put("Quillan", "Averill", "keeps"), put("Quillan", "Averill", "Ask"))).toEqual([
      '"Quillan", changed to "Averill" in 2 places, still stands in body.md line 5 ("Key of the yard | Quillan"). Write "Averill" there, unless it means another name.',
    ]);
  });

  it("says nothing of a term the rules still define beside the one that took its place in some lines, and names it where they define only the new one", async () => {
    const rules = (...defined: string[]): string =>
      wordFile(
        "Allotment rules.docx",
        [...defined.map((d) => para(d)), para("A Grower who gives up a plot tells the society."), para("The society may ask a Grower for the key of a plot."), para("A person may apply who is a Grower, or waits for a plot.")].join(""),
      );
    const saves = [put("Grower", "Tenant", "gives up"), put("Grower", "Tenant", "may ask")] as const;
    const TENANT = "“Tenant” means a Grower to whom the Trust lets a plot.";
    expect(await left(rules("“Grower” means a person who works a plot.", TENANT), ...saves)).toEqual([]);
    expect(await left(rules(TENANT), ...saves)).toEqual([expect.stringMatching(/^"Grower", changed to "Tenant" in 2 places, still stands in /u)]);
  });

  it("names the title of the file once, by the line that writes it", async () => {
    const file = wordFile(
      "Peat survey.docx",
      [para("Samples close on 14 May 2032."), para("The yard takes no sample after 14 May 2032.")].join(""),
      undefined,
      "Peat survey, closing 14/05/2032",
    );
    const [line, ...more] = await left(file, put("14 May 2032", "28 May 2032"));
    expect(more).toEqual([]);
    expect(line).toMatch(
      /^"14 May 2032", changed to "28 May 2032" in 2 places, still stands in the file's title \(styles\.md line \d+\) \("Peat survey, closing 14\/05\/2032"\)\. Write "28\/05\/2032" there, unless it means another date\.$/u,
    );
  });

  it("names the footer when the one line that dates the document moved", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [para("Issued: 2 March 2032"), para("Ring the bell twice.")].join(""),
      para("Yard rules, 2 March 2032"),
    );
    expect(await left(file, put("2 March 2032", "6 May 2032"))).toEqual([
      '"2 March 2032", changed to "6 May 2032" in body.md line 1, still stands in header-footer.md line 1 ("Yard rules, 2 March 2032"). Write "6 May 2032" there, unless it means another date.',
    ]);
  });

  it("asks which of the two is right when a sentence no longer quotes the table", async () => {
    const file = wordFile(
      "Yard use.docx",
      [
        para("The kiln burned 1,742 loads, more than the two sheds together."),
        table("Place | Loads", "Kiln | 1,742", "Sheds | 905"),
      ].join(""),
    );
    expect(await left(file, put("1,742", "1,760", "together"))).toEqual([
      '"1,742", changed to "1,760" in body.md line 1, still stands in body.md line 4 ("Kiln | 1,742"). Make the two agree: "1,760" there, or "1,742" again in the other.',
    ]);
  });

  it("names the sentence that still quotes a figure of a table the save changed", async () => {
    const file = wordFile(
      "Yard use.docx",
      [
        para("The kiln burned 1,742 loads, more than the two sheds together."),
        table("Place | Loads", "Kiln | 1,742", "Sheds | 905"),
      ].join(""),
    );
    expect(await left(file, put("1,742", "1,760", "Kiln |"))).toEqual([
      '"1,742", changed to "1,760" in body.md line 4, still stands in body.md line 1 ("The kiln burned 1,742 loads, more than the two…"). Write "1,760" there, unless it means another figure.',
    ]);
  });

  it("names a total that its rows gave before the save and no longer give", async () => {
    const file = wordFile(
      "Yard costs.docx",
      table("Item | Loads | Cost", "Clay | 3 | £310.50", "Lime | 1 | £120.00", "Carriage | | £45.00", "Total | | £475.50"),
    );
    expect(await left(file, put("£120.00", "£150.00"))).toEqual([
      '"£475.50" in body.md line 6 ("Total | £475.50") was the sum of the rows from body.md line 3 to body.md line 5 and no longer is: they add up to £505.50. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
    ]);
  });
});

describe("the saves of one piece of work", () => {
  const plan = (): string =>
    wordFile(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        para("The yard takes no sample after 14 May 2032."),
        para("A sample brought after 14 May 2032 goes back."),
        para("Lock the gate at noon on 14 May 2032."),
        para("Bring a spade."),
      ].join(""),
    );

  it("name a place left by the save before, once, for as long as something changed there", async () => {
    const file = plan();
    await open(file);
    const [was, now] = ["14 May 2032", "28 May 2032"];
    expect(await next(file, put(was, now, "close"), put(was, now, "takes"))).toEqual([
      expect.stringContaining('still stands in body.md line 3 ("A sample brought after 14 May 2032 goes back.") and body.md line 4'),
    ]);
    // Of the two places one is put right: the other alone is named, though this save changed the date in one place.
    expect(await next(file, put(was, now, "brought"))).toEqual([
      '"14 May 2032", changed to "28 May 2032" in 3 places, still stands in body.md line 4 ("Lock the gate at noon on 14 May 2032."). Write "28 May 2032" there, unless it means another date.',
    ]);
    // It is left on purpose: a receipt that said so does not say it again.
    expect(await next(file, put("a spade", "two spades"))).toEqual([]);
  });

  it("hand over what still stands once more before the turn ends, and nothing once it is put right", async () => {
    const data = mkdtempSync(join(tmpdir(), "ao-left-"));
    const env = { PATH: "", CLAUDE_CODE_SESSION_ID: "peat", AO_DATA: data };
    const pending = async (): Promise<string[]> =>
      (await runAo(["pending", "--session", "peat"], env)).text.split("\n").filter((l) => l.startsWith("- body.md"));
    try {
      const file = plan();
      await runAo(["open", file], env);
      editBody(file, put("14 May 2032", "28 May 2032", "takes"));
      editBody(file, put("14 May 2032", "28 May 2032", "close"));
      editBody(file, put("14 May 2032", "28 May 2032", "Lock"));
      await runAo(["save", file], env);
      expect(await pending()).toEqual([
        '- body.md line 3 ("A sample brought after 14 May 2032 goes back."): it still says "14 May 2032", where 3 places now say "28 May 2032". Write "28 May 2032" there, unless it means another date.',
      ]);
      expect(await pending()).toEqual([]);
      editBody(file, put("a spade", "two spades"));
      editBody(file, put("14 May 2032", "28 May 2032", "brought"));
      await runAo(["save", file], env);
      expect(await pending()).toEqual([]);
    } finally {
      rmSync(data, { recursive: true, force: true });
    }
  });

  it("start anew after an undo", async () => {
    const file = plan();
    await open(file);
    await next(file, put("14 May 2032", "28 May 2032", "close"), put("14 May 2032", "28 May 2032", "takes"));
    const undone = await runAo(["undo", file], {});
    expect(undone.exit, undone.text).toBe(0);
    expect(await next(file, put("a spade", "two spades"))).toEqual([]);
  });

  it("start anew where another ao kept the file as found in a form of its own", async () => {
    const file = plan();
    await open(file);
    const [was, now] = ["14 May 2032", "28 May 2032"];
    await next(file, put(was, now, "close"), put(was, now, "takes"));
    const kept = join(`${file}.ao`, ".state", "left-untrue.json");
    writeJson(kept, { ...readJson(kept, z.looseObject({})), found: '{"parts":[]}' });
    expect(await next(file, put(was, now, "brought"), put(was, now, "Lock"))).toEqual([]);
  });
});

describe("what is read ahead, while the pages are laid out", () => {
  const [was, now] = ["14 May 2032", "28 May 2032"];
  /** The check of a file with one date on three lines, how often it read the file as it was, and its texts with the date changed. */
  async function checked() {
    const file = wordFile("Peat survey.docx", [para(`Samples close on ${was}.`), para(`None is taken after ${was}.`), para(`The gate shuts on ${was}.`)].join(""));
    await open(file);
    const p = pathsOf(file);
    const files = textsNow(p);
    const reads = { count: 0 };
    const bytes = new Uint8Array(readFileSync(file));
    const check = () =>
      wordLeftUntrue(p, { version: versionAt(file), files, get bytes() { reads.count++; return bytes; } }, {}, "");
    const having = (change: (body: string) => string): Map<string, string> =>
      new Map([...files].map(([path, text]) => [path, path === "body.md" ? change(text) : text]));
    return { check, reads, two: having((t) => t.replace(was, now).replace(was, now)), all: having((t) => t.replaceAll(was, now)) };
  }

  it("is read once where the folder's files stay as they were", async () => {
    const { check, reads, two } = await checked();
    const untrue = check();
    untrue.ahead(two);
    const said = untrue.of(new Map(two));
    expect(said.lines.join("\n")).toContain(`"${was}", changed to "${now}"`);
    expect(reads.count).toBe(1);
  });

  it("is read anew where a line was written into them since", async () => {
    const { check, reads, two, all } = await checked();
    const untrue = check();
    untrue.ahead(two);
    expect(untrue.of(all).lines).toEqual([]);
    expect(reads.count).toBe(2);
  });
});

describe("a save that leaves nothing untrue", () => {
  it("says nothing when it changed every place", async () => {
    const file = wordFileWithNotes(
      "Peat survey.docx",
      [para("Samples close on 14 May 2032."), noted("None is taken after 14 May 2032", 1)].join(""),
      ["The gate shuts at 3 pm."],
    );
    expect(await left(file, put("14 May 2032", "28 May 2032"))).toEqual([]);
  });

  it("says nothing of another row or another labelled line with the same value", async () => {
    const file = wordFile(
      "Yard plan.docx",
      [
        table("Step | Day | Cost", "Fence | 14 May 2032 | £400.00", "Drain | 14 May 2032 | £400.00"),
        para("Paint: 14 May 2032"),
      ].join(""),
    );
    expect(
      await left(file, put("14 May 2032", "28 May 2032", "Fence"), put("£400.00", "£450.00", "Fence")),
    ).toEqual([]);
  });

  it("says nothing of another item's result or state, which is a word of the language and no name", async () => {
    const votes = wordFile(
      "Yard votes.docx",
      [
        para("First vote, the fence"), para("Result: Carried"), para("Second vote, the drain"), para("Result: Carried"), para("Third vote, the bell"), para("Result: Carried"),
        table("Vote | Result", "Fence vote | Carried", "Drain vote | Carried", "Bell vote | Carried"),
      ].join(""),
    );
    const third = (lines: string[]): string[] => lines.map((l, k) => (lines[k - 1]?.includes("Third vote") === true ? l.replace("Carried", "Not carried") : l));
    expect(await left(votes, third, put("Carried", "Not carried", "Bell vote"))).toEqual([]);
    const risks = wordFile("Yard risks.docx", table("Risk | Status", "Wet timber on the yard | Amber", "Late timber | Amber", "Bent timber | Amber", "Lost timber | Amber", "Short timber | Amber"));
    expect(await left(risks, put("Amber", "Green", "Wet timber"), put("Amber", "Green", "Late timber"))).toEqual([]);
  });

  it("says nothing of a line that tells what was so before, or that gives both", async () => {
    const file = wordFile(
      "Peat survey.docx",
      [
        para("Samples close on 14 May 2032."),
        para("The yard takes no sample after 14 May 2032."),
        para("The first call, of 2 March, gave the original date of 14 May 2032."),
      ].join(""),
    );
    expect(
      await left(file, put("14 May 2032", "28 May 2032", "close"), put("14 May 2032", "28 May 2032 (it was 14 May 2032)", "takes")),
    ).toEqual([]);
  });

  it("says nothing of the earlier rows of a record of versions", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [
        para("Yard rules, in force from 14 May 2032."),
        para("Every gate has a new lock from 14 May 2032."),
        table("Version | Date | Change", "1.0 | 14 May 2032 | First issue", "0.9 | 2 March 2032 | Draft"),
      ].join(""),
    );
    expect(
      await left(file, put("14 May 2032", "28 May 2032", "in force"), put("14 May 2032", "28 May 2032", "Every")),
    ).toEqual([]);
  });

  it("says nothing of a header with the day of another line", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [para("Next bell test: 2 March 2032"), para("Ring the bell twice.")].join(""),
      para("Yard rules, 2 March 2032"),
    );
    expect(await left(file, put("2 March 2032", "6 May 2032"))).toEqual([]);
  });

  it("says nothing of a figure two sentences have for two things", async () => {
    const file = wordFile(
      "Yard use.docx",
      [para("The kiln burned 640 loads in May."), para("A ladder of 640 cm hangs by the door.")].join(""),
    );
    expect(await left(file, put("640 loads", "655 loads"))).toEqual([]);
  });
});
