// The plugin's hooks: each document of the folder a request works in is copied before the work, and
// the turn does not end, once, before what ao check finds in those that changed is said. The hooks are the plugin's own,
// with the built ao through a stand-in launcher.
import { spawnSync } from "node:child_process";
import { chmodSync, copyFileSync, cpSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, statSync, truncateSync, utimesSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { box } from "@agentic-office/bench/generator/pptx";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { WHOLE } from "./pending.ts";
import { bookFile } from "./testing/books.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { pagesOf } from "./testing/pdf-pages.ts";
import { formOf } from "./testing/pdf-form.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { editMain, editStyles, wordFile, wordFileWithNotes } from "./testing/word.ts";
import { builtAo } from "./testing/built.ts";

const HOOKS = join(import.meta.dirname, "../../plugin/hooks");
/** Each stop starts ao twice. */
const SLOW = 240_000;
let root = "";
let work = "";
let file = "";
let copies = "";

const cells = (...texts: string[]): string =>
  `<w:tr>${texts.map((t) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`).join("")}</w:tr>`;
const RENTS = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${cells("Plot", "Rent")}${cells("North", "240")}</w:tbl>`;
const FIRST = para("The orchard is let by the season to one grower, who keeps the ditches clear and the hedges cut.");
const LAST = para("The gate is locked at dusk, and the key hangs in the porch of the mill.");
const DOGS = para("Dogs stay on the lead.");
const HEAD = para("Plots to let");
/** A Word file with this body written at `path`, as a script would. */
const write = (path: string, body: string, head: string = HEAD): void => copyFileSync(wordFile("Lettings.docx", body, head), path);

const envOf = (): NodeJS.ProcessEnv => ({ PATH: process.env["PATH"] ?? "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), AO_LIMIT_S: "110", NODE_COMPILE_CACHE: process.env["NODE_COMPILE_CACHE"] ?? "" });
interface Ran {
  readonly exit: number | null;
  readonly text: string;
}
function hook(name: string, event: Readonly<Record<string, unknown>>, env: NodeJS.ProcessEnv = {}, args: readonly string[] = []): Ran {
  const input = JSON.stringify({ session_id: "orchard", cwd: work, ...event });
  const r = spawnSync("sh", [join(root, "plugin/hooks", name), ...args], { input, encoding: "utf8", env: { ...envOf(), SOFFICE: "none", ...env }, cwd: work });
  return { exit: r.status, text: `${r.stdout}${r.stderr}`.trim() };
}
const request = (prompt = "Tidy the lettings.", env: NodeJS.ProcessEnv = {}): Ran => hook("start.sh", { hook_event_name: "UserPromptSubmit", prompt }, env);
const stop = (reply = "Done.", active = false, env: NodeJS.ProcessEnv = {}): Ran => hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: active, last_assistant_message: reply }, env);
const QUIET = { exit: 0, text: "" };
const MAYBE_OTHERS = "Some of this may be somebody else's change: leave that as it is.";
const TABLE_GONE = `- the text: the table "Plot Rent North 240" after "The orchard is let by the season to one grower,…" is gone.`;
const HEAD_GONE = `- the file: the header "Plots to let" is gone.`;

/** The launcher of the plugin: the built ao, or none kept yet. */
function launcher(kept: boolean): void {
  const at = join(root, "plugin/skills/office/scripts/ao");
  writeFileSync(at, kept ? `#!/bin/sh\nexec "${process.execPath}" "${builtAo()}" "$@"\n` : "#!/bin/sh\nexit 3\n");
  chmodSync(at, 0o755);
}

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-copies-")));
  for (const d of ["home", "t", "work", "plugin/skills/office/scripts"]) mkdirSync(join(root, d), { recursive: true });
  cpSync(HOOKS, join(root, "plugin/hooks"), { recursive: true });
  launcher(true);
  work = join(root, "work");
  file = join(work, "Lettings.docx");
  copies = join(root, "data/copies/orchard");
  write(file, FIRST + RENTS + LAST);
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

describe("a request's documents, held against their copies when its turn ends", () => {
  it("are said once with what they lost, and the next request holds them against what they are by then", () => {
    const was = readFileSync(file);
    expect(request()).toEqual(QUIET);
    expect(stop()).toEqual(QUIET);
    request();
    write(file, FIRST + LAST);
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 3)).toEqual([
      "Lettings.docx against the file as it was when this request came:",
      TABLE_GONE,
      `The file as it was is ${join(copies, "was", file)}.`,
    ]);
    expect(held.text.split("\n").slice(3)).toEqual(["Mend what is wrong, and leave what was meant or what the person changed: you decide.", WHOLE]);
    expect(readFileSync(join(copies, "was", file)).equals(was)).toBe(true);
    expect([join(root, "data/copies"), copies].map((d) => statSync(d).mode & 0o077)).toEqual([0, 0]);
    expect(stop("Done.", true)).toEqual(QUIET);
    request("And take the header off.");
    write(file, FIRST + LAST, "");
    expect(stop().text.split("\n").slice(1, 2)).toEqual([HEAD_GONE]);
    expect(hook("start.sh", { hook_event_name: "SessionEnd", reason: "other" })).toEqual(QUIET);
    expect(existsSync(copies)).toBe(false);
  }, SLOW);

  it("are looked at under the name of a file with macros or of a template too", () => {
    const [letter, form] = ["Lettings.docm", "Lettings.dotx"].map((n) => join(work, n)) as [string, string];
    write(letter, FIRST + RENTS + LAST);
    write(form, FIRST + RENTS + LAST);
    request();
    write(letter, FIRST + LAST);
    write(form, FIRST + LAST);
    expect(stop().text.split("\n").filter((l) => l.startsWith("Lettings.") || l === TABLE_GONE)).toEqual([
      "Lettings.docm against the file as it was when this request came:",
      TABLE_GONE,
      "Lettings.dotx against the file as it was when this request came:",
      TABLE_GONE,
    ]);
  }, SLOW);

  // A user who may read every file has none that is shut.
  it.skipIf(process.getuid?.() === 0)("are looked at beside one that nobody may read by now", () => {
    const shut = join(work, "Keys.docx");
    write(shut, FIRST + DOGS + LAST);
    request();
    write(file, FIRST + LAST);
    write(shut, FIRST + LAST);
    chmodSync(shut, 0);
    const held = stop();
    expect([held.exit, ...held.text.split("\n").slice(0, 2)]).toEqual([2, "Lettings.docx against the file as it was when this request came:", TABLE_GONE]);
    expect(held.text).not.toContain("Keys.docx");
  }, SLOW);

  it("are said to be right only in what changed since, where they are held against what the last turn left", async () => {
    const env = { ...envOf(), CLAUDE_CODE_SESSION_ID: "orchard" };
    request();
    write(file, FIRST + LAST);
    expect(stop().text).toContain(TABLE_GONE);
    stop("The table is out, as you asked.", true);
    request("And say that dogs stay on the lead.");
    const mine = join(root, "t", "before.docx");
    copyFileSync(file, mine);
    write(file, FIRST + DOGS + LAST);
    const said = ": nothing to mend found in what changed since your last answer. What was open then is not named again.";
    expect(await runAo(["check", file, "--against", mine], env)).toEqual({ exit: 0, text: `Lettings.docx against before.docx${said}` });
    expect(await runAo(["check", file], env)).toEqual({ exit: 0, text: `Lettings.docx against the file as it was when this request came${said}` });
    // As after a script that failed before it saved.
    copyFileSync(mine, file);
    expect((await runAo(["check", file, "--against", mine], env)).text).toBe("Lettings.docx against before.docx: nothing in it has changed since your last answer.");
    // A document that no turn of the session has changed yet is held against what the person gave.
    write(join(work, "Notice.docx"), FIRST + LAST);
    request("Now the notice.");
    const given = join(root, "t", "given.docx");
    copyFileSync(join(work, "Notice.docx"), given);
    write(join(work, "Notice.docx"), FIRST + DOGS + LAST);
    expect((await runAo(["check", join(work, "Notice.docx"), "--against", given], env)).text).toMatch(/: nothing to mend found in what changed; older faults are not named\.$/u);
    // Where that turn ended with nothing to name in the document, no word of what was open.
    expect(stop()).toEqual(QUIET);
    request("And say it at the end too.");
    write(join(work, "Notice.docx"), FIRST + DOGS + LAST + DOGS);
    expect((await runAo(["check", join(work, "Notice.docx")], env)).text).toMatch(/: nothing to mend found in what changed since your last answer\.$/u);
  }, SLOW);

  it("are named with the scripts and test pictures the work left in the folder, once and by themselves too, but not those that stood there, that the reply names, in another form too, or that were asked for", () => {
    request();
    write(file, FIRST + DOGS + RENTS + LAST);
    mkdirSync(join(work, "out"));
    for (const name of ["build.py", "update.py", "out/page-1.png", "out/rents.json", "rents.csv", "yard.png", "yard.svg"]) writeFileSync(join(work, name), "pass\n");
    const reply = "Dogs are in the rules, and yard.png shows where they may run. Run update.py again next year.";
    const held = stop(reply);
    expect(held.exit).toBe(2);
    expect(held.text.split("\n")).toEqual([expect.stringMatching(/: build\.py, out\/ \(2 files\)\. /u), WHOLE]);
    expect(held.text).not.toMatch(/delete|remove|take away/iu);
    expect(stop(reply, true)).toEqual(QUIET);
    request("Take the dogs out again.");
    write(file, FIRST + RENTS + LAST);
    writeFileSync(join(work, "build.py"), "pass  # again\n");
    expect(stop()).toEqual(QUIET);
    rmSync(join(work, "build.py"));
    rmSync(join(work, "update.py"));
    request("Put the dogs back, and give me the script you do it with.");
    write(file, FIRST + DOGS + RENTS + LAST);
    writeFileSync(join(work, "dogs.py"), "pass\n");
    expect(stop()).toEqual(QUIET);
  }, SLOW);

  it("are said to lack the words that the answer gives as what the text says now, where a later run of a script lost them, whichever model works", () => {
    const answer = `I took the table out. The key: the text said "in the porch of the mill", and I changed it to "in the porch of the chapel".`;
    const said = `Your answer tells the person that the text now says "in the porch of the chapel", and those words stand nowhere in "Lettings.docx", its notes, comments and headers included. Where the file was written anew after that change, the change was lost: make it again, or tell them what the file says.`;
    request("The key hangs in the chapel now, and dogs stay on the lead.");
    write(file, FIRST + RENTS + LAST + DOGS);
    const held = stop(answer);
    expect(held.exit).toBe(2);
    expect(held.text.split("\n")).toEqual([said, WHOLE]);
    expect(stop(answer, true)).toEqual(QUIET);
    const record = join(root, "record.jsonl");
    writeFileSync(record, `${JSON.stringify({ type: "assistant", message: { model: "claude-orchard-9", content: [] } })}\n`);
    const stopLarge = (): Ran => hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, last_assistant_message: answer, transcript_path: record });
    request("The key hangs in the chapel now.");
    write(file, FIRST + RENTS + LAST);
    expect(stopLarge()).toEqual(held);
    request("The key hangs in the chapel now.");
    write(file, FIRST + RENTS + LAST.replace("mill", "chapel") + DOGS);
    expect(stopLarge()).toEqual(QUIET);
  }, SLOW);

  it("are said to lack the highlights with notes that a request asked for, where none changed and the answer does not say so", () => {
    const asked = "Can you go through the lettings and highlight every part that binds the grower, with a note on each saying what it means?";
    const answer = "Two parts bind the grower. **Hedges:** cut by the grower. **Gate:** locked at dusk.";
    request(asked);
    const held = stop(answer);
    expect(held.exit).toBe(2);
    expect(held.text.split("\n")).toEqual([
      'The request asks for highlights with a note on each, and "Lettings.docx" is as it was, with no marked copy beside it: your answer does not say so. Highlight the passages in a copy of it, each with its note on it, and name that copy in your answer.',
      WHOLE,
    ]);
    expect(stop(answer, true)).toEqual(QUIET);
    // An answer that speaks of marks, a request that a list may answer, and a file that was changed.
    request(asked);
    expect(stop(`${answer} I highlighted nothing in the file: say so if you want it there.`)).toEqual(QUIET);
    request("Highlight the main duties of the grower for me, and note anything odd.");
    expect(stop(answer)).toEqual(QUIET);
    request(asked);
    write(file, FIRST + DOGS + RENTS + LAST);
    expect(stop(answer).text).not.toContain("highlights");
    // One line of a stronger model's record.
    const record = join(root, "t", "record.jsonl");
    writeFileSync(record, `${JSON.stringify({ type: "assistant", message: { model: "claude-orchard-9", content: [] } })}\n`);
    request(asked);
    expect(hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, last_assistant_message: answer, transcript_path: record })).toEqual(QUIET);
  }, SLOW);

  it("are named by their whole path where they lie outside the folder worked in, beside a copy that the reply names", () => {
    request();
    const own = join(root, "steps");
    mkdirSync(join(own, "unpacked/word"), { recursive: true });
    copyFileSync(file, join(own, "before.docx"));
    writeFileSync(join(own, "unpacked/word/document.xml"), "<w:document/>\n");
    writeFileSync(join(own, "unpacked/[Content_Types].xml"), "<Types/>\n");
    write(file, FIRST + DOGS + RENTS + LAST);
    writeFileSync(join(work, "build.py"), "pass\n");
    const held = stop("Dogs are in the rules. The file as it was is ../steps/before.docx.");
    expect(held.text.split("\n")[0]).toContain(`: ${join(own, "unpacked")}/ (2 files), build.py. `);
  }, SLOW);

  it("are not looked for outside the folder worked in under the end of a longer name that the reply gives", () => {
    const stepIn = (name: string): string => {
      const folder = join(root, name);
      mkdirSync(folder);
      writeFileSync(join(folder, "dump.py"), "pass\n");
      write(join(folder, "form.docx"), FIRST + LAST);
      return folder;
    };
    request();
    stepIn("steps");
    write(join(work, "Blank form.docx"), FIRST + DOGS + RENTS + LAST);
    expect(stop("The rules without names are in **Blank form.docx**.")).toEqual(QUIET);
    request();
    const own = stepIn("more");
    writeFileSync(join(work, "build.py"), "pass\n");
    write(join(work, "Blank form.docx"), FIRST + RENTS + LAST);
    expect(stop("The dogs went from Blank form.docx, and form.docx in ../more has no table.").text).toContain(join(own, "dump.py"));
  }, SLOW);

  it("do not hold the turn where they lie in a folder that the session made for itself outside the one it works in, in a later request either", () => {
    const own = join(root, "steps");
    for (const more of ["dump.py", "verify.py"]) {
      request();
      mkdirSync(own, { recursive: true });
      copyFileSync(file, join(own, "before.docx"));
      writeFileSync(join(own, more), "pass\n");
      write(file, FIRST + (more === "dump.py" ? DOGS : "") + RENTS + LAST);
      expect(stop("The rule on dogs is as you asked. The file as it was is ../steps/before.docx.")).toEqual(QUIET);
    }
  }, SLOW);

  it("hold the turn where they lie in a folder outside the one it works in that the request asks for", () => {
    request("Put a copy with the rule on dogs into ../For the grower.");
    const to = join(root, "For the grower");
    mkdirSync(to);
    write(join(to, "Lettings with dogs.docx"), FIRST + DOGS + RENTS + LAST);
    writeFileSync(join(to, "build.py"), "pass\n");
    expect(stop("The copy is ../For the grower/Lettings with dogs.docx.").text).toContain(`: ${join(to, "build.py")}. `);
  }, SLOW);

  it("are named with every other new file too where something else holds the turn", () => {
    request();
    write(file, FIRST + LAST);
    writeFileSync(join(work, "rents.csv"), "plot,rent\n");
    expect(stop().text.split("\n").slice(-2)).toEqual([expect.stringContaining("not named in your reply: rents.csv."), WHOLE]);
  }, SLOW);

  it("are not held for what the reply says went, nor for a change well made", () => {
    request();
    write(file, FIRST + LAST);
    expect(stop("The hedges stay. I removed the table of rents, as you asked.")).toEqual(QUIET);
    request();
    write(file, FIRST + DOGS + LAST);
    expect(stop()).toEqual(QUIET);
    request();
    write(file, FIRST + DOGS + LAST, "");
    expect(stop("I took the old header out.")).toEqual(QUIET);
  }, SLOW);

  it("are not held for words that say openly what is not known, where the reply names them, and are never asked for made-up ones", async () => {
    const [book, deck, pdf] = ["Pickers.xlsx", "Pickers.pptx", "Foreman.pdf"].map((n) => join(work, n)) as [string, string, string];
    const all = (open: boolean): void => {
      const [ids, owner] = open ? ["TBC-1 to TBC-4", "TBC"] : ["", ""];
      write(file, FIRST + LAST + (open ? para(`Pickers' numbers: ${ids}. Foreman: ${owner}.`) : ""));
      const sheet = new XSheet("Pickers");
      sheet.line(1, 1, [{ v: "Picker" }, { v: "Number" }]);
      sheet.line(2, 1, [{ v: "Isbet Rowe" }, { v: "P-17" }]);
      if (open) sheet.line(3, 1, [{ v: "North" }, { v: "TBC-1" }]);
      copyFileSync(bookFile("Pickers.xlsx", [sheet]), book);
      writeFileSync(deck, smallDeck("Pickers", [{ layout: "Title Only", pieces: [titleOf("Pickers of the north plot"), boxOf("Foreman", 2, open ? "Foreman: TBC" : "Foreman: Isbet Rowe")] }]));
      writeFileSync(pdf, formOf([{ name: "Foreman", value: owner, drawn: owner }]));
    };
    const turn = (reply: string): Ran => {
      all(false);
      request();
      all(true);
      return stop(reply);
    };
    expect(turn("Employee IDs are `TBC-1` to `TBC-4`, because I don't have the requisition numbers. Owner is `TBC`")).toEqual(QUIET);
    rmSync(copies, { recursive: true });
    const held = turn("Done.").text.split("\n").filter((l) => l.startsWith("- "));
    expect(held).toHaveLength(4);
    for (const line of held)
      expect(line).toMatch(/"TBC" stands there for what is not known yet\. Write it only if the request or the file gives it; else leave it as it stands and name it in your reply\. Never make one up\.$/u);
  }, SLOW);

  it("are held for a new document against the one it was made from", () => {
    request();
    write(join(work, "Lettings to send.docx"), FIRST + LAST + DOGS);
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 2)).toEqual(["Lettings to send.docx against Lettings.docx:", TABLE_GONE]);
  }, SLOW);

  it("are held for a new document that the turn put outside the folder, where the reply names it, and are the session's from then on", () => {
    const [out, letters] = [join(root, "out"), join(root, "home/Letters")];
    for (const d of [out, letters]) mkdirSync(d);
    const before = join(letters, "Older.docx");
    write(before, FIRST + LAST);
    request();
    // One that stood there before the request is held against nothing: how it was, no copy tells.
    write(before, LAST);
    write(join(out, "Lettings 2027.docx"), FIRST + LAST);
    expect(stop("The older letter is `~/Letters/Older.docx`, and a new one is done.")).toEqual(QUIET);
    const beside = stop("The new one is `Lettings 2027.docx`, with no table.\n");
    expect(beside.exit).toBe(2);
    expect(beside.text).toContain(`${join(out, "Lettings 2027.docx")} against Lettings.docx`);
    write(join(out, "Lettings 2027.docx"), FIRST + RENTS + LAST);
    expect(stop("The new one is `Lettings 2027.docx`.", true)).toEqual(QUIET);
    request("And one for the grower.");
    write(join(letters, "Lettings, for the grower.docx"), FIRST + LAST);
    const atHome = stop("It is at **~/Letters/Lettings, for the grower.docx**.");
    expect(atHome.exit).toBe(2);
    expect(atHome.text).toContain(`${join(letters, "Lettings, for the grower.docx")} against `);
    expect(atHome.text).toContain(TABLE_GONE);
    expect(stop("It is at **~/Letters/Lettings, for the grower.docx**.", true)).toEqual(QUIET);
    write(join(out, "Lettings 2027.docx"), FIRST + DOGS + LAST);
    expect(request("Thank you.").text).toContain(`"${join(out, "Lettings 2027.docx")}"`);
  }, SLOW);

  it("are neither the parts of an unpacked one nor a step on the way that the reply passes over", () => {
    request();
    const before = (path: string, body: string): void => {
      const [at, then] = [join(work, path), new Date(Date.now() - 1000)];
      mkdirSync(dirname(at), { recursive: true });
      write(at, body);
      utimesSync(at, then, then);
    };
    before("x/word/embeddings/Microsoft_Word_Document1.docx", FIRST + LAST);
    before("steps/draft.docx", FIRST + LAST);
    write(file, FIRST + DOGS + RENTS + LAST);
    expect(stop("The lettings are tidied.")).toEqual(QUIET);
    request("Tidy them again.");
    before("steps/short.docx", FIRST + DOGS + LAST);
    write(file, FIRST + DOGS + RENTS + LAST + DOGS);
    const held = stop("The lettings are tidied, with a shorter version in steps/short.docx.");
    expect(held.exit).toBe(2);
    expect(held.text).toMatch(/^steps\/short\.docx.*:\n.*table "Plot Rent North 240".* is gone/u);
  }, SLOW);

  it("are held for one written anew in other words that has the figures of a text and not those of its footnotes", () => {
    const note = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
    const plots = [["North", 240, 1150], ["South", 310, 1275], ["Mill", 185, 960], ["Brook", 410, 1640], ["Lane", 225, 1080]] as const;
    const body = plots.map(([plot, rent, trees], n) => para(`Plot ${plot} brings £${rent} a year and bears ${trees} trees.`).replace("</w:p>", `${n < 2 ? note(n + 1) : ""}</w:p>`)).join("");
    copyFileSync(wordFileWithNotes("Orchard memo.docx", body, ["The water comes on top, £36 a plot.", "Its fence was put up in the spring for £720."]), join(work, "Orchard memo.docx"));
    const anew = (of: readonly (typeof plots)[number][]): string => of.map(([plot, rent, trees]) => para(`${trees} trees stand on ${plot}, let for £${rent}.`)).join("");
    request("Make a paper for the owners of the memo.");
    write(join(work, "Paper.docx"), anew(plots));
    write(join(work, "Paper with the notes.docx"), anew(plots) + para("Water is £36 more, and the fence on South cost £720."));
    write(join(work, "Two plots.docx"), anew(plots.slice(0, 2)));
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").filter((l) => l.startsWith("- "))).toEqual([
      '- the text: it has the figures of the text of "Orchard memo.docx", but not £36 and £720, which stand in that file\'s notes: "The water comes on top, £36 a plot." and "Its fence was put up in the spring for £720.". Put in what those notes say, or say in your reply that they are left out.',
    ]);
  }, SLOW);

  it("are held for a long one written anew from a text whose pages are numbered that numbers none of its own", () => {
    const beds = Array.from({ length: 24 }, (_, n) => ({ bed: 101 + n, trees: 340 + 7 * n }));
    const numbered = '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>';
    const anew = beds.map(({ bed, trees }) => para(`The growers count ${trees} trees on bed ${bed}, and whoever takes it on keeps its ditch clear, cuts the hedge once the birds have left it, props the heavy branches before the wind comes, and stacks the fallen wood by the gate for the owners to fetch in the winter.`)).join("");
    write(join(work, "Beds.docx"), beds.map(({ bed, trees }) => para(`Bed ${bed} bears ${trees} trees.`)).join(""), numbered);
    request("Make a paper for the growers of the beds.");
    write(join(work, "Paper.docx"), anew);
    write(join(work, "Paper with its pages numbered.docx"), anew, numbered);
    write(join(work, "Short paper.docx"), beds.map(({ bed, trees }) => para(`${trees} trees on ${bed}.`)).join(""));
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").filter((l) => l.startsWith("- "))).toEqual([
      '- the file: its pages bear no number, where those of "Beds.docx", whose figures it has, bear one at the head: "Page 1". Number its pages too, by a PAGE field in its header, or say in your reply that they are not numbered.',
    ]);
  }, SLOW);

  it("are held for a long one written anew from a text whose pages say who may read them that does not say it", () => {
    const beds = Array.from({ length: 24 }, (_, n) => ({ bed: 101 + n, trees: 340 + 7 * n }));
    const running = (words: string): string => `<w:p><w:r><w:t>${words}</w:t></w:r></w:p>`;
    const anew = beds.map(({ bed, trees }) => para(`The growers count ${trees} trees on bed ${bed}, and whoever takes it on keeps its ditch clear, cuts the hedge once the birds have left it, props the heavy branches before the wind comes, and stacks the fallen wood by the gate for the owners to fetch in the winter.`)).join("");
    write(join(work, "Beds.docx"), beds.map(({ bed, trees }) => para(`Bed ${bed} bears ${trees} trees.`)).join(""), running("Orchard trust · Internal · Page"));
    write(join(work, "Audit.docx"), beds.map(({ bed, trees }) => para(`Bed ${bed} was found with ${trees} trees.`)).join(""), running("Internal audit of the beds"));
    request("Make a paper for the growers of the beds.");
    write(join(work, "Paper.docx"), anew);
    write(join(work, "Marked paper.docx"), anew, running("Internal"));
    write(join(work, "Short paper.docx"), beds.map(({ bed, trees }) => para(`${trees} trees on ${bed}.`)).join(""));
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").filter((l) => l.startsWith("- "))).toEqual([
      '- the file: its pages do not say "Internal", as those of "Beds.docx", whose figures it has, do at the head. Put that word into its header too if the same people are to read it, or say in your reply that it is left out.',
    ]);
  }, SLOW);

  it("are held for one joined from several against each, and what one of them lost is said under its name", () => {
    const boats = para("A boat lies in the rack that bears its number, bottom up, with its oars beneath it.");
    write(join(work, "Boats.docx"), boats, para("Boat rules"));
    request();
    write(join(work, "Rules.docx"), FIRST + LAST + boats);
    expect(stop().text.split("\n").slice(0, 3)).toEqual([
      expect.stringMatching(/^Rules\.docx against (?:Lettings\.docx and Boats\.docx|Boats\.docx and Lettings\.docx):$/u),
      TABLE_GONE.replace("the text:", "Lettings.docx:").replace("the file as it was", "Lettings.docx"),
      "Mend what is wrong, and leave what was meant or what the person changed: you decide.",
    ]);
  }, SLOW);

  it("are held as they were when a second message comes while the work runs", () => {
    request();
    write(file, FIRST + LAST);
    write(join(work, "Lettings to send.docx"), FIRST + LAST + DOGS);
    request("Oh, and the dogs.");
    const held = stop().text.split("\n");
    expect(held.filter((l) => l === TABLE_GONE)).toHaveLength(2);
    expect(held).toContain("Lettings to send.docx against Lettings.docx:");
  }, SLOW);

  it("are left to ao's own hand-over where ao saved and closed them", async () => {
    request();
    const env = { ...envOf(), CLAUDE_CODE_SESSION_ID: "orchard" };
    await runAo(["open", file], env);
    editBody(file, (lines) => lines.map((l) => l.replace("at dusk", "at nightfall")));
    expect(stop().text).toContain("holds edits no save took");
    const saved = await runAo(["save", file], env);
    expect(saved.exit, saved.text).toBe(0);
    expect((await runAo(["close", file], env)).exit).toBe(0);
    expect(stop()).toEqual(QUIET);
  }, SLOW);

  it("are named with the command that looks at them where ao is not there yet", () => {
    launcher(false);
    request();
    expect(stop()).toEqual(QUIET);
    write(file, FIRST + LAST);
    write(join(work, "Note.docx"), DOGS);
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(1)).toEqual([`ao check "${file}" --against "${join(copies, "was", file)}"`, `ao check "${join(work, "Note.docx")}"`, `Mend what is wrong, and leave what was meant or what the person changed: you decide. ${WHOLE}`]);
    expect(stop("Done.", true)).toEqual(QUIET);
  });

  it("are named with that command, once, where their check did not come to its end, and where ao ended with no answer", () => {
    request();
    write(file, FIRST + LAST);
    const held = stop("Done.", false, { AO_LIMIT_S: "0.1" });
    expect(held.exit).toBe(2);
    expect(held.text.split("\n")).toEqual([
      "Lettings.docx against the file as it was when this request came:",
      `The check did not come to its end. Not looked at: what is gone, the contents list, the references and the looks; what else shows wrong; words and figures the change left as they were; where its pages end. Run it yourself: ao check "Lettings.docx" --against "${join(copies, "was", file)}"`,
      "Mend what is wrong, and leave what was meant or what the person changed: you decide.",
      WHOLE,
    ]);
    expect(stop()).toEqual(QUIET);
    writeFileSync(join(root, "plugin/skills/office/scripts/ao"), "#!/bin/sh\nexit 134\n");
    expect(stop().text.split("\n").slice(0, 2)).toEqual(["Nothing has checked the documents this request changed. Run each of these:", `ao check "${file}" --against "${join(copies, "was", file)}"`]);
  }, SLOW);

  it("are what ao check goes by in the meantime, where no command names the file as it was", async () => {
    request();
    write(file, FIRST + LAST);
    const env = { ...envOf(), CLAUDE_CODE_SESSION_ID: "orchard" };
    const said = { exit: 1, text: `Lettings.docx against the file as it was when this request came, the worst first:\n${TABLE_GONE}\n${MAYBE_OTHERS}` };
    expect(await runAo(["check", file], env)).toEqual(said);
    expect(await runAo(["check", file, "--against", file], env)).toEqual(said);
    const made = join(work, "Lettings to send.docx");
    write(made, FIRST + LAST + DOGS);
    expect(await runAo(["check", made], env)).toEqual({ exit: 1, text: `Lettings to send.docx against Lettings.docx, the worst first:\n${TABLE_GONE}\n${MAYBE_OTHERS}` });
  }, SLOW);

  it("are looked at by themselves by ao check where they stand as they came, and where the request found none", async () => {
    const env = { ...envOf(), CLAUDE_CODE_SESSION_ID: "orchard" };
    const open = FIRST + ["Let from", "Rent due", "Keys back"].map((what) => para(`${what}: Error! Bookmark not defined.`)).join("");
    write(file, open);
    request();
    expect((await runAo(["check", file], env)).text).toMatch(/^Lettings\.docx, the worst first:\n- .*Error! Bookmark not defined/u);
    rmSync(file);
    hook("start.sh", { hook_event_name: "SessionEnd" });
    request();
    write(file, open);
    expect(stop().text).toMatch(/^Lettings\.docx:\n- .*Error! Bookmark not defined/u);
  }, SLOW);
});

describe("what the person changes after a turn's end", () => {
  const end = (): Ran => hook("start.sh", { hook_event_name: "SessionEnd", reason: "other" });
  const RISEN = RENTS.replace("240", "265");

  it("stands beside the next request, in a process of its own too, and is named again where the work then takes it out", () => {
    request();
    write(file, FIRST + DOGS + RENTS + LAST);
    expect(stop("Dogs are in.")).toEqual(QUIET);
    expect(end()).toEqual(QUIET);
    write(file, FIRST + DOGS + RISEN + LAST);
    const theirs = readFileSync(file);
    write(join(work, "Tenants.docx"), DOGS);
    const told = request("Now the hedges.");
    expect(told.exit).toBe(0);
    expect(told.text.split("\n")).toEqual([
      '"Lettings.docx" was changed after your last turn, by the person or a program of theirs:',
      expect.stringMatching(/^- .*"North", Rent: 240 is now 265$/u),
      '"Tenants.docx" is new since your last turn.',
    ]);
    expect(request("And the gate.")).toEqual(QUIET);
    write(file, FIRST + DOGS + DOGS + RENTS + LAST);
    const [head, lost, at] = stop("Hedges are in.").text.split("\n");
    expect(head).toBe('"Lettings.docx" against the file as the person left it:');
    expect(lost).toMatch(/"North", Rent: 265 is 240 again/u);
    const kept = join(copies, "hand/b", file);
    expect(at).toBe(`The file as they left it is ${kept}.`);
    expect(readFileSync(kept).equals(theirs)).toBe(true);
    expect(stop("Hedges are in.", true)).toEqual(QUIET);
    expect(request("Good.")).toEqual(QUIET);
  }, SLOW);

  it("is said to be there where no line tells what it is, and a file only saved again is not", () => {
    request();
    write(file, FIRST + DOGS + RENTS + LAST);
    expect(stop("Dogs are in.")).toEqual(QUIET);
    editMain(file, (xml) => xml.replace("<w:p>", '<w:p w:rsidR="00A1B2C3">'));
    expect(request("Now the hedges.")).toEqual(QUIET);
    expect(stop("They stand.")).toEqual(QUIET);
    editMain(file, (xml) => xml.replace("<w:p ", '<w:p w:rsidRPr="00A1B2C4" ').replace(/(<w:p [^>]*>)/u, '$1<w:pPr><w:spacing w:line="480" w:lineRule="auto"/></w:pPr>'));
    expect(request("And the gate.").text).toBe('"Lettings.docx" was changed after your last turn, by the person or a program of theirs, in something ao cannot name: look at it again before you go by it.');
  }, SLOW);

  it("is found, as is what the work changed, among hundreds that another program only touched and that were written before", () => {
    const [far, others, late] = [join(root, "home/Rates.docx"), ...[300, 5].map((n) => Array.from({ length: n }, (_, k) => join(work, `Bed ${n} ${k}.docx`)))] as [string, string[], string[]];
    for (const path of [far, ...others, ...late]) writeFileSync(path, "beds");
    for (const path of [far, ...others]) utimesSync(path, 1e9, 1e9);
    const touch = (): void => others.forEach((path) => chmodSync(path, 0o600));
    request('Take the rates from "~/Rates.docx".');
    expect(stop()).toEqual(QUIET);
    touch();
    write(file, FIRST + RISEN + LAST);
    const old = others.slice(100, 101);
    for (const path of [far, ...late, ...old]) writeFileSync(path, "more beds");
    const told = request("Thanks.").text;
    for (const path of [file, ...late, ...old].map((p) => basename(p)).concat(far)) expect(told).toContain(`"${path}" was changed after your last turn`);
    touch();
    write(file, FIRST + LAST);
    expect(stop().text).toMatch(/the table "Plot Rent North 265" .* is gone/u);
  }, SLOW);

  it("is named once where the work then empties what they filled in of a form, and beside it only what they had not", () => {
    const form = join(work, "Signup.pdf");
    const fill = (...answers: readonly [phone: string, course: string, teacher: string]): void =>
      writeFileSync(form, formOf(["Phone", "Course", "Teacher"].map((name, k) => ({ name, value: answers[k] ?? "", drawn: answers[k] ?? "" }))));
    fill("", "", "");
    request();
    fill("555 010", "", "");
    expect(stop()).toEqual(QUIET);
    fill("555 010", "Bowls and mugs", "Ines Falk");
    expect(request("Now the date.").text).toContain('"Course": "Bowls and mugs" is new');
    fill("", "", "");
    const said = stop().text.split("\n").filter((l) => l.startsWith("- "));
    expect(said).toEqual([
      expect.stringContaining('"Course": "Bowls and mugs" is not there; "Teacher": "Ines Falk" is not there. Put it back'),
      expect.stringContaining('"Phone" is empty, where the file held "555 010". Say in your reply that it was emptied'),
    ]);
    fill("555 010", "", "");
    expect(stop()).toEqual(QUIET);
  }, SLOW);

  it("says nothing of another paper that the request named", () => {
    const abroad = join(work, "Lettings abroad.docx");
    const onLetter = (at: string): void => editMain(at, (xml) => xml.replace('w:w="11906" w:h="16838"', 'w:w="12240" w:h="15840"'));
    for (const at of [file, abroad]) write(at, para("Dear Mr Fell, the orchard is let by the season to one grower.") + LAST);
    request("Our grower is in Vermont now: set the one for abroad on Letter paper instead of A4.");
    onLetter(abroad);
    expect(stop()).toEqual(QUIET);
    request("Tidy the other letter so that it stays on one A4 page.");
    onLetter(file);
    expect(stop().text).toContain("its look as a whole is another now: Letter pages (A4 before)");
  }, SLOW);

  it("says nothing of a look that the request asked for, and names one where it asked for the old one", () => {
    const second = join(work, "Lettings, the west side.docx");
    const start = (at: string): void => copyFileSync(wordFile("Lettings.docx", FIRST + LAST, HEAD, "Lettings"), at);
    const anew = (at: string): void => {
      start(at);
      editMain(at, (xml) => xml.replace(/w:right="\d+"/u, 'w:right="2268"').replace(/w:left="\d+"/u, 'w:left="2268"'));
      editStyles(at, (xml) => xml.replace("</cp:", '<dcterms:created xmlns:dcterms="http://purl.org/dc/terms/">2031-05-04T17:30:00Z</dcterms:created></cp:'), "/docProps/core.xml");
    };
    for (const at of [file, second]) start(at);
    request("I read this one out at the gate: give it big type and wide margins. Keep the words.");
    anew(file);
    expect(stop()).toEqual(QUIET);
    request("Put the day in the one for the west side, and keep its type and its margins as they are.");
    anew(second);
    expect(stop().text).toContain("its look as a whole is another now: margins of 2.5/4/2.5/4 cm");
  }, SLOW);

  it("says nothing of a typed number in a formula's place that the request gave", () => {
    const book = join(work, "Kilns.xlsx");
    const save = (...read: readonly (number | null)[]): void => {
      const s = new XSheet("Meters");
      s.cols.push({ min: 1, max: 4, width: 16 });
      s.line(1, 1, [{ v: "Kiln" }, { v: "June" }, { v: "July" }, { v: "Used" }]);
      for (const [k, was] of [2360, 2380, 2399].entries()) {
        const at = read[k] ?? null;
        const now = at === null ? { f: `B${k + 2}+12`, v: was + 12 } : { v: at };
        s.line(k + 2, 1, [{ v: `Kiln ${k + 1}` }, { v: was }, now, { f: `C${k + 2}-B${k + 2}`, v: now.v - was }]);
      }
      copyFileSync(bookFile("Kilns.xlsx", [s]), book);
    };
    save(null, null, null);
    request("Kiln 3 stood at 2,423 at the end of July: put that in for the estimate.");
    save(null, null, 2423);
    expect(stop()).toEqual(QUIET);
    request("Now the reading of kiln 2.");
    save(null, 2400, 2423);
    expect(stop().text).toContain("a typed number stands where the formula `=B3+12` was");
    // Left so, it is not said again; the same done to another cell at a later request is.
    save(null, 2401, 2423);
    expect(stop()).toEqual(QUIET);
    request("And of kiln 1.");
    save(2370, 2401, 2423);
    expect(stop().text).toContain("a typed number stands where the formula `=B2+12` was");
  }, SLOW);

  it("is named once where the work then writes figures over formulas they put in, but not with those over formulas that stood there", () => {
    const book = join(work, "Kilns.xlsx");
    const save = (day: (row: number) => string | number, ash: string | number | null): void => {
      const s = new XSheet("Kilns");
      const cell = (x: string | number, v: number) => (typeof x === "string" ? { f: x, v } : { v: x });
      s.line(1, 1, ["Kiln", "Loads", "Days", "A day", ...(ash === null ? [] : ["Ash"])].map((v) => ({ v })));
      for (const [k, name] of ["North", "East", "South"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 }, { v: 3 }, cell(day(k + 2), 4), ...(ash === null ? [] : [cell(typeof ash === "string" ? `${ash}${k + 2}*2` : ash, 24)])]);
      copyFileSync(bookFile("Kilns.xlsx", [s]), book);
    };
    const reckoned = (row: number): string => `B${row}/C${row}`;
    const lines = (): string[] => stop().text.split("\n").filter((l) => l.startsWith("- "));
    save(reckoned, null);
    request();
    expect(stop()).toEqual(QUIET);
    save(reckoned, "B");
    expect(request("Now the ash.").text).toContain('the column E ("Ash") is new');
    save(reckoned, 30);
    expect(lines()).toEqual([expect.stringMatching(/the file has it no more: E2 \("North", Ash\): 24 \(=B2\*2\) is 30 now; E3 /u)]);
    save(() => 5, 30);
    expect(lines()).toEqual([expect.stringContaining("6 typed numbers stand where formulas like `=B2/C2` were")]);
  }, SLOW);

  it("is named once for each sheet whose note the work then lost, but not where the reply says that they went", () => {
    const book = join(work, "Kilns.xlsx");
    const save = (...notes: readonly string[]): void => {
      const sheets = ["Kilns", "Glazes"].map((name, k) => {
        const s = new XSheet(name);
        for (const [i, row] of [["What", "Loads"], ["North", 12], ["East", 17]].entries()) s.line(i + 1, 1, row.map((v) => ({ v })));
        if (notes[k] !== undefined) s.notes.push({ ref: "B2", author: "Till", text: notes[k] });
        return s;
      });
      copyFileSync(bookFile("Kilns.xlsx", sheets), book);
    };
    const [damp, ash] = ["The north kiln was damp until March", "Ask Mara for the ash"];
    const turn = (reply: string): Ran => {
      save(damp, ash);
      request("Go on.");
      save();
      return stop(reply);
    };
    save();
    request();
    expect(stop()).toEqual(QUIET);
    const line = (sheet: string, note: string): string =>
      `- sheet "${sheet}": the person changed this after your last turn, and the file has it no more: the note "${note}" at B2 is not there. Put it back, unless this request asked to change it.`;
    expect(turn("Done.").text.split("\n").filter((l) => l.startsWith("- "))).toEqual([line("Kilns", damp), line("Glazes", ash)]);
    expect(turn("I took both of your notes out, as you asked.")).toEqual(QUIET);
  }, SLOW);

  it("is not said of the work's own changes, of a turn that was broken off, nor where the file is as it was", () => {
    request();
    write(file, FIRST + DOGS + RENTS + LAST);
    expect(request("Go on.")).toEqual(QUIET);
    const own = readFileSync(file);
    expect(stop("Dogs are in.")).toEqual(QUIET);
    write(file, FIRST);
    writeFileSync(file, own);
    expect(request("Thanks.")).toEqual(QUIET);
    expect(stop()).toEqual(QUIET);
    rmSync(file);
    expect(request("Where is it?").text).toBe('"Lettings.docx" is gone since your last turn.');
  }, SLOW);
});

describe("what the work itself made at an earlier request", () => {
  const TOLLS = RENTS.replace("Rent", "Toll").replace("240", "3");

  it("is not said to be gone when a later one takes it out, but is where the person put it there, two requests before or earlier", () => {
    const turn = (body: string, prompt = "Go on."): Ran => {
      expect(request(prompt).text).not.toContain("start.sh");
      write(file, body);
      return stop();
    };
    const all = FIRST + RENTS + LAST;
    expect(turn(all + TOLLS, "Put the tolls in.")).toEqual(QUIET);
    expect(turn(all + TOLLS + DOGS)).toEqual(QUIET);
    expect(turn(all + DOGS, "Take the tolls out again.")).toEqual(QUIET);
    expect(turn(FIRST + LAST + DOGS).text.split("\n").slice(1, 2)).toEqual([TABLE_GONE]);
    write(file, FIRST + LAST + DOGS + TOLLS);
    const [hedges, ditches] = [para("Hedges are cut in May."), para("Ditches are cleared in June.")];
    expect(turn(FIRST + LAST + DOGS + TOLLS + hedges)).toEqual(QUIET);
    expect(turn(FIRST + LAST + DOGS + TOLLS + hedges + ditches)).toEqual(QUIET);
    expect(turn(FIRST + LAST + DOGS + hedges + ditches).text).toMatch(/the table "Plot Toll North 3".* is gone/u);
  }, SLOW);

  it("is not said to be gone with the sheet it is on, nor from a sheet that stays", () => {
    const book = join(work, "Kilns.xlsx");
    const save = (...sheets: readonly (readonly [name: string, note?: string])[]): void => {
      const made = sheets.map(([name, note]) => {
        const s = new XSheet(name);
        s.line(1, 1, [{ v: "Kiln" }, { v: "Loads" }]);
        s.line(2, 1, [{ v: name }, { v: 12 }]);
        if (note !== undefined) s.notes.push({ ref: "B2", author: "Till", text: note });
        return s;
      });
      copyFileSync(bookFile("Kilns.xlsx", made), book);
    };
    const turn = (...sheets: readonly (readonly [name: string, note?: string])[]): Ran => {
      expect(request("Go on.").text).not.toContain("start.sh");
      save(...sheets);
      return stop();
    };
    save(["North"]);
    expect(turn(["North", "Counted twice"], ["Half loads", "A trial"])).toEqual(QUIET);
    expect(turn(["North", "Counted twice"], ["Half loads"])).toEqual(QUIET);
    expect(turn(["North"])).toEqual(QUIET);
    save(["North"], ["Damp"]);
    expect(turn(["North"]).text).toContain('sheet "Damp": the person changed this');
  }, SLOW);

  it("is said to be gone where it is a whole sheet that an answer named, and no request or answer takes it out", () => {
    const [from, book, record] = [join(work, "Kilns.xlsx"), join(work, "Kilns, reckoned.xlsx"), join(root, "record.jsonl")];
    const save = (to: string, ...names: readonly string[]): void => {
      const made = names.map((name) => {
        const s = new XSheet(name);
        for (let r = 1; r < 6; r++) s.line(r, 1, [{ v: `${name.slice(0, 5)} ${r}` }, { v: name.length * 100 + r }]);
        return s;
      });
      copyFileSync(bookFile("Kilns.xlsx", made), to);
    };
    const answers: string[] = [];
    const turn = (prompt: string, reply: string, ...names: readonly string[]): Ran => {
      expect(request(prompt).text).not.toContain("start.sh");
      save(book, ...names);
      const ended = hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, last_assistant_message: reply, transcript_path: record });
      answers.push(JSON.stringify({ type: "assistant", isSidechain: false, message: { model: "a-small-haiku", content: [{ type: "text", text: reply }] } }));
      writeFileSync(record, `${answers.join("\n")}\n`);
      return ended;
    };
    const gone = '- the workbook: the sheet "Loads" is gone.';
    save(from, "Kilns");
    writeFileSync(record, "");
    const first = "The new **Loads** sheet has the loads of each kiln.";
    expect(turn("Reckon the loads in a new file.", first, "Kilns", "Loads")).toEqual(QUIET);
    expect(turn("And the firings by month.", "I've added the sheet Firings; nothing else of the file is changed.", "Kilns", "Firings").text).toContain(gone);
    expect(turn("Put the loads back.", first, "Kilns", "Firings", "Loads")).toEqual(QUIET);
    expect(turn("And the ash by week.", "The ash is in.", "Kilns", "Loads", "Ash").text).toContain('- the workbook: the sheet "Firings" is gone.');
    expect(turn("Take the loads out again.", "Done.", "Kilns", "Ash")).toEqual(QUIET);
  }, SLOW);

  it("may be worded anew or left out of a new version, a note of its own as well as one in a file it made, but not what the person wrote", async () => {
    const [book, made] = [join(work, "Kilns.xlsx"), join(work, "Glazes.xlsx")];
    const save = (to: string, ...notes: readonly string[]): void => {
      const isKilns = to !== made;
      const s = new XSheet(isKilns ? "Kilns" : "Glazes");
      s.line(1, 1, isKilns ? [{ v: "Kiln" }, { v: "Loads" }] : [{ v: "Glaze" }, { v: "Buckets left" }]);
      for (const [k, name] of (isKilns ? ["North", "East", "South"] : ["Celadon", "Tenmoku", "Shino"]).entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + 5 * k }]);
      for (const [k, text] of notes.entries()) if (text !== "") s.notes.push({ ref: `B${k + 2}`, author: "Till", text });
      copyFileSync(bookFile("Kilns.xlsx", [s]), to);
    };
    const turn = (to: string, ...notes: readonly string[]): Ran => {
      expect(request("Go on.").text).not.toContain("start.sh");
      save(to, ...notes);
      return stop();
    };
    const [damp, own, anew] = ["The north kiln was damp until March", "Counted twice, once by the wood and once by the ash", "Counted by the wood alone, as the ash was wet"];
    save(book, damp);
    expect(turn(book, damp, own)).toEqual(QUIET);
    expect(turn(book, damp, anew)).toEqual(QUIET);
    // So it is for ao check in the meantime, whether a command names the file as it was or not.
    const before = join(root, "Kilns, before.xlsx");
    copyFileSync(book, before);
    request("Go on.");
    save(book, damp, own);
    const env = { ...envOf(), SOFFICE: "none", CLAUDE_CODE_SESSION_ID: "orchard" };
    expect((await runAo(["check", book], env)).text).toMatch(/: nothing to mend found/u);
    expect((await runAo(["check", book, "--against", before], env)).text).toMatch(/: nothing to mend found/u);
    save(book, "The north kiln dries slowly, says Mara", own);
    expect((await runAo(["check", book, "--against", before], env)).text).toMatch(/no longer says what they wrote, "The north kiln was damp until March"(?![^]*no longer says)/u);
    expect((await runAo(["check", book], env)).text).toMatch(/no longer says what they wrote, "The north kiln was damp until March"(?![^]*no longer says)/u);
    save(book, damp, anew);
    expect(stop()).toEqual(QUIET);
    expect(turn(made, own)).toEqual(QUIET);
    expect(turn(made, anew)).toEqual(QUIET);
    expect(turn(join(work, "Kilns, to hang up.xlsx"), damp)).toEqual(QUIET);
    expect(turn(join(work, "Kilns, for Mara.xlsx"), damp, "The wood was counted, and the ash left alone")).toEqual(QUIET);
    expect(turn(join(work, "Kilns, short.xlsx"), "", anew).text).toContain('"The north kiln was damp until March"');
    expect(turn(book, "The north kiln dries slowly, says Mara", anew).text).toContain('is signed Till and no longer says what they wrote, "The north kiln was damp until March"');
  }, SLOW);
});

describe("a turn whose session names its model", () => {
  /** The end of a turn whose session's record says that `model` answered, and that its tools showed `shown`. */
  const stopOf = (model: string, reply = "Done.", active = false, ...shown: readonly { readonly at: number; readonly text: string }[]): Ran => {
    const record = join(root, "record.jsonl");
    const lines = [{ type: "assistant", message: { model } }, { type: "assistant", message: { model: "<synthetic>" } }, { type: "user", message: { content: '"model":"claude-haiku-9" and the "assistant"' } }];
    const results = shown.map(({ at, text }) => ({ type: "user", timestamp: new Date(at).toISOString(), message: { content: [{ type: "tool_result", tool_use_id: "one", content: [{ type: "text", text }] }] } }));
    writeFileSync(record, [...lines, ...results].map((l) => `${JSON.stringify(l)}\n`).join(""));
    return hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: active, last_assistant_message: reply, transcript_path: record });
  };
  const LARGE = "claude-orchard-9";

  it("ends for a larger one where what is found may be meant, and says that beside the next request where the document is as the turn left it", () => {
    const was = readFileSync(file);
    request();
    write(file, FIRST + LAST);
    writeFileSync(join(work, "build.py"), "pass\n");
    expect(stopOf(LARGE)).toEqual(QUIET);
    const told = request("Now the hedges.");
    const kept = join(copies, "hand/was", file);
    expect(told.exit).toBe(0);
    expect(told.text.split("\n")).toEqual([
      'ao check on "Lettings.docx", as your last turn left it:',
      TABLE_GONE,
      `The file as it was before that turn is ${kept}.`,
      "Mend what is wrong as you work on this request, and tell the person what you mended or what stands open, not that a check found it. Leave what was meant.",
    ]);
    expect(readFileSync(kept).equals(was)).toBe(true);
    expect(stopOf(LARGE)).toEqual(QUIET);
    expect(request("Thanks.")).toEqual(QUIET);
    write(file, FIRST + LAST, "");
    expect(stopOf(LARGE)).toEqual(QUIET);
    write(file, FIRST + DOGS + LAST, "");
    expect(request("Good.").text).not.toMatch(/ao check on|is gone/u);
  }, SLOW);

  it.each([
    { when: "in that turn", since: 0, next: QUIET },
    { when: "before the request came, but tells it", since: 60_000, next: expect.objectContaining({ exit: 0, text: expect.stringContaining(TABLE_GONE) }) },
  ])("ends for a larger one, and says nothing beside the next request of what a check of its own showed it $when", ({ since, next }) => {
    const text = `Lettings.docx against /tmp/was.docx:\n${TABLE_GONE}\nSome of this may be somebody else's change: leave that as it is.`;
    request();
    write(file, FIRST + LAST);
    expect(stopOf(LARGE, "Done.", false, { at: Date.now() - since, text })).toEqual(QUIET);
    expect(request("Now the hedges.")).toEqual(next);
  }, SLOW);

  /** Whether a process of this test's own ao still runs, once it had a moment to end. */
  const runsStill = (): boolean => spawnSync("sh", ["-c", 'n=0; while ps -A -o args= | grep -F -- "$1" | grep -qv grep; do n=$((n + 1)); [ "$n" -lt 50 ] || exit 1; sleep 0.1; done', "sh", root]).status !== 0;
  /** Whether the look after a turn came to its end, once it had a minute. */
  const looked = (): boolean => spawnSync("sh", ["-c", 'n=0; while [ -e "$1" ]; do n=$((n + 1)); [ "$n" -lt 600 ] || exit 1; sleep 0.1; done', "sh", join(copies, "rest")]).status === 0;
  /** The plugin's launcher, slow with the first look after a turn. */
  const slowAfter = (): void => {
    const at = join(root, "plugin/skills/office/scripts/ao");
    writeFileSync(at, `#!/bin/sh\ncase $* in *--rest) echo >> "${root}/after"; [ "$(wc -l < "${root}/after")" -gt 1 ] || sleep 2 ;; esac\nexec "${process.execPath}" "${builtAo()}" "$@"\n`);
  };

  it("ends for a larger one before all is looked for; the session's end cuts that off and leaves no process, and the session taken up again is told", () => {
    slowAfter();
    request();
    write(file, FIRST + LAST);
    expect(stopOf(LARGE)).toEqual(QUIET);
    expect([existsSync(join(copies, "rest")), existsSync(join(copies, "later"))]).toEqual([true, false]);
    expect(hook("start.sh", { hook_event_name: "SessionEnd", reason: "other" })).toEqual(QUIET);
    expect(runsStill()).toBe(false);
    expect([existsSync(join(copies, "rest")), existsSync(join(copies, "later"))]).toEqual([false, false]);
    // The look that begins at a request is waited for 3 seconds: on a busy machine the request after is told.
    const [first, ended] = [request("Now the hedges."), stopOf(LARGE)];
    expect(ended).toEqual(QUIET);
    const told = first.text === "" && looked() ? request("And the gate.") : first;
    expect(told.text.split("\n").slice(0, 2)).toEqual(['ao check on "Lettings.docx", as your last turn left it:', TABLE_GONE]);
    expect(stopOf(LARGE)).toEqual(QUIET);
    expect(readFileSync(join(root, "after"), "utf8")).toBe("\n\n");
    expect(runsStill()).toBe(false);
  }, SLOW);

  it("has the request after the next told where the look takes longer than a request waits, of the documents that nobody wrote meanwhile, and is waited for once", () => {
    const at = join(root, "plugin/skills/office/scripts/ao");
    const isLetGo = join(root, "go");
    writeFileSync(at, `#!/bin/sh\ncase $* in *--rest) until [ -e "${isLetGo}" ] || [ ! -e "$0" ]; do sleep 0.1; done ;; esac\nexec "${process.execPath}" "${builtAo()}" "$@"\n`);
    const [was, notice] = [readFileSync(file), join(work, "Notice.docx")];
    write(notice, FIRST + RENTS + LAST);
    request();
    for (const f of [file, notice]) write(f, FIRST + LAST);
    expect(stopOf(LARGE)).toEqual(QUIET);
    expect(hook("start.sh", { hook_event_name: "SessionEnd", reason: "other" })).toEqual(QUIET);
    const waits = ["Now the hedges.", "And the gate."].map((prompt) => {
      const start = performance.now();
      expect(request(prompt)).toEqual(QUIET);
      const took = performance.now() - start;
      if (prompt.startsWith("Now")) expect(stopOf(LARGE)).toEqual(QUIET);
      return took;
    });
    // It waits no longer than half of what it does for a look that had begun, and the second time not at all.
    expect(waits[0]).toBeLessThan(7000);
    expect(waits[1]).toBeLessThan((waits[0] ?? 0) - 1500);
    write(notice, FIRST + DOGS + LAST);
    writeFileSync(isLetGo, "");
    expect(looked()).toBe(true);
    expect(existsSync(join(copies, "look"))).toBe(false);
    expect(stopOf(LARGE)).toEqual(QUIET);
    const kept = join(copies, "hand/was", file);
    expect(request("Thanks.").text.split("\n").slice(0, 3)).toEqual(['ao check on "Lettings.docx", as your last turn left it:', TABLE_GONE, `The file as it was before that turn is ${kept}.`]);
    expect(readFileSync(kept).equals(was)).toBe(true);
    expect(stopOf(LARGE)).toEqual(QUIET);
    expect(request("Good.")).toEqual(QUIET);
  }, SLOW);

  it("ends for either one where words the person typed since are in other ones, which the next request is told once", () => {
    const [typed, anew] = [para("Please shut the lower gate before the sheep come down."), para("The lower gate is to be closed before the sheep arrive.")];
    for (const model of [LARGE, "claude-haiku-9"]) {
      request();
      write(file, FIRST + DOGS + RENTS + LAST);
      expect(stopOf(model)).toEqual(QUIET);
      write(file, FIRST + DOGS + typed + RENTS + LAST);
      const theirs = readFileSync(file);
      expect(request("Set the first line in bold.").text).toContain("is new");
      write(file, FIRST + DOGS + anew + RENTS + LAST);
      expect(stopOf(model)).toEqual(QUIET);
      const [head, line, at, ...more] = request("Thanks. And the hedges?").text.split("\n");
      expect([head, line, more]).toEqual([
        '"Lettings.docx": of what the person had typed there by hand, your last turn changed this:',
        '- the text: "Please shut the lower gate before the sheep come down." is now "The lower gate is to be closed before the sheep arrive.". Put their words back, unless they asked for other ones.',
        [],
      ]);
      expect(readFileSync(/^The file as they left it is (.*)\.$/u.exec(at ?? "")?.[1] ?? "").equals(theirs)).toBe(true);
      write(file, FIRST + DOGS + DOGS + anew + RENTS + LAST);
      expect(stopOf(model)).toEqual(QUIET);
      expect(request("Good.")).toEqual(QUIET);
      write(file, FIRST + RENTS + LAST);
    }
  }, SLOW);

  it("ends for a larger one, and is held for a small one, where another figure stands than the person's and than the one before", () => {
    const at = (rent: number): string => FIRST + RENTS.replace("240", String(rent)) + LAST;
    for (const [model, by, theirs, asked] of [[LARGE, 250, 265, 270], ["claude-haiku-9", 280, 295, 300]] as const) {
      request();
      write(file, at(by) + DOGS);
      expect(stopOf(model)).toEqual(QUIET);
      write(file, at(theirs) + DOGS);
      request("Dogs are not wanted. And the rent goes to another figure.");
      write(file, at(asked));
      const held = stopOf(model);
      if (model === LARGE) {
        expect(held).toEqual(QUIET);
        expect(request("Thanks.").text.split("\n").slice(0, 2)).toEqual([
          '"Lettings.docx": of what the person had typed there by hand, your last turn changed this:',
          expect.stringMatching(/^- .*"North", Rent: 265 is 270 now\. Put theirs back, unless they asked to change it\.$/u),
        ]);
        expect(stopOf(model)).toEqual(QUIET);
      } else expect(held.text).toMatch(/^"Lettings\.docx" against the file as the person left it:\n- .*"North", Rent: 295 is 300 now\. Put it back, unless this request asked to change it\./u);
    }
  }, SLOW);

  it("is not waited for where the person broke it off after it was held", () => {
    slowAfter();
    const rents = join(work, "Rents.docx");
    const sum = (total: string): string => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${cells("Plot", "Rent")}${cells("North", "240")}${cells("East", "310")}${cells("Total", total)}</w:tbl>`;
    write(rents, FIRST + sum("550"));
    request();
    write(file, FIRST + LAST);
    write(rents, FIRST + sum("590"));
    expect(stopOf(LARGE).exit).toBe(2);
    expect(existsSync(join(copies, "rest"))).toBe(true);
    const start = performance.now();
    expect(request("Leave that. Now the hedges.")).toEqual(QUIET);
    expect(performance.now() - start).toBeLessThan(4000);
    expect(existsSync(join(root, "after"))).toBe(false);
  }, SLOW);

  it("is held for a small one, and for any where a value is an error or a change of the person's went", () => {
    const book = join(work, "Kilns.xlsx");
    const write2 = (error: boolean): void => {
      const s = new XSheet("Kiln log");
      s.line(1, 1, [{ v: "Kiln" }, { v: "Loads" }, { v: "Days" }, { v: "A day" }]);
      s.line(2, 1, [{ v: "North" }, { v: 12 }, error ? null : { v: 3 }, { f: "B2/C2", v: error ? { error: "#DIV/0!" } : 4 }]);
      copyFileSync(bookFile("Kilns.xlsx", [s]), book);
    };
    write2(false);
    request();
    write(file, FIRST + LAST);
    expect(stopOf("claude-haiku-9").text.split("\n").slice(1, 2)).toEqual([TABLE_GONE]);
    expect(stopOf("claude-haiku-9", "Done.", true)).toEqual(QUIET);
    request("And the kilns.");
    write2(true);
    write(file, FIRST + LAST, "");
    const held = stopOf(LARGE);
    expect(held.exit).toBe(2);
    expect(held.text).toContain("D2: shows #DIV/0! in place of a value");
    expect(held.text).not.toContain(HEAD_GONE);
    expect(stopOf(LARGE, "Done.", true)).toEqual(QUIET);
    write(file, FIRST + RENTS + LAST, "");
    expect(request("Look at the table I put back.").text).toContain("was changed after your last turn");
    write(file, FIRST + DOGS + LAST, "");
    expect(stopOf(LARGE).text).toMatch(/^"Lettings\.docx" against the file as the person left it:\n- .*"North \| 240" is not there/u);
  }, SLOW);

  it("is held once more, a small one, for what is new in what it then wrote, and what it writes after that is told beside the next request", () => {
    const small = "claude-haiku-9";
    request();
    write(file, FIRST + LAST);
    expect(stopOf(small).text.split("\n").slice(1, 2)).toEqual([TABLE_GONE]);
    // The table is back, and the header went as that was done.
    write(file, FIRST + RENTS + LAST, "");
    const again = stopOf(small, "Done.", true);
    expect(again.exit).toBe(2);
    expect(again.text.split("\n").slice(0, 2)).toEqual(["Lettings.docx against the file as it was when this request came:", HEAD_GONE]);
    expect(again.text).not.toContain(TABLE_GONE);
    expect(again.text.split("\n").at(-1)).toBe(WHOLE);
    write(file, FIRST + RENTS + para("The orchard opens on Friday 5 May 2027.") + LAST);
    expect(stopOf(small, "Done.", true)).toEqual(QUIET);
    expect(request("Now the hedges.").text.split("\n").slice(0, 2)).toEqual(['ao check on "Lettings.docx", as your last turn left it:', expect.stringContaining("5 May 2027 is a Wednesday")]);
  }, SLOW);

  it("is not held once more, a small one, for what it was told of and left", () => {
    request();
    write(file, FIRST + LAST, "");
    const both = stopOf("claude-haiku-9");
    expect([TABLE_GONE, HEAD_GONE].filter((l) => !both.text.includes(l))).toEqual([]);
    write(file, FIRST + DOGS + LAST, "");
    expect(stopOf("claude-haiku-9", "Done.", true)).toEqual(QUIET);
    expect(request("Thanks.")).toEqual(QUIET);
  }, SLOW);

  it("ends for a larger one that was held, and has what is new in what it then wrote beside the next request", () => {
    request();
    write(file, FIRST + RENTS + para("The orchard opens on Friday 5 May 2027.") + LAST);
    expect(stopOf(LARGE).text).toContain("5 May 2027 is a Wednesday");
    write(file, FIRST + RENTS + para("The orchard opens on Wednesday 5 May 2027.") + LAST, "");
    expect(stopOf(LARGE, "Done.", true)).toEqual(QUIET);
    expect(request("Now the hedges.").text.split("\n").slice(0, 2)).toEqual(['ao check on "Lettings.docx", as your last turn left it:', HEAD_GONE]);
  }, SLOW);

  it("is held for any where a day is not its date's, but where the reply says so", () => {
    request();
    write(file, FIRST + RENTS + para("The orchard opens on Friday 5 May 2027.") + LAST);
    const held = stopOf(LARGE);
    expect(held.exit).toBe(2);
    expect(held.text).toContain('- the text: "Friday 5 May 2027", but 5 May 2027 is a Wednesday. ');
    request("Now the other day.");
    write(file, FIRST + RENTS + para("The orchard opens on Friday 12 May 2027.") + LAST);
    expect(stopOf(LARGE, "The orchard opens on 12 May now, as you wrote: that is a Wednesday, not a Friday.")).toEqual(QUIET);
  }, SLOW);

  it("ends for a small one too where a new note only carries no person's name, and says so beside the next request", () => {
    const book = join(work, "Kilns.xlsx");
    const save = (...notes: readonly (readonly [author: string, text: string])[]): void => {
      const s = new XSheet("Kiln log");
      s.line(1, 1, [{ v: "Kiln" }, { v: "Loads" }]);
      for (const [k, name] of ["North", "East"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + 5 * k }]);
      for (const [k, [author, text]] of notes.entries()) s.notes.push({ ref: `B${k + 2}`, author, text });
      copyFileSync(bookFile("Kilns.xlsx", [s]), book);
    };
    save();
    request();
    save(["openpyxl", "Counted by the wood"]);
    expect(stopOf("claude-haiku-9")).toEqual(QUIET);
    expect(request("Now the east kiln.").text.split("\n")).toEqual([
      'ao check on "Kilns.xlsx", as your last turn left it:',
      expect.stringMatching(/^- sheet "Kiln log", B2: 1 new note is signed "openpyxl", a name that a program fills in\. Sign it with your own name, /u),
      "Mend what is wrong as you work on this request, and tell the person what you mended or what stands open, not that a check found it. Leave what was meant.",
    ]);
    save(["Till", "Counted by the wood"], ["Till", "Counted by the ash"]);
    expect(stopOf("claude-haiku-9")).toEqual(QUIET);
    expect(request("Thanks.")).toEqual(QUIET);
  }, SLOW);
});

describe("a second markup of a draft", () => {
  const [BY, AWAY] = ['w:author="Owner" w:date="2027-03-02T09:00:00Z"', "The grower shall not, for two years from the end of the season, let any other orchard within ten miles of the mill."];
  const struck = (id: number, text: string): string => `<w:p><w:pPr><w:rPr><w:del w:id="${id + 20}" ${BY}/></w:rPr></w:pPr><w:del w:id="${id}" ${BY}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del></w:p>`;
  const HEDGES = "The grower cuts every hedge of the orchard twice in each season, at a time that the owner sets.";
  const LADDERS = "The owner keeps the ladders and lends them out on market days alone.";
  const draft = FIRST + para(HEDGES) + para(LADDERS) + para(AWAY) + LAST;
  const marked = (...parts: readonly string[]): string => FIRST + struck(1, HEDGES) + struck(2, LADDERS) + parts.join("") + LAST;
  const second = (): Ran => {
    write(file, draft);
    write(join(work, "Lettings, our markup.docx"), marked(struck(3, AWAY)));
    return request("Offer them one year there instead.");
  };
  const NEW = `<w:p><w:ins w:id="9" ${BY}><w:r><w:t>One year, and five miles.</w:t></w:r></w:ins></w:p>`;

  it("is told of a paragraph that the first one struck and that stands in it as text again", () => {
    expect(second()).toEqual(QUIET);
    write(join(work, "Lettings, our markup 2.docx"), marked(para(AWAY), NEW));
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 2)).toEqual([
      "Lettings, our markup 2.docx against Lettings.docx:",
      '- the text: "The grower shall not, for two years from…" stands here as text, and "Lettings, our markup.docx" strikes it. Strike it here too, unless the request takes that back.',
    ]);
  }, SLOW);

  it("is told nothing where it strikes what the first one struck, or most of that is gone from it", () => {
    second();
    write(join(work, "Lettings, our markup 2.docx"), marked(struck(3, AWAY), NEW));
    expect(stop()).toEqual(QUIET);
    write(join(work, "Lettings, our markup 3.docx"), FIRST + para(HEDGES) + para(LADDERS) + para(AWAY) + NEW + LAST);
    // The new paragraph's end is not put in with its words, and that is all there is to say.
    expect(stop().text.split("\n").filter((l) => l.startsWith("- "))).toEqual([expect.stringMatching(/^- the paragraph "One year, and five miles\.": its words are put in as a tracked change and its paragraph's end is not/u)]);
  }, SLOW);
});

describe("a file joined from the drafts of two people", () => {
  const RULES = ["The orchard is let by the season to one grower.", "The grower keeps the ditches clear.", "Bees may stand along the south hedge.", "The gate is locked at dusk.", "Dogs stay on the lead.", "Fires are lit in the ring by the pond.", "The rent is due on the first of June.", "Ladders are lent for a day."];
  const [MAY, JUNE] = [["", "", "Bees may stand along the north hedge.", "", "Dogs stay on the lead in the lane.", "Fires are lit nowhere."], ["The orchard is let by the year to one grower.", "", "", "", "", "", "", "Ladders are lent for a week."]];
  const draft = (...changes: readonly string[][]): string => RULES.map((t, i) => para(changes.map((c) => c[i] ?? "").find((c) => c !== "") ?? t)).join("");

  it("is held for a change that one of them made alone and that it lacks, unless the reply tells of it", () => {
    write(file, draft());
    write(join(work, "Lettings May.docx"), draft(MAY));
    write(join(work, "Lettings June.docx"), draft(JUNE));
    request("Join the two drafts.");
    write(join(work, "Lettings joined.docx"), draft(MAY.with(4, ""), JUNE));
    const held = stop();
    expect(held.exit).toBe(2);
    expect(held.text).toContain('- the text: "Lettings May.docx" changes "Dogs stay on the lead." to "Dogs stay on the lead in the lane.", which nobody else touched, and the old words stand here. Take the change over, or say in your reply why it is left out.');
    request("Join them once more.");
    write(join(work, "Lettings joined.docx"), draft(MAY.with(4, ""), JUNE, ["", "", "", "The gate is locked at nine."]));
    expect(stop('I left out "Dogs stay on the lead in the lane.", as the lane is not ours.').text).not.toContain("nobody else touched");
  }, SLOW);
});

describe("slides of another deck that lay there, put into one", () => {
  const [deck, other] = [(): string => join(work, "Orchard.pptx"), (): string => join(work, "Beehives.pptx")];
  const slide = (title: string, line: string, note = ""): Parameters<typeof smallDeck>[1][number] => ({
    ...{ layout: "Title Only", pieces: [titleOf(title), boxOf("Said", 3, line)] },
    ...(note === "" ? {} : { notes: [note] }),
  });
  const own = (note: string) => [
    slide("Trees we planted this winter", "Forty apples and nine pears stand in the north plot", note),
    slide("Who picks in September", "Six pickers come by the early ferry each morning"),
    slide("What the crop brought in", "Four crates out of five went to the market at the bridge"),
  ];
  const hives = [
    slide("The keeper of the hives", "Write to the keeper by the end of each month"),
    slide("Where the hives stand", "Eleven hives stand along the south hedge, out of the wind", "Walk them along the hedge first, and keep the dogs away."),
    slide("What the hives gave", "Ninety jars of honey came out of the summer", "The wet June cost us thirty jars."),
    slide("How to reach us", "The gate by the mill is open until dusk"),
  ];
  const put = (note: string, ...brought: ReturnType<typeof slide>[]): Ran => {
    rmSync(join(work, "Orchard with hives.pptx"), { force: true });
    writeFileSync(deck(), smallDeck("Orchard", own(note)));
    writeFileSync(other(), smallDeck("Beehives", hives));
    request("Put the two slides on the hives into our deck.");
    writeFileSync(join(work, "Orchard with hives.pptx"), smallDeck("Orchard", [...own(note), ...brought]));
    return stop();
  };
  const [stand, gave] = [slide("Where the hives stand", "Eleven hives stand along the south hedge, out of the wind"), slide("What the hives gave", "Ninety jars of honey came out of the summer")];

  it("are told of with the speaker notes that did not come along", () => {
    const held = put("Name the two who gave us trees.", stand, gave);
    expect(held.exit).toBe(2);
    expect(held.text).toContain(
      `- the slides from "Beehives.pptx": 2 slides' speaker notes ("Walk them along the hedge first, and keep the d…" on slide 4 "Where the hives stand", "The wet June cost us thirty jars." on slide 5 "What the hives gave") stand nowhere in this deck. Put each into the notes of its slide, or say in your reply that they were left out.`,
    );
  }, SLOW);

  it("are told of with nothing where the notes came along, or the deck has none of its own", () => {
    expect(put("Name the two who gave us trees.", { ...stand, notes: hives[1]?.notes ?? [] }, { ...gave, notes: ["The wet June cost us thirty jars."] }).text).not.toContain("speaker notes");
    expect(put("", stand, gave).text).not.toContain("speaker notes");
  }, SLOW);

  it("are told of with their pictures that changed places, and with none where each frame has its own", () => {
    const COLOURS = ["C55A11", "7FA3B5", "2E7D32"];
    const pictured = (left: number, right: number): Parameters<typeof smallDeck>[1][number] => ({
      layout: "Title Only",
      pieces: [titleOf("Two hives of the south hedge"), boxOf("Said", 5, "The old hive on the left, the new one on the right"), ...[left, right].map((media, k) => ({ kind: "picture" as const, name: k === 0 ? "Old hive" : "New hive", alt: "", box: box(1 + 4 * k, 2, 3, 2), media }))],
    });
    const images = COLOURS.map((c) => ({ w: 40, h: 40, bands: [c] }));
    const file = join(work, "Orchard with hives.pptx");
    writeFileSync(deck(), smallDeck("Orchard", own("")));
    writeFileSync(other(), smallDeck("Beehives", [...hives, pictured(0, 1)], images));
    const joined = (left: number, right: number): string => {
      rmSync(file, { force: true });
      request("Put the slide on the two hives into our deck.");
      writeFileSync(file, smallDeck("Orchard", [...own(""), pictured(left, right)], images));
      return stop().text;
    };
    expect(joined(0, 1)).not.toContain("pictures");
    expect(joined(1, 0)).toContain(
      `- slide 4 "Two hives of the south hedge": the pictures "Old hive" and "New hive" show another of the slide's pictures than in "Beehives.pptx", as the numbers their frames name them by (r:embed) mean another here. Put into each frame the number that its own picture was given in this deck.`,
    );
    // A picture that is not the slide's was chosen for it.
    expect(joined(0, 2)).not.toContain("another of the slide's pictures");
  }, SLOW);

  it("are told of with their pictures that changed places in a deck joined from two whole ones, whichever it came after", () => {
    const COLOURS = ["C55A11", "7FA3B5"];
    const pictured = (title: string, left: number, right: number): Parameters<typeof smallDeck>[1][number] => ({
      layout: "Title Only",
      pieces: [titleOf(title), boxOf("Said", 5, "The old one on the left, the new one on the right"), ...[left, right].map((media, k) => ({ kind: "picture" as const, name: k === 0 ? "Old" : "New", alt: "", box: box(1 + 4 * k, 2, 3, 2), media }))],
    });
    const images = COLOURS.map((c) => ({ w: 40, h: 40, bands: [c] }));
    const trees = (left: number, right: number): Parameters<typeof smallDeck>[1] => [...own(""), pictured("Two ladders by the mill wall", left, right)];
    const bees = (left: number, right: number): Parameters<typeof smallDeck>[1] => [...hives, pictured("Two hives of the south hedge", left, right)];
    const file = join(work, "Orchard and hives.pptx");
    writeFileSync(deck(), smallDeck("Orchard", trees(0, 1), images));
    writeFileSync(other(), smallDeck("Beehives", bees(0, 1), images));
    const joined = (...slides: Parameters<typeof smallDeck>[1]): string => {
      rmSync(file, { force: true });
      request("Make one deck of the two.");
      writeFileSync(file, smallDeck("Orchard", slides, images));
      return stop().text;
    };
    const line = (n: number, title: string, from: string): string => `- slide ${n} "${title}": the pictures "Old" and "New" show another of the slide's pictures than in "${from}"`;
    const [ladders, two] = [trees(0, 1).length, bees(0, 1).length];
    expect(joined(...trees(0, 1), ...bees(0, 1))).not.toContain("another of the slide's pictures");
    const second = joined(...trees(0, 1), ...bees(1, 0));
    expect(second).toContain(line(ladders + two, "Two hives of the south hedge", "Beehives.pptx"));
    expect(second).not.toContain('"Two ladders by the mill wall": the pictures');
    const first = joined(...trees(1, 0), ...bees(0, 1));
    expect(first).toContain(line(ladders, "Two ladders by the mill wall", "Orchard.pptx"));
    expect(first).not.toContain('"Two hives of the south hedge": the pictures');
  }, SLOW);
});

describe("what the person changes while a turn is at work", () => {
  const second = (name: string): string => join(work, name);
  const RISEN = RENTS.replace("240", "265");
  /** Sets the time a file was written, `s` seconds ago. */
  const at = (path: string, s: number, now = Date.now()): void => utimesSync(path, now / 1000 - s, now / 1000 - s);
  /** A session's record of a command that ran for ten seconds, from `s` seconds ago. */
  const aCommand = (id: string, s: number, input: object, now = Date.now()): object[] => {
    const time = (ago: number): string => new Date(now - ago * 1000).toISOString();
    return [
      { type: "assistant", timestamp: time(s), message: { model: "claude-orchard-9", content: [{ type: "tool_use", id, name: "Bash", input }] } },
      { type: "user", timestamp: time(s - 10), message: { content: [{ type: "tool_result", tool_use_id: id, content: "" }] } },
    ];
  };
  /** The turn's end, with a command that ran from 40 to 30 seconds ago. */
  const stopAfter = (command: object = { command: "python3 build.py" }, now = Date.now(), before: readonly object[] = []): Ran => {
    const record = join(root, "record.jsonl");
    const lines = [...before, ...aCommand("one", 40, command, now)];
    writeFileSync(record, lines.map((l) => `${JSON.stringify(l)}\n`).join(""));
    return hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, last_assistant_message: "Done.", transcript_path: record });
  };

  it("holds the turn where a second file of its own was made from the document as it was, and lacks that", () => {
    request();
    write(second("Lettings for June.docx"), FIRST + DOGS + RENTS + LAST);
    at(second("Lettings for June.docx"), 32);
    write(second("Lettings (as it was).docx"), FIRST + RENTS + LAST);
    at(second("Lettings (as it was).docx"), 38);
    write(file, FIRST + RISEN + LAST);
    at(file, 10);
    const held = stopAfter();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 3)).toEqual([
      '"Lettings.docx" was changed while you worked, by the person or a program of theirs, and "Lettings for June.docx", which holds what it said before, has not that:',
      expect.stringMatching(/^- .*"North", Rent: 240 is now 265$/u),
      "Put it in there too, or say in your reply that it is not in it.",
    ]);
    expect(held.text).not.toContain("as it was).docx");
  }, SLOW);

  it("holds the turn where a print made by a command lacks what somebody wrote into the document while that ran", () => {
    const [grower, gate, dogs] = ["The orchard is let by the season to one grower, who keeps the ditches clear and the hedges cut.", "The gate is locked at dusk, and the key hangs in the porch of the mill.", "The rent falls due on the first of June and may be paid in two parts."];
    const late = gate.replace("porch of the mill", "porch of the old mill house");
    write(file, para(grower) + para(gate) + para(dogs));
    request();
    write(file, para(grower.replace("ditches", "drains")) + para(late) + para(dogs));
    at(file, 33);
    const print = second("Lettings.pdf");
    const printed = (texts: readonly string[]): void => {
      writeFileSync(print, pagesOf(texts));
      at(print, 32);
    };
    printed([grower.replace("ditches", "drains"), gate, dogs]);
    const held = stopAfter({ command: "soffice --headless --convert-to pdf Lettings.docx" });
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 3)).toEqual([
      '"Lettings.pdf" lacks what "Lettings.docx" says now, and holds what it said before:',
      expect.stringMatching(/^- the text: in "The gate is locked at dusk, and the key…" .* is now "mill house"$/u),
      'Make it anew from "Lettings.docx" as it is now, or say in your reply that it is not in it.',
    ]);
    expect(held.text).not.toContain("drains");
    request("Print it again.");
    printed([grower.replace("ditches", "drains"), late, dogs]);
    expect(stopAfter()).toEqual(QUIET);
  }, SLOW);

  it("holds it where a print of a workbook lacks a figure typed meanwhile, and is silent of a column too narrow for the new words", () => {
    const [book, print] = [second("Rents.xlsx"), second("Rents.pdf")];
    const rows = [["North orchard", "Ibb and Thrupwick", "1,250"], ["Mill field", "Osgar Vennick", "980"], ["Pond strip", "Isolde Brannoth", "415"], ["Long shed", "Hesper Quennock", "2,300"], ["Mill field", "Osgar Vennick", "980"]];
    const wrote = (of: readonly (readonly string[])[], when: number): void => {
      const s = new XSheet("Rents");
      for (const [k, r] of [["Plot", "Tenant", "Rent"], ...of].entries()) s.line(k + 1, 1, r.map((v) => ({ v })));
      copyFileSync(bookFile("Rents.xlsx", [s]), book);
      at(book, when);
    };
    const printed = (of: readonly (readonly string[])[]): void => {
      writeFileSync(print, pagesOf([["Plot Tenant Rent", ...of.map((r) => r.join(" "))].join(" ")]));
      at(print, 32);
    };
    const typed = (row: number, col: number, words: string): string[][] => rows.map((r, i) => r.map((c, j) => (i === row && j === col ? words : c)));
    wrote(rows, 1);
    request("Print the rents.");
    wrote(typed(2, 2, "1,045"), 33);
    printed(rows);
    const held = stopAfter({ command: "soffice --headless --convert-to pdf Rents.xlsx" });
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 2)).toEqual(['"Rents.pdf" lacks what "Rents.xlsx" says now, and holds what it said before:', expect.stringContaining("1,045")]);
    request("Print them again.");
    wrote(typed(1, 0, "Heronsgate meadow"), 33);
    printed(typed(1, 0, "Heronsgate mead"));
    expect(stopAfter({ command: "soffice --headless --convert-to pdf Rents.xlsx" })).toEqual(QUIET);
  }, SLOW);

  it("holds it where a shorter version was written in the words that the document had before", () => {
    const [grower, gate, rent] = [FIRST, LAST, para("The rent falls due on the first of June and may be paid in two parts.")];
    write(file, grower + gate + rent);
    request();
    write(file, grower + LAST.replace("at dusk", "at dusk from May to August") + rent);
    at(file, 41.5);
    write(second("For helpers.docx"), para("For helpers: what to know at the gate, by the pond and in the long shed, on any day.") + gate + para("Ladders are kept in the long shed and are lent for a day to whoever signs for one."));
    at(second("For helpers.docx"), 32);
    const held = stopAfter();
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 2)).toEqual([
      '"Lettings.docx" was changed while you worked, by the person or a program of theirs, and "For helpers.docx", which holds what it said before, has not that:',
      expect.stringContaining("from May to August"),
    ]);
  }, SLOW);

  /** What a command of the turn did, between its two hooks. */
  const ran = (did: () => void): void => {
    hook("during.sh", { hook_event_name: "PreToolUse", tool_name: "Bash", tool_input: {} }, {}, ["before"]);
    did();
    hook("during.sh", { hook_event_name: "PostToolUse", tool_name: "Bash", tool_response: { stdout: "x".repeat(200_000) } }, {}, ["after"]);
  };

  it("holds the turn where a copy made before was put over the document, and what the person typed meanwhile is gone", () => {
    request();
    const [kept, dogs] = [join(root, "t/copy.docx"), FIRST + DOGS + RENTS];
    ran(() => write(kept, dogs + LAST));
    write(file, FIRST + RISEN + LAST);
    const now = Date.now();
    at(file, 29.9, now);
    ran(() => copyFileSync(kept, file));
    at(file, 31);
    const held = stopAfter(undefined, now);
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 3)).toEqual([
      '"Lettings.docx" against the file as the person left it while you worked:',
      expect.stringMatching(/the person changed this while you worked, and the file has it no more: .*"North", Rent.*265/u),
      `The file as they left it is ${join(copies, "typed/1/b", file)}.`,
    ]);
    // What they typed is there again.
    request("And now?");
    ran(() => write(file, dogs.replace("240", "265") + LAST));
    at(file, 31);
    expect(stopAfter()).toEqual(QUIET);
  }, SLOW);

  it("holds the turn where the work wrote a document of its own once more, and what the person had typed into it is gone", () => {
    request("And one for the helpers, a second file.");
    const helpers = second("For helpers.docx");
    ran(() => write(helpers, FIRST + RENTS + LAST));
    write(helpers, FIRST + RISEN + LAST);
    const now = Date.now();
    at(helpers, 29.9, now);
    ran(() => write(helpers, FIRST + DOGS + RENTS + LAST));
    at(helpers, 31);
    const held = stopAfter(undefined, now);
    expect(held.exit).toBe(2);
    expect(held.text.split("\n").slice(0, 2)).toEqual([
      '"For helpers.docx" against the file as the person left it while you worked:',
      expect.stringMatching(/the person changed this while you worked, and the file has it no more: .*"North", Rent.*265/u),
    ]);
  }, SLOW);

  it("tells the next request what the person typed into a document that the turn had made, before its last command or after it", () => {
    for (const [name, last] of [["For helpers.docx", (): void => ran(() => {})], ["For the gate.docx", (): void => {}]] as const) {
      request("And one more, a file of its own.");
      const made = second(name);
      ran(() => write(made, FIRST + RENTS + LAST));
      write(made, FIRST + RISEN + LAST);
      at(made, 10);
      last();
      expect(stopAfter()).toEqual(QUIET);
      expect(request("Which one do I pin up?").text.split("\n")).toEqual([
        `"${name}" was changed while you worked on the last request, by the person or a program of theirs. Against the file as you had made it:`,
        expect.stringMatching(/^- .*"North", Rent: 240 is now 265$/u),
      ]);
      expect(stopAfter()).toEqual(QUIET);
    }
  }, SLOW);

  it("tells it too where they typed it a moment after a command came to its end or before the next began", () => {
    for (const [k, seconds] of [29.4, 40.3].entries()) {
      const name = `For the ${["pond", "shed"][k] ?? ""}.docx`;
      request("And one more, a file of its own.");
      const made = second(name);
      ran(() => write(made, FIRST + RENTS + LAST));
      write(made, FIRST + RISEN + LAST);
      const now = Date.now();
      at(made, seconds, now);
      ran(() => {});
      expect(stopAfter(undefined, now)).toEqual(QUIET);
      expect(request("Which one do I pin up?").text.split("\n")[0]).toBe(`"${name}" was changed while you worked on the last request, by the person or a program of theirs. Against the file as you had made it:`);
    }
  }, SLOW);

  it("tells it too where they typed it while ao looked at the document in the command that made it, unless something ran beside that", () => {
    const typed = join(root, "t/typed.docx");
    // LibreOffice, which ao starts to draw the document, stands in for the time that takes.
    const soffice = join(root, "t/soffice");
    writeFileSync(soffice, `#!/bin/sh\ncp -p "${typed}" "$TYPED_OVER"\nexit 1\n`);
    chmodSync(soffice, 0o755);
    for (const [verb, command, told] of [["check", "python3 build.py", true], ["look", "python3 build.py", true], ["check", "python3 watch.py & python3 build.py", false]] as const) {
      const name = `For the ${verb}${told ? "" : " beside"}.docx`;
      request("And one more, a file of its own.");
      const made = second(name);
      write(typed, FIRST + RISEN + LAST);
      const now = Date.now();
      at(typed, 35, now);
      ran(() => {
        write(made, FIRST + RENTS + LAST);
        at(made, 38, now);
        spawnSync(process.execPath, [builtAo(), verb, made], { env: { ...envOf(), SOFFICE: soffice, TYPED_OVER: made, CLAUDE_CODE_SESSION_ID: "orchard" }, cwd: work });
      });
      expect(stopAfter({ command }, now)).toEqual(QUIET);
      expect(request("Which one do I pin up?").text.split("\n").slice(0, 2)).toEqual(
        told
          ? [`"${name}" was changed while you worked on the last request, by the person or a program of theirs. Against the file as you had made it:`, expect.stringMatching(/^- .*"North", Rent: 240 is now 265$/u)]
          : [""],
      );
    }
  }, SLOW);

  it("is told in the turn itself where that is held for something else and goes on, and the next request no more", () => {
    request();
    ran(() => write(file, FIRST + DOGS + RENTS + LAST, ""));
    write(file, FIRST + DOGS + RISEN + LAST, "");
    at(file, 25);
    ran(() => write(file, FIRST + DOGS + DOGS + RISEN + LAST, ""));
    at(file, 31);
    const record = join(root, "record.jsonl");
    writeFileSync(record, aCommand("one", 40, { command: "python3 build.py" }).map((l) => `${JSON.stringify(l)}\n`).join("").replace("claude-orchard-9", "claude-haiku-9"));
    const held = hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, last_assistant_message: "Done.", transcript_path: record });
    expect(held.exit).toBe(2);
    expect(held.text).toContain(HEAD_GONE);
    expect(held.text).not.toContain("on the last request");
    const lines = held.text.split("\n");
    const from = lines.indexOf('"Lettings.docx" was changed while you worked, by the person or a program of theirs:');
    expect(lines.slice(from + 1, from + 4)).toEqual([
      expect.stringMatching(/^- .*"North", Rent: 240 is now 265$/u),
      "Keep that: change the file as it stands now, and write no earlier version over it.",
      "Mend what is wrong, and leave what was meant or what the person changed: you decide.",
    ]);
    write(file, FIRST + DOGS + DOGS + RISEN + LAST);
    expect(stop("Done.", true)).toEqual(QUIET);
    expect(request("And now?")).toEqual(QUIET);
  }, SLOW);

  it("is silent of what a command wrote at the start of a turn with a long record", () => {
    request();
    write(file, FIRST + RISEN + LAST);
    at(file, 95);
    write(second("Lettings for June.docx"), FIRST + DOGS + RENTS + LAST);
    at(second("Lettings for June.docx"), 35);
    const seen = { type: "user", message: { content: [{ type: "text", text: "A picture. ".repeat(1_000_000) }] } };
    expect(stopAfter(undefined, undefined, [seen]).text).toContain("was changed while you worked");
    request("And now?");
    write(file, FIRST + RENTS + LAST);
    at(file, 95);
    write(second("Lettings for July.docx"), FIRST + DOGS + RISEN + LAST);
    at(second("Lettings for July.docx"), 35);
    expect(stopAfter(undefined, undefined, [...aCommand("first", 100, { command: "python3 build.py" }), seen])).toEqual(QUIET);
  }, SLOW);

  it("is silent of what the person typed twice meanwhile, and tells the next request where it stands", () => {
    request();
    ran(() => write(file, FIRST + DOGS + RENTS + LAST));
    write(file, FIRST + DOGS + RISEN + LAST);
    at(file, 25);
    ran(() => write(file, FIRST + RISEN + LAST));
    write(file, FIRST + RISEN.replace("265", "270") + LAST);
    at(file, 20);
    ran(() => write(file, FIRST + RISEN.replace("265", "270") + LAST + DOGS));
    at(file, 31);
    expect(stopAfter()).toEqual(QUIET);
    const next = request("And now?").text.split("\n");
    expect(next.filter((l) => l.startsWith("-"))).toEqual([expect.stringContaining("265 is now 270")]);
    expect(next).toContain('"Lettings.docx" was changed while you worked on the last request, by the person or a program of theirs:');
  }, SLOW);

  it("tells the next request of it where nothing was made from the document, and is silent where a command may have written it", () => {
    request();
    write(file, FIRST + RISEN + LAST);
    at(file, 10);
    write(second("Lettings for June.docx"), FIRST + DOGS + RISEN + LAST);
    at(second("Lettings for June.docx"), 32);
    expect(stopAfter()).toEqual(QUIET);
    expect(request("And the gate.").text.split("\n")).toEqual([
      '"Lettings.docx" was changed while you worked on the last request, by the person or a program of theirs. Against the file as that request found it:',
      expect.stringMatching(/^- .*"North", Rent: 240 is now 265$/u),
    ]);
    const rents = (n: number): string => FIRST + RENTS.replace("240", String(n)) + LAST;
    for (const [k, [seconds, command]] of ([[35, {}], [10, { command: "python3 watch.py &" }], [10, { command: "python3 watch.py", run_in_background: true }]] as const).entries()) {
      write(file, rents(300 + k));
      at(file, seconds);
      write(second("Lettings for June.docx"), rents(k === 0 ? 265 : 299 + k) + DOGS);
      at(second("Lettings for June.docx"), 32);
      expect(stopAfter({ command: "python3 build.py", ...command })).toEqual(QUIET);
      expect(request("And the gate.")).toEqual(QUIET);
    }
  }, SLOW);
});

describe("the copies a request's hook keeps", () => {
  const kept = (path: string): boolean => existsSync(join(copies, "was", path));

  it("are of the folder's documents and those named elsewhere, not of a tool's folder, nor one over 50 MB", () => {
    const [far, tool, large] = [join(root, "home/Spring rents.docx"), join(work, "node_modules/x/Sample.docx"), join(work, "Scans.pdf")];
    mkdirSync(join(work, "node_modules/x"), { recursive: true });
    mkdirSync(join(work, "2031/may"), { recursive: true });
    const deep = join(work, "2031/may/Plots.docx");
    for (const path of [far, tool, deep]) write(path, DOGS);
    writeFileSync(large, "%PDF-1.7\n");
    truncateSync(large, 51 * 1024 * 1024);
    expect(request('Take the rents from "~/Spring rents.docx" and /nowhere/else.xlsx.')).toEqual(QUIET);
    expect([file, deep, far, tool, large].map(kept)).toEqual([true, true, true, false, false]);
    expect(readFileSync(join(copies, "left"), "utf8")).toBe(`${large}\n`);
  });

  it("are none where the setting turns them off", () => {
    expect(request("Tidy the lettings.", { AO_COPIES: "no" })).toEqual(QUIET);
    expect(existsSync(join(root, "data"))).toBe(false);
    write(file, FIRST + LAST);
    expect(stop()).toEqual(QUIET);
  });

  it("go at another session's request where their own session crashed, or ended over three days ago, and stay where it runs or may be taken up again", () => {
    request();
    const other = (id: string): Ran => hook("start.sh", { hook_event_name: "UserPromptSubmit", session_id: id, prompt: "Good morning." });
    other("mill");
    expect(kept(file)).toBe(true);
    const gone = spawnSync("sh", ["-c", "echo $$"], { encoding: "utf8" }).stdout.trim();
    const left = (): boolean => {
      writeFileSync(join(copies, "pid"), `${gone}\n`);
      other("mill");
      return kept(file);
    };
    expect([left(), existsSync(join(root, "data/copies/mill"))]).toEqual([false, true]);
    request();
    expect(stop()).toEqual(QUIET);
    expect(left()).toBe(true);
    const days = Date.now() / 1000 - 4 * 86_400;
    utimesSync(join(copies, "ended"), days, days);
    expect(left()).toBe(false);
  });

  it("are made anew where a hook was cut off before it had them all", () => {
    request();
    writeFileSync(join(copies, "was", file), "half");
    writeFileSync(join(copies, "busy"), "");
    expect(stop()).toEqual(QUIET);
    request();
    expect(readFileSync(join(copies, "was", file)).equals(readFileSync(file))).toBe(true);
  });
});

it("the pages ao look drew beside a document go as the turn ends, but where the reply names them or they were there", async () => {
  const [pdf, env] = [join(work, "Rents.pdf"), { ...envOf(), CLAUDE_CODE_SESSION_ID: "orchard" }];
  const pages = `${pdf}.pages`;
  writeFileSync(pdf, formOf([{ name: "Plot", value: "North", drawn: "North" }]));
  const turn = async (reply: string): Promise<boolean> => {
    request();
    expect((await runAo(["look", pdf], env)).exit).toBe(0);
    expect(existsSync(pages)).toBe(true);
    expect(stop(reply)).toEqual(QUIET);
    return existsSync(pages);
  };
  expect(await turn("Done.")).toBe(false);
  expect(await turn("The page is drawn in Rents.pdf.pages/.")).toBe(true);
  expect(await turn("Done.")).toBe(true);
}, SLOW);

it("the pages ao look drew go from a folder the shell stands in too, which stays until it is out of it or the session ends", async () => {
  const [pdf, env] = [join(work, "Rents.pdf"), { ...envOf(), CLAUDE_CODE_SESSION_ID: "orchard" }];
  const pages = `${pdf}.pages`;
  writeFileSync(pdf, formOf([{ name: "Plot", value: "North", drawn: "North" }]));
  const ends = (cwd: string): Ran => hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, cwd, last_assistant_message: "Done." });
  const drawn = async (): Promise<void> => {
    request();
    expect((await runAo(["look", pdf], env)).exit).toBe(0);
    expect(readdirSync(pages)).not.toEqual([]);
    expect(ends(pages)).toEqual(QUIET);
    expect(readdirSync(pages)).toEqual([]);
  };
  await drawn();
  request();
  expect(ends(work)).toEqual(QUIET);
  expect(existsSync(pages)).toBe(false);
  await drawn();
  hook("start.sh", { hook_event_name: "SessionEnd", reason: "other", cwd: pages });
  expect(existsSync(pages)).toBe(false);
}, SLOW);
