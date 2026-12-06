// A deck through ao's command line, on the deck cases' own files: open lays the deck out as deck.md, theme.md and a
// file a slide; a save writes what the agent changed in those files and names what it could not; a second open of a
// copy reads back what was written.
import { readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { folderDiff } from "./deck/diff-deck.ts";
import { folderNow, readBase } from "./deck/folder.ts";
import { pathsOf } from "@agentic-office/host/state";
import { copied, removeCopies } from "./testing/files.ts";
import { TASKS } from "./testing/tasks.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const deck = (task: string, local = "authored.pptx"): string =>
  copied(join(TASKS, task, local), "Deck.pptx");
const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, NO_RENDERER);

/** The path of slide n's file in the deck's folder. */
function slidePath(file: string, n: number): string {
  const dir = join(`${file}.ao`, "slides");
  const name = readdirSync(dir).find((x) => x.startsWith(`${String(n).padStart(2, "0")}-`));
  if (name === undefined) throw new Error(`no file for slide ${n}`);
  return join(dir, name);
}
const slide = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");
function edit(path: string, from: string | RegExp, to: string): void {
  const text = readFileSync(path, "utf8");
  const next = text.replace(from, to);
  if (next === text) throw new Error(`${String(from)} is not in ${path}`);
  writeFileSync(path, next);
}
/** A copy of the file opened afresh: its slide n's file, which reads the file anew. */
async function reread(file: string, n: number): Promise<string> {
  const copy = copied(file, "Copy.pptx");
  await ao("open", copy);
  return slide(copy, n);
}

describe("open and the round trip", () => {
  it.each([
    ["q-deck-add-from-data", "authored.pptx"],
    ["q2-deck-defence-feedback", "authored.pptx"],
    ["q2-deck-accessible-publish", "public.pptx"],
  ])(
    "lays %s out, reads its own layout back as no change, and a save writes no byte",
    async (task, local) => {
      const file = deck(task, local);
      const before = readFileSync(file);
      const open = await ao("open", file);
      const p = pathsOf(file);
      const base = readBase(p);
      if (base === null) throw new Error("no base");
      const diff = folderDiff(base, folderNow(p));
      const save = await ao("save", file);
      expect({
        open: open.exit,
        printed: open.text.startsWith(`${p.folder}/ holds the deck as text`),
        files: ["README.md", "deck.md", "theme.md"].every((f) => readdirSync(p.folder).includes(f)),
        slides: readdirSync(join(p.folder, "slides")).length,
        changes: diff.changes.map((c) => c.what),
        problems: diff.problems.map((x) => x.why),
        save: save.text.split("\n")[0],
        same: Buffer.compare(before, readFileSync(file)),
      }).toEqual({
        open: 0,
        printed: true,
        files: true,
        slides: base.slides.length,
        changes: [],
        problems: [],
        save: `Nothing to save: no file of ${p.folder}/ differs from Deck.pptx.`,
        same: 0,
      });
    },
  );
});

describe("a save writes the folder's lines", () => {
  it("writes changed words, a new bullet, a deleted bullet and a new level, and reads them back", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 2), "(slide 9)", "(slide 10)");
    edit(slidePath(file, 8), /(\n {2}\{[a-z0-9]+\} • [^\n]*)/u, "$1\n  • A bullet the agent added");
    edit(slidePath(file, 13), /\n {4}\{[a-z0-9]+\} ◦ [^\n]*/u, "");
    edit(slidePath(file, 14), /\n {2}(\{[a-z0-9]+\}) • ([^\n]*)$/mu, "\n    $1 • $2");
    const save = await ao("save", file);
    const [s2, s8, s13, s14] = [
      await reread(file, 2),
      await reread(file, 8),
      await reread(file, 13),
      await reread(file, 14),
    ];
    expect({
      exit: save.exit,
      s2: s2.includes("(slide 10)") && !s2.includes("(slide 9)"),
      s8: s8.includes("• A bullet the agent added"),
      s13: (s13.match(/◦/gu) ?? []).length,
      s14: /\n {4}\{[a-z0-9]+\} \S+ /u.test(s14),
    }).toEqual({ exit: 0, s2: true, s8: true, s13: 2, s14: true });
  });

  it("moves and sizes a piece by its box's numbers", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 4), /(title · x )0\.92 y 0\.40 w 11\.50/u, "$11.00 y 0.40 w 10.00");
    const save = await ao("save", file);
    expect({
      exit: save.exit,
      box: /title · x 1\.00 y 0\.40 w 10\.00/u.test(await reread(file, 4)),
    }).toEqual({ exit: 0, box: true });
  });

  it("writes a table's cell and a new row, and a chart's value", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 5), "Support contract", "Support and repairs");
    edit(
      slidePath(file, 5),
      /(\n {2}\| \{[a-z0-9]+\} Planner overtime[^\n]*)/u,
      "$1\n  | Travel | £1,000 | Mileage |",
    );
    edit(slidePath(file, 6), /series "New jobs": 3120/u, 'series "New jobs": 3125');
    const save = await ao("save", file);
    const [s5, s6] = [await reread(file, 5), await reread(file, 6)];
    expect({
      exit: save.exit,
      cell: s5.includes("Support and repairs"),
      row: /\| \{[a-z0-9]+\} Travel \| \{[a-z0-9]+\} £1,000 \| \{[a-z0-9]+\} Mileage \|/u.test(s5),
      chart: /series "New jobs": 3,?125 /u.test(s6),
    }).toEqual({ exit: 0, cell: true, row: true, chart: true });
  });

  it("writes alt text and the file's title", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 10), /alt: [^\n]*/u, "alt: A worker reads a tablet");
    edit(join(`${file}.ao`, "deck.md"), /^title: .*$/mu, "title: The board's update");
    const save = await ao("save", file);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    expect({
      exit: save.exit,
      alt: slide(copy, 10).includes("alt: A worker reads a tablet"),
      title: readFileSync(join(`${copy}.ao`, "deck.md"), "utf8").includes(
        "title: The board's update",
      ),
    }).toEqual({ exit: 0, alt: true, title: true });
  });
});

describe("slides as files", () => {
  it("adds a slide from a new file where its name sorts, deletes one whose file is gone, and moves a renamed one", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    // A title's words follow its line, or sit on the line under it when its paragraph has an anchor of its own.
    const titleOf = (n: number, f = file): string => {
      const m = /^\{[a-z0-9]+\} title · (?:[^\n]*?: (.+)|[^\n]*\n {2}\{[a-z0-9]+\} (.+))$/mu.exec(
        slide(f, n),
      );
      return m?.[1] ?? m?.[2] ?? "";
    };
    const [t12, t13, t14] = [titleOf(12), titleOf(13), titleOf(14)];
    writeFileSync(
      join(`${file}.ao`, "slides/08a.md"),
      '# slide · layout "Title and Content"\ntitle: A new slide\ncontent:\n  First point\n    A sub-point\nnotes:\n  What the speaker says.\n',
    );
    rmSync(slidePath(file, 13));
    renameSync(slidePath(file, 14), join(`${file}.ao`, "slides/02a.md"));
    const save = await ao("save", file);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    const titles = readdirSync(join(`${copy}.ao`, "slides")).map((_, i) => titleOf(i + 1, copy));
    expect({
      exit: save.exit,
      count: titles.length,
      third: titles[2],
      tenth: titles[9],
      new: slide(copy, 10).includes("A sub-point"),
      gone: titles.includes(t13),
      twelve: titles.includes(t12),
    }).toEqual({
      exit: 0,
      count: 14,
      third: t14,
      tenth: "A new slide",
      new: true,
      gone: false,
      twelve: true,
    });
  });

  it("composes a block of pieces on a new slide", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    writeFileSync(
      join(`${file}.ao`, "slides/14a.md"),
      '# slide · layout "Title Only"\ntitle: Three steps\npieces · timeline\n  - heading: First\n    text: Choose\n  - heading: Second\n    text: Sign\n  - heading: Third\n    text: Start\n',
    );
    const save = await ao("save", file);
    const s15 = await reread(file, 15);
    expect({
      exit: save.exit,
      steps: ["First", "Second", "Third", "Choose", "Sign", "Start"].every((w) => s15.includes(w)),
    }).toEqual({ exit: 0, steps: true });
  });

  it("names a line it cannot write with its reason, keeps it as written, and writes the rest", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 2), "(slide 9)", "(slide 10)");
    writeFileSync(
      join(`${file}.ao`, "slides/03a.md"),
      '# slide · layout "No such layout"\ntitle: A slide\n',
    );
    const save = await ao("save", file);
    expect({
      exit: save.exit,
      named: save.text.includes(
        'slides/03a.md line 1: not written: no layout is named "No such layout"',
      ),
      kept: readdirSync(join(`${file}.ao`, "slides")).includes("03a.md"),
      written: (await reread(file, 2)).includes("(slide 10)"),
    }).toEqual({ exit: 1, named: true, kept: true, written: true });
  });

  it("copies a slide whose file is copied, with the words changed on the copy, and keeps the original", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    const text = slide(file, 5).replace("Support contract", "Support for the new system");
    writeFileSync(join(`${file}.ao`, "slides/05a.md"), text);
    const save = await ao("save", file);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    expect({
      exit: save.exit,
      slides: readdirSync(join(`${copy}.ao`, "slides")).length,
      original: slide(copy, 5).includes("Support contract"),
      copied:
        slide(copy, 6).includes("Support for the new system") && slide(copy, 6).includes("| {"),
    }).toEqual({ exit: 0, slides: 15, original: true, copied: true });
  });

  it("reads a new slide's list and notes written at the left edge as its placeholder's and its notes", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    writeFileSync(
      join(`${file}.ao`, "slides/14a.md"),
      '# slide · layout "Title and Content"\ntitle: Next steps\ncontent:\n- First step: agree it\n- Second step\nnotes:\nWhat the speaker says: in one line.\n',
    );
    const save = await ao("save", file);
    const s15 = await reread(file, 15);
    expect({
      exit: save.exit,
      bullets: s15.includes("First step: agree it") && s15.includes("Second step"),
      notes: /notes \{[a-z0-9]+\}:\n {2}\{[a-z0-9]+\} What the speaker says: in one line\./u.test(
        s15,
      ),
    }).toEqual({ exit: 0, bullets: true, notes: true });
  });

  it("makes a new deck from the starter, laid out to write slides into", async () => {
    const file = join(dirname(deck("q-deck-add-from-data")), "New.pptx");
    const made = await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      '# slide · layout "Title and Content"\ntitle: A first point\ncontent:\n  One thing\n',
    );
    const save = await ao("save", file);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    expect({
      made: made.exit,
      slides: readdirSync(join(`${copy}.ao`, "slides")).length,
      words: slide(copy, 2).includes("One thing"),
      save: save.exit,
    }).toEqual({ made: 0, slides: 2, words: true, save: 0 });
  });

  it("undo puts the deck back as it was before the last save", async () => {
    const file = deck("q-deck-add-from-data");
    const before = readFileSync(file);
    await ao("open", file);
    edit(slidePath(file, 2), "(slide 9)", "(slide 10)");
    await ao("save", file);
    const undo = await ao("undo", file);
    expect({
      exit: undo.exit,
      same: Buffer.compare(before, readFileSync(file)),
      folder: slide(file, 2).includes("(slide 9)"),
    }).toEqual({ exit: 0, same: 0, folder: true });
  });
});

describe("a slide's look and order", () => {
  it("reads a slide's pieces in the order of their lines", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    const path = slidePath(file, 4);
    const lines = readFileSync(path, "utf8").split("\n");
    const box = lines.findIndex((l) => /^\{[a-z0-9]+\} text box /u.test(l));
    const group = lines.findIndex((l) => /^\{[a-z0-9]+\} group /u.test(l));
    const [moved] = lines.splice(box, 1);
    lines.splice(group, 0, moved ?? "");
    writeFileSync(path, lines.join("\n"));
    const save = await ao("save", file);
    const after = (await reread(file, 4)).split("\n");
    const at = (re: RegExp): number => after.findIndex((l) => re.test(l));
    expect({
      exit: save.exit,
      first: at(/^\{[a-z0-9]+\} text box /u) < at(/^\{[a-z0-9]+\} group /u),
    }).toEqual({
      exit: 0,
      first: true,
    });
  });

  it("puts a piece back to its look when its departure's ⚑ line is deleted", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    const path = slidePath(file, 12);
    const marks = (text: string): number =>
      (text.match(/delete this line to put it back/gu) ?? []).length;
    const before = marks(readFileSync(path, "utf8"));
    edit(path, /\n *⚑[^\n]*\(delete this line to put it back\)/u, "");
    const save = await ao("save", file);
    expect({ had: before > 0, exit: save.exit, now: marks(await reread(file, 12)) }).toEqual({
      had: true,
      exit: 0,
      now: 0,
    });
  });

  it("marks a table's first row as the header when its line loses `no header row marked`", async () => {
    const file = deck("q2-deck-accessible-publish", "public.pptx");
    await ao("open", file);
    const dir = join(`${file}.ao`, "slides");
    const name = readdirSync(dir).find((f) =>
      readFileSync(join(dir, f), "utf8").includes(" · no header row marked"),
    );
    if (name === undefined) throw new Error("no unmarked table");
    const n = Number(name.slice(0, 2));
    const unmarked = (text: string): number => text.split(" · no header row marked").length - 1;
    const before = unmarked(readFileSync(join(dir, name), "utf8"));
    edit(join(dir, name), " · no header row marked", "");
    const save = await ao("save", file);
    expect({ exit: save.exit, left: unmarked(await reread(file, n)) }).toEqual({
      exit: 0,
      left: before - 1,
    });
  });

  it("hides a slide, gives one another layout, and renames a section, from the head lines", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 3), /^(# [^\n]*)$/mu, "$1 · hidden");
    edit(slidePath(file, 8), 'layout "Title and Content"', 'layout "Two Content"');
    edit(slidePath(file, 8), /^(\{[a-z0-9]+\}) content /mu, "$1 left ");
    for (const n of [11, 12, 13]) edit(slidePath(file, n), 'section "Plan"', 'section "Delivery"');
    const save = await ao("save", file);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    const deckMd = readFileSync(join(`${copy}.ao`, "deck.md"), "utf8");
    expect({
      exit: save.exit,
      hidden: /^# [^\n]* · hidden/mu.test(slide(copy, 3)),
      layout:
        slide(copy, 8).includes('layout "Two Content"') &&
        /^\{[a-z0-9]+\} left /mu.test(slide(copy, 8)),
      section: deckMd.includes('## section "Delivery"') && !deckMd.includes('## section "Plan"'),
    }).toEqual({ exit: 0, hidden: true, layout: true, section: true });
  });

  it("writes a new layout with a title line on a slide that has no title, and the title on the next save", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 8), /^\{[a-z0-9]+\} title [^\n]*\n/mu, "");
    const cut = await ao("save", file);
    edit(slidePath(file, 8), 'layout "Title and Content"', 'layout "Two Content"');
    edit(slidePath(file, 8), /^(\{[a-z0-9]+\}) content /mu, "title: A fresh title\n$1 left ");
    const relaid = await ao("save", file);
    const filled = await ao("save", file);
    const after = await reread(file, 8);
    expect({
      cut: cut.exit,
      relaid: relaid.text.includes("save again and this line fills it"),
      filled: filled.exit,
      layout: after.includes('layout "Two Content"'),
      title:
        /^\{[a-z0-9]+\} title [^\n]*(?:A fresh title|\n {2}\{[a-z0-9]+\} A fresh title)$/mu.test(
          after,
        ),
    }).toEqual({ cut: 0, relaid: true, filled: 0, layout: true, title: true });
  });

  it("moves a piece's paragraphs into another and deletes the piece in one save", async () => {
    const file = deck("q-deck-add-from-data");
    await ao("open", file);
    edit(slidePath(file, 8), 'layout "Title and Content"', 'layout "Two Content"');
    edit(slidePath(file, 8), /^(\{[a-z0-9]+\}) content /mu, "$1 left ");
    const relaid = await ao("save", file);
    const path = slidePath(file, 8);
    const lines = readFileSync(path, "utf8").split("\n");
    const left = lines.findIndex((l) => /^\{[a-z0-9]+\} left /u.test(l));
    const end = lines.findIndex((l, i) => i > left && !l.startsWith(" "));
    const paras = lines.splice(left, end - left).slice(1);
    const right = lines.findIndex((l) => /^\{[a-z0-9]+\} right /u.test(l));
    lines.splice(right + 1, 0, ...paras);
    writeFileSync(path, lines.join("\n"));
    const moved = await ao("save", file);
    const after = await reread(file, 8);
    // The last words of its first paragraph: its lines can start with a ⚑ line, and its bullet can change.
    const words = (paras.find((l) => /^ +\{[a-z0-9]+\} /u.test(l)) ?? "")
      .replace(/^ *\{[a-z0-9]+\} /u, "")
      .split(" ");
    const first = words.slice(-3).join(" ");
    expect({
      had: words.length > 3,
      relaid: relaid.exit,
      moved: moved.exit,
      left: /^\{[a-z0-9]+\} left /mu.test(after),
      words: after.includes(first),
    }).toEqual({ had: true, relaid: 0, moved: 0, left: false, words: true });
  });
});
