// A size that ao tells for words past their box fits them, and is no fault once it is taken.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("the size told", () => {
  const STALLS = [
    "Seed stall",
    "Cider press",
    "Hay bales",
    "Rope walk",
    "Lamb pens",
    "Cheese tent",
    "Bread oven",
    "Wool shed",
    "Hop kiln",
    "Fiddle stage",
    "Pie cart",
    "Ale tent",
    "Flax loom",
    "Bell tower",
  ];

  /** A new deck with a slide whose body lists the first `n` stalls, one paragraph each; the deck's path. */
  async function agenda(name: string, n: number): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const items = STALLS.slice(0, n).map((s) => `  • ${s} by the north gate of the green`);
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      [`# slide · layout "${layout}"`, "title: Pellmoor fair", "content:", ...items, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  const CONTENT = /^\{[a-z0-9]+\} content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+/mu;

  /** The content piece's line and the ⚑ line under it. */
  function body(file: string): { readonly line: string; readonly flag: string } {
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const k = lines.findIndex((l) => CONTENT.test(l));
    return { line: lines[k] ?? "", flag: lines[k + 1] ?? "" };
  }

  /** Writes `text N pt` on the content piece's line, in place of any size it has, and saves; the receipt. */
  async function sized(file: string, pt: number): Promise<string> {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8").replace(
      new RegExp(`${CONTENT.source}.*$`, "mu"),
      (l) => `${CONTENT.exec(l)?.[0] ?? ""} · text ${pt} pt${l.replace(CONTENT, "").replace(/ · text \d+ pt(?= ·|$)/u, "")}`,
    );
    writeFileSync(path, text);
    return (await ao("save", file)).text;
  }

  it("names the largest size at which an overflowing body's words fit, and that size fits", async () => {
    const file = await agenda("Pellmoor fair.pptx", 11);
    const { flag } = body(file);
    expect(flag).toMatch(/^ {2}⚑ overflows by /u);
    const named =
      /add `· text (\d+) pt` to the end of the `\{[a-z0-9]+\} content ·` line, or move its last (\d+) paragraphs? to another slide, to keep its words inside$/u.exec(
        flag,
      );
    expect(named).not.toBeNull();
    const pt = Number(named?.[1]);
    const receipt = await sized(file, pt);
    expect(body(file).line).toMatch(/ · fits, /u);
    // The size its ⚑ named is what was asked: the save that writes it names no fault of it.
    expect(receipt).not.toMatch(/, under the \d+ pt of its placeholder's body/u);
    await sized(file, pt + 1);
    expect(body(file).flag).toMatch(/^ {2}⚑ (?:may overflow|overflows) by /u);
  });
});

describe("the size taken", () => {
  const rows = Array.from({ length: 12 }, (_, i) => `  | Wherry ${i + 1} of the upper staithe | Reed | 4,200 | 8.33% |`);

  const points = Array.from(
    { length: 9 },
    (_, i) => `  • Point ${i + 1}: the staithe is dredged before the wherries come back in the spring, and paid for by all`,
  );

  /** A slide of a table of the first `n` rows. */
  const table = (n: number): string[] => [
    '# slide · layout "Title and Content"',
    `title: Bundles by wherry, ${n}`,
    "content:",
    "  | Wherry | Kind | Bundles | Share |",
    ...rows.slice(0, n),
  ];

  const BODY = ['# slide · layout "Title and Content"', "title: What the reed cutters asked for", "content:", ...points];

  const CONTENT = /^\{[a-z0-9]+\} content · /u;

  const slide = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");

  /** The size slide n's ⚑ tells to add to its content's line. */
  const told = (file: string, n: number): number => Number(/⚑ .*: add `· text (\d+) pt`/u.exec(slide(file, n))?.[1]);

  const flags = (file: string, n: number): string[] => slide(file, n).split("\n").filter((l) => l.includes("⚑"));

  const setTo = (file: string, n: number, pt: number): void => {
    edit(file, n, CONTENT, (l) => (/ · text \d+ pt/u.test(l) ? l.replace(/ · text \d+ pt/u, ` · text ${pt} pt`) : `${l.replace(/:$/u, "")} · text ${pt} pt`));
  };

  const NO_FAULT = "No fault new since ao open is left in the file.";

  let file = "";

  beforeEach(async () => {
    file = written("Wherries.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    // The deck's other two tables are at its tables' own size.
    for (const [name, lines] of [["01a", table(12)], ["01b", BODY], ["01c", table(2)], ["01d", table(3)]] as const)
      writeFileSync(join(`${file}.ao`, "slides", `${name}.md`), `${lines.join("\n")}\n`);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slides were not added");
  });

  it("is no fault and no ⚑ on a table and on a body, in the save that takes it and in the next", async () => {
    const [rowsAt, bodyAt] = [told(file, 2), told(file, 3)];
    setTo(file, 2, rowsAt);
    setTo(file, 3, bodyAt);
    const taken = await ao("save", file);
    expect({ exit: taken.exit, table: flags(file, 2), body: flags(file, 3), last: taken.text.split("\n").at(-1) }).toEqual({
      exit: 0,
      table: [],
      body: [],
      last: NO_FAULT,
    });
    expect(slide(file, 2)).toMatch(new RegExp(`content · table .* · text ${rowsAt} pt`, "u"));
    expect(slide(file, 3)).toMatch(
      new RegExp(`content · .* · text ${bodyAt} pt · ${bodyAt} pt under its placeholder's \\d+ pt, which keeps its words in their box`, "u"),
    );
    edit(file, 3, /Point 2: the/u, (l) => l.replace("Point 2: the", "Point 2: that the"));
    const later = await ao("save", file);
    expect({ body: flags(file, 3), last: later.text.split("\n").at(-1) }).toEqual({ body: [], last: NO_FAULT });
  });

  it("leaves a size under the one it told flagged, and named among the faults of a body", async () => {
    const [rowsAt, bodyAt] = [told(file, 2) - 2, told(file, 3) - 2];
    setTo(file, 2, rowsAt);
    setTo(file, 3, bodyAt);
    const saved = await ao("save", file);
    expect(flags(file, 2)).toContainEqual(expect.stringMatching(new RegExp(`⚑ ${rowsAt} pt where the deck's `, "u")));
    expect(flags(file, 3)).toHaveLength(points.length);
    expect(saved.text).toMatch(new RegExp(`: text ${bodyAt} pt, under the \\d+ pt of its placeholder's body`, "u"));
  });
});
