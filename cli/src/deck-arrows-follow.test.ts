// The arrows glued to a piece go where it goes, in a group too, and room made for a step takes them along.
import { readFileSync } from "node:fs";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { anchorAt, chartOpened, connectorsIn, joined, lineIn, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("with a box moved or sized", () => {
  const CONNECTOR = /^\{\w+\} (?:connector|arrow|double arrow|line)\b/u;

  const glueOf = (xml: string | undefined): readonly string[] => xml?.match(/<a:(?:st|end)Cxn [^>]*>/gu) ?? [];

  /** Two boxes, an arrow from the right side of the first to the left side of the second. */
  const two = (more: Parameters<typeof joined>[3] = {}): Promise<string> =>
    chartOpened([
      step("card the wool", 1, 2.3),
      step("wet the felt", 4, 2.3),
      joined("card the wool", "wet the felt", [2.6, 2.7, 1.4, 0], more),
    ]);

  it("says on a connector's line which pieces it joins, by which sides, and which way it points", async () => {
    const file = await two();
    const [a, b] = [anchorAt(file, /card the wool/u), anchorAt(file, /wet the felt/u)];
    expect(await lineIn(file, CONNECTOR)).toBe(`arrow from ${a} right to ${b} left · x 2.60 y 2.70 w 1.40 h 0.00 · outline 1.5 pt accent1`);
    const head = (end: string): string => `<a:ln w="12700"><a:${end} type="triangle"/></a:ln>`;
    expect(await lineIn(await two({ look: head("headEnd") }), CONNECTOR)).toMatch(/^arrow from \{\w+\} left to \{\w+\} right · /u);
    expect(await lineIn(await two({ look: '<a:ln w="12700"/>' }), CONNECTOR)).toMatch(/^line from \{\w+\} right to \{\w+\} left · /u);
  });

  it("follows a box moved down, glued as it was, and is counted and not listed", async () => {
    const file = await two();
    const glue = glueOf(connectorsIn(file)[0]);
    edit(file, 1, /wet the felt/u, (l) => l.replace("y 2.30", "y 3.30"));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(0);
    expect(text).toContain("1 arrow follows the pieces it joins");
    expect(text).not.toContain(anchorAt(file, CONNECTOR));
    expect(await lineIn(file, CONNECTOR)).toContain(" · x 2.60 y 2.70 w 1.40 h 1.00");
    expect(glueOf(connectorsIn(file)[0])).toEqual(glue);
  });

  it("draws an elbow anew with the turns its two sides now need", async () => {
    const file = await two({ geom: "bentConnector3" });
    edit(file, 1, /wet the felt/u, (l) => l.replace("y 2.30", "y 3.30"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(await lineIn(file, CONNECTOR)).toMatch(/ · x 2\.60 y 2\.70 w 1\.40 h 1\.00 · elbow · outline 1\.5 pt accent1$/u);
    expect(connectorsIn(file)[0]).toContain('prst="bentConnector3"');
    // The second box behind the first and below it: a quarter inch out, half way down the gap between them, a quarter
    // inch past the second's left side.
    edit(file, 1, /wet the felt/u, (l) => l.replace("x 4.00 y 3.30", "x 0.50 y 4.30"));
    expect((await ao("save", file)).exit).toBe(0);
    const xml = connectorsIn(file)[0] ?? "";
    expect(await lineIn(file, CONNECTOR)).toContain(" · x 0.50 y 2.70 w 2.10 h 2.00 · elbow");
    expect(xml).toContain('prst="bentConnector5"');
    expect(xml).toContain('<a:xfrm flipH="1">');
    const adjusts = [...xml.matchAll(/fmla="val (-?\d+)"/gu)].map((m) => Number(m[1]));
    // 0.25 of 2.10 in before the start, (3.70 - 2.70) of 2.00 in down, 2.35 of 2.10 in across.
    [-11_905, 50_000, 111_905].forEach((v, i) => expect(Math.abs((adjusts[i] ?? 0) - v)).toBeLessThanOrEqual(2));
  });

  it("follows a member of a group, and a group that holds both boxes keeps it as it is inside", async () => {
    const file = await chartOpened([
      {
        kind: "group",
        name: "Chart",
        box: box(1, 2, 9.2, 1.6),
        child: box(0, 0, 4.6, 0.8),
        children: [
          { ...step("card the wool", 0, 0), box: box(0, 0, 1.6, 0.8) } as never,
          { ...step("wet the felt", 3, 0), box: box(3, 0, 1.6, 0.8) } as never,
          joined("card the wool", "wet the felt", [1.6, 0.4, 1.4, 0]),
        ],
      },
    ]);
    // The group draws its members at twice their size: the arrow from x 4.20 to x 7.00 at y 2.80.
    expect(await lineIn(file, / arrow from /u)).toContain(" · x 4.20 y 2.80 w 2.80 h 0.00");
    edit(file, 1, /wet the felt/u, (l) => l.replace("x 7.00 y 2.00 w 3.20", "x 8.00 y 2.00 w 2.20"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(await lineIn(file, / arrow from /u)).toContain(" · x 4.20 y 2.80 w 3.80 h 0.00");
    edit(file, 1, /group "Chart"/u, (l) => l.replace("y 2.00", "y 4.00"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(await lineIn(file, / arrow from /u)).toContain(" · x 4.20 y 4.80 w 3.80 h 0.00");
  });
});

describe("in a group", () => {
  type Group = Extract<GPiece, { kind: "group" }>;

  const group = (name: string, at: readonly [number, number, number, number], children: readonly GPiece[], more: Partial<Group> = {}): GPiece => ({
    kind: "group",
    name,
    box: box(...at),
    children,
    ...more,
  });

  /** Four boxes, two by two, and the arrows round them. */
  const CHART: readonly GPiece[] = [
    step("card the wool", 1, 2),
    step("lay the batt", 4, 2),
    step("wet the felt", 4, 4),
    step("roll the mat", 1, 4),
    joined("card the wool", "lay the batt", [2.6, 2.4, 1.4, 0]),
    joined("lay the batt", "wet the felt", [4.8, 2.8, 0, 1.2], { sites: [2, 0] }),
  ];

  const AT = [1, 2, 4.6, 2.8] as const;

  const boxesOf = async (file: string): Promise<Record<string, string>> =>
    Object.fromEntries(
      [...(await reread(file, 1)).matchAll(/^ *\{\w+\} (?:(group "[^"]+").*?|.*?) · (x \S+ y \S+ w \S+ h \S+)(?:[^:\n]*: (.*)|[^:\n]*)$/gmu)].flatMap((m) => {
        const name = m[1] ?? m[3];
        return name === undefined ? [] : [[name, m[2] ?? ""]];
      }),
    );

  it.each([
    ["flipped", { flipH: true }],
  ] as const)("grows a group %s, in one that grows with it", async (_, more) => {
    const file = await chartOpened([group("Outer", AT, [group("Chart", AT, CHART, more)])]);
    const was = await boxesOf(file);
    const right = (b: string | undefined): number => {
      const [, x, w] = /^x (\S+) y \S+ w (\S+) /u.exec(b ?? "") ?? [];
      return Number(x) + Number(w);
    };
    edit(file, 1, /: wet the felt$/u, (l) => l.replace(/ x (\S+)/u, (_all, x: string) => ` x ${(Number(x) + 5).toFixed(2)}`));
    expect((await ao("save", file)).exit).toBe(0);
    const now = await boxesOf(file);
    const still = ["card the wool", "lay the batt", "roll the mat"];
    expect(still.map((t) => now[t])).toEqual(still.map((t) => was[t]));
    expect(right(now["wet the felt"])).toBeCloseTo(right(was["wet the felt"]) + 5, 2);
    for (const g of ['group "Chart"', 'group "Outer"']) expect(right(now[g])).toBeCloseTo(right(now["wet the felt"]), 1);
  });

  it("makes room among a group's members, and draws a new arrow in the group", async () => {
    const file = await chartOpened([group("Chart", AT, CHART), step("sell the felt", 7, 4)]);
    const lines = (await reread(file, 1)).split("\n");
    const [wet = "", roll = ""] = ["wet the felt", "roll the mat"].map((t) => /\{\w+\}/u.exec(lines.find((l) => l.endsWith(`: ${t}`)) ?? "")?.[0]);
    pieceAdded(file, 1, `everything below y 3.50 moves down 1.00\narrow from ${wet} to ${roll}`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
    const now = await boxesOf(file);
    expect(now["lay the batt"]).toBe("x 4.00 y 2.00 w 1.60 h 0.80");
    expect(["wet the felt", "roll the mat", "sell the felt"].map((t) => now[t])).toEqual([
      "x 4.00 y 5.00 w 1.60 h 0.80",
      "x 1.00 y 5.00 w 1.60 h 0.80",
      "x 7.00 y 5.00 w 1.60 h 0.80",
    ]);
    expect(now['group "Chart"']).toBe("x 1.00 y 2.00 w 4.60 h 3.80");
    expect(connectorsIn(file)).toHaveLength(3);
    expect(await reread(file, 1)).toMatch(new RegExp(`^ {2}\\{\\w+\\} arrow from \\${wet.replace("}", "\\}")} left to \\${roll.replace("}", "\\}")} right · x 2\\.60 y 5\\.40 w 1\\.40 h 0\\.00`, "mu"));
  });
});

describe("with a size typed for the arrow alone", () => {
  const title = (text: string) =>
    ({
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: { paras: [{ runs: [{ text }] }] },
    }) as const;

  /** Slide 1: two rounded boxes of words joined by a connector; slide 2: a title alone. */
  const steps = (): Uint8Array =>
    writePptx({
      title: "Saggar steps",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "4472C4",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            title("Saggar steps"),
            {
              kind: "shape",
              name: "Dipper 2",
              geom: "roundRect",
              box: box(1, 2.3, 1.6, 0.8),
              body: { paras: [{ runs: [{ text: "pack the saggar", size: 12 }] }] },
            },
            {
              kind: "shape",
              name: "Wad 3",
              geom: "roundRect",
              box: box(4, 2.3, 1.6, 0.8),
              body: { paras: [{ runs: [{ text: "seal the lid", size: 12 }] }] },
            },
            {
              kind: "connector",
              name: "Arrow 4",
              box: box(2.6, 2.7, 1.4, 0),
              from: "Dipper 2",
              to: "Wad 3",
            },
          ],
        },
        { layout: "Title Only", pieces: [title("Saggar notes")] },
      ],
      charts: [],
      media: [],
    });

  async function opened(): Promise<string> {
    const file = written("Saggar steps.pptx", steps());
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    return file;
  }

  const anchorOf = (file: string, find: RegExp): string => {
    const line = readFileSync(slidePath(file, 1), "utf8")
      .split("\n")
      .find((l) => find.test(l));
    return /^\{([a-z0-9]+)\}/u.exec(line ?? "")?.[1] ?? "";
  };

  it("moves a joined box with its connector, and names a size typed for the connector alone", async () => {
    const file = await opened();
    const moved = anchorOf(file, /seal the lid/u);
    const connector = anchorOf(file, new RegExp(`(?:arrow|line) from .*\\{${moved}\\}`, "u"));
    edit(file, 1, /seal the lid/u, (l) => l.replace("y 2.30", "y 3.30"));
    const first = await ao("save", file);
    expect(first.exit).toBe(0);
    expect(first.text).toContain(`{${moved}} moved to x 4.00 y 3.30`);
    expect(first.text).toContain("1 arrow follows the pieces it joins");
    const shown = (): string =>
      readFileSync(slidePath(file, 1), "utf8").split("\n").find((l) => l.startsWith(`{${connector}} `)) ?? "";
    expect(shown()).toContain(" · x 2.60 y 2.70 w 1.40 h 1.00");
    const before = shown();
    edit(file, 1, new RegExp(`^\\{${connector}\\} `, "u"), (l) => l.replace("w 1.40", "w 2.40"));
    const sized = await ao("save", file);
    expect(sized.exit).toBe(1);
    const said = sized.text.split("\n").filter((l) => l.includes(`{${connector}}`));
    expect(said).toHaveLength(1);
    expect(said[0]).toContain(`the box typed for {${connector}}: it goes where the pieces it joins go, so move those`);
    expect(shown()).toBe(before);
  });
});

describe("room made for a lane or a step", () => {
  const band = (name: string, y: number, h: number, fill: string, text?: string): GPiece => ({
    kind: "shape",
    name,
    geom: "rect",
    fill: { rgb: fill },
    box: box(text === undefined ? 0.5 : 0.6, y, text === undefined ? 9 : 0.8, h),
    ...(text === undefined ? {} : { body: { paras: [{ runs: [{ text, size: 12 }] }] } }),
  });

  /** Two lanes in a panel, a head and two steps in each, an arrow from the first lane to the second and one in it. */
  const lanes = (): Promise<string> =>
    chartOpened([
      band("Panel", 1.9, 3.6, "FFFFFF"),
      band("Lane 1", 2, 1.6, "E8F0E4"),
      band("Lane 2", 3.8, 1.6, "DDE7F3"),
      band("Head 1", 2, 1.6, "4A6B3A", "Carders"),
      band("Head 2", 3.8, 1.6, "2F4B6E", "Fullers"),
      step("card the wool", 2, 2.4),
      step("lay the batt", 5, 2.4),
      step("wet the felt", 5, 4.2),
      step("roll the mat", 7.4, 4.2),
      joined("card the wool", "lay the batt", [3.6, 2.8, 1.4, 0]),
      joined("lay the batt", "wet the felt", [5.8, 3.2, 0, 1], { sites: [2, 0] }),
      joined("wet the felt", "roll the mat", [6.6, 4.6, 0.8, 0]),
    ]);

  const boxAt = async (file: string, find: RegExp): Promise<string> =>
    / · (x \S+ y \S+ w \S+ h \S+)/u.exec(await lineIn(file, find))?.[1] ?? "";

  it("moves what is right of a place to the right, and what is below another down, in one save", async () => {
    const file = await lanes();
    const title = await lineIn(file, /\} title /u);
    pieceAdded(file, 1, "everything right of x 5.00 moves right by 1.00 in\neverything below y 3.80 moves down 0.50");
    expect((await ao("save", file)).exit).toBe(0);
    expect(await boxAt(file, /: lay the batt$/u)).toBe("x 6.00 y 2.40 w 1.60 h 0.80");
    expect(await boxAt(file, /: wet the felt$/u)).toBe("x 6.00 y 4.70 w 1.60 h 0.80");
    expect(await boxAt(file, /: Fullers$/u)).toBe("x 0.60 y 4.30 w 0.80 h 1.60");
    expect(await boxAt(file, /rectangle · x 0\.50 y 1\.90/u)).toBe("x 0.50 y 1.90 w 10.00 h 4.10");
    expect(await lineIn(file, /\} title /u)).toBe(title);
  });

  it("names a place nothing stands past and a line it cannot read so", async () => {
    const file = await lanes();
    const before = deckPart(file, "/ppt/slides/slide1.xml");
    pieceAdded(file, 1, "everything below y 7.00 moves down 1.30\neverything below the first lane goes down");
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    expect(text).toContain("no piece of this slide stands whole below y 7.00, so nothing moves");
    expect(text).toContain("is read as `everything below y 5.00 moves down 1.30`");
    expect(deckPart(file, "/ppt/slides/slide1.xml")).toBe(before);
  });
});
