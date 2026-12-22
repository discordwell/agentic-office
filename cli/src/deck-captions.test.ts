// A caption stays with its picture: it goes where the picture goes and takes its width where its words fit there.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

describe("a picture made narrower", () => {
  const LONG = "Two pots of medlar jam cooling on the north sill";

  /** Slide 2 with a picture 4.00 in square at x 1.00 y 1.60, its caption under it as wide, and `more` lines. */
  async function deck(name: string, words: string, more: readonly string[] = []): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(join(dirname(file), "jam.png"), framedSquarePng(80, 20, 60));
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const only = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      [
        `# slide · layout "${only}"`,
        "title: Medlars keep best in the cold",
        "picture · x 1.00 y 1.60 w 4.00 h 4.00: jam.png",
        "  alt: Medlar jam",
        `text box · x 1.00 y 5.70 w 4.00 h 0.40 · text 12 pt: ${words}`,
        ...more,
        "",
      ].join("\n"),
    );
    await ao("save", file);
    expect(await reread(file, 2)).toContain("x 1.00 y 5.70 w 4.00 h 0.40");
    return file;
  }

  /** The picture given `box` on its line and saved; the receipt, and the caption's line and flags read anew. */
  async function moved(file: string, box: string, words: string): Promise<{ text: string; line: string; flags: string }> {
    edit(file, 2, /^\{[a-z0-9]+\} picture /u, (l) => l.replace(/x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+/u, box));
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    const lines = (await reread(file, 2)).split("\n");
    const k = lines.findIndex((l) => l.includes(words));
    const under = lines.slice(k + 1);
    const end = under.findIndex((l) => !l.startsWith("  "));
    return { text: s.text, line: lines[k] ?? "", flags: under.slice(0, end < 0 ? 0 : end).join("\n") };
  }

  it("keeps its width where its words need it, in the middle of a picture in the slide's middle", async () => {
    const file = await deck("Medlar jam middle.pptx", LONG);
    const now = await moved(file, "x center y 2.00 w 2.00 h 2.00", LONG);
    expect(now.line).toContain("x 4.67 y 4.10 w 4.00 h 0.40");
    expect(now.text).not.toContain("overflows");
    expect(now.flags).not.toContain("overflows");
  });

  it("takes the picture's width and grows to its words where its own would run over a piece or past the slide", async () => {
    const beside = await deck("Medlar jam beside.pptx", LONG, [
      "text box · x 5.60 y 1.60 w 6.00 h 4.00 · text 18 pt: Betony dries in a week",
    ]);
    const near = await moved(beside, "x 3.40 y 2.20 w 2.00 h 2.00", LONG);
    expect(near.line).toMatch(/x 3\.40 y 4\.30 w 2\.00 h 0\.[5-9]\d/u);
    expect(near.flags).not.toContain("overflows");

    const edge = await deck("Medlar jam edge.pptx", LONG);
    const right = await moved(edge, "x 10.80 y 2.20 w 2.00 h 2.00", LONG);
    expect(right.line).toMatch(/x 10\.80 y 4\.30 w 2\.00 h 0\.[5-9]\d/u);
    expect(right.text).not.toContain("overflows");
  });
});

describe("a row of photos refitted", () => {
  const LEFT = ["0.92", "4.87", "8.82"];

  const WORDS = ["Sorting the hops", "The oast at noon", "Pressing the pockets"];

  /** A deck whose second slide has three photos, 120 by 80 pixels, in boxes 3.60 by 2.40, each with its caption under it. */
  async function deck(): Promise<string> {
    const file = written("Hops.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(dirname(file), "oast.png"), bandPng(120, 80, 40, 100));
    const rows = LEFT.map((x, i) => `picture · x ${x} y 1.80 w 3.60 h 2.40: oast.png\n  alt: Photo ${i + 1}\ntext box · x ${x} y 4.30 w 3.60 h 0.40: ${WORDS[i]}`);
    writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "Title Only"\ntitle: A day of hops\n${rows.join("\n")}\n`);
    expect((await ao("save", file)).text).not.toMatch(/ot written/u);
    return file;
  }

  const boxes = (file: string, kind: string): string[] =>
    (savedDeck(file).deck.slides[1]?.pieces ?? []).flatMap((p) =>
      p.kind === kind && p.placeholder === null && p.box !== null ? [[p.box.x, p.box.y, p.box.w, p.box.h].map((v) => (v / 914_400).toFixed(2)).join(" ")] : [],
    );

  /** Every line of slide 2 of `kind` typed anew. */
  const lines = (file: string, kind: string, to: (line: string) => string): void =>
    LEFT.forEach((x) => edit(file, 2, new RegExp(`\\} ${kind} .*x ${x.replace(".", "\\.")} y`, "u"), to));

  it("moves a caption with its photo where the caption's line stays as it was", async () => {
    const file = await deck();
    lines(file, "picture", (l) => l.replace("y 1.80", "y 2.30"));
    edit(file, 2, new RegExp(WORDS[0] ?? "", "u"), (l) => l.replace("y 4.30", "y 5.10"));
    expect((await ao("save", file)).text).not.toMatch(/ot written/u);
    expect(boxes(file, "text")).toEqual(["0.92 5.10 3.60 0.40", "4.87 4.80 3.60 0.40", "8.82 4.80 3.60 0.40"]);
  });

  it("gives a photo the box its line has where its own shape would lay it over the one beside it", async () => {
    const file = await deck();
    edit(file, 2, /x 0\.92 y 1\.80/u, (l) => l.replace("h 2.40", "h 3.40"));
    const said = await ao("save", file);
    expect(boxes(file, "picture")[0]).toBe("0.92 1.80 3.60 3.40");
    expect(said.text).toMatch(/⚑ stretched 1\.42 times tall against its image: write `crop left [\d.]+% right [\d.]+%`/u);
    // With room beside it, the last one keeps its shape.
    edit(file, 2, /x 8\.82 y 1\.80/u, (l) => l.replace("h 2.40", "h 2.60"));
    expect((await ao("save", file)).text).toMatch(/sized to h 2\.60 and w 3\.90 with it, as the picture keeps its shape/u);
    expect(slidePath(file, 2)).toContain("02");
  });

  it("fits another image to the box its line gives it in the same save, with the crop that line says", async () => {
    const file = await deck();
    writeFileSync(join(dirname(file), "kiln.png"), bandPng(80, 80, 40, 60));
    edit(file, 2, /x 0\.92 y 1\.80/u, (l) => `${l.replace("w 3.60 h 2.40", "w 3.00 h 4.00")}: kiln.png`);
    edit(file, 2, /x 4\.87 y 1\.80/u, (l) => `${l} · crop left 25% top 50%: kiln.png`);
    const said = await ao("save", file);
    expect(said.text).not.toMatch(/ot written|stretched/u);
    const text = await reread(file, 2);
    expect(text).toMatch(/picture "kiln\.png" · x 0\.92 y 1\.80 w 3\.00 h 4\.00 · crop left 12\.5% right 12\.5%/u);
    expect(text).toMatch(/picture "kiln\.png" · x 4\.87 y 1\.80 w 3\.60 h 2\.40 · crop left 25% top 50%/u);
  });
});
