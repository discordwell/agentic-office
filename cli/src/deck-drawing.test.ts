// A drawing typed on a slide as lines of SVG, one unit a point from its box's top left, becomes native shapes in one
// named group: presets, freeforms, lines and text boxes a person edits, in the theme's colours. What no native shape
// is, the receipt names by its line and the rest is drawn; a fault of form is named by its line and nothing is written.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (...lines: readonly string[]): string =>
  ['# slide · layout "Title Only"', "title: Ferries on the loch", ...lines].join("\n");

/** Slide 2's lines without their anchors, from the drawing's group on. */
function shown(file: string): string[] {
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const from = lines.findIndex((l) => / group "/u.test(l));
  return lines.slice(from, lines.findIndex((l) => l.startsWith("notes "))).map((l) => l.replace(/\{\w+\} /u, ""));
}

describe("a new drawing's line", () => {
  it("becomes native shapes in one group with its name and alt text, each where its points put it", async () => {
    const { file, saved } = await newDeck(
      slide(
        'drawing "Ferry pier" · x 1.00 y 2.00 w 4.00 h 2.00',
        '  <rect x="0" y="0" width="72" height="36" fill="accent2"/>',
        '  <circle cx="108" cy="36" r="36" fill="accent1"/>',
        '  <ellipse cx="216" cy="36" rx="36" ry="18" fill="#8A5A2B"/>',
        '  <line x1="0" y1="108" x2="288" y2="108" stroke="accent3" stroke-width="3"/>',
        '  <path d="M 144 144 L 180 108 L 216 144 L 200 144 Z" fill="accent4"/>',
        "  alt: A pier with two ferries",
      ),
    );
    const xml = slideXml(file, 2);
    expect(shown(file)).toEqual([
      'group "Ferry pier" · x 1.00 y 2.00 w 4.00 h 2.00',
      "  alt: A pier with two ferries",
      "  rectangle · x 1.00 y 2.00 w 1.00 h 0.50 · fill accent2",
      "  oval · x 2.00 y 2.00 w 1.00 h 1.00 · fill accent1",
      "  oval · x 3.50 y 2.25 w 1.00 h 0.50 · fill 8A5A2B",
      "  connector · x 1.00 y 3.50 w 4.00 h 0.00 · outline 3 pt accent3",
      "  freeform · x 3.00 y 3.50 w 1.00 h 0.50 · fill accent4",
    ]);
    expect(saved).toContain('a drawing "Ferry pier" added as shapes in one group');
    expect({ pictures: xml.includes("<p:pic>"), presets: [...xml.matchAll(/prst="(\w+)"/gu)].map((m) => m[1]) }).toEqual({
      pictures: false,
      presets: ["rect", "ellipse", "ellipse", "line"],
    });
  });

  it("is written as the guide shows it", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    const guide = (await ao("open", file)).text;
    const line = /`(drawing "Name" · x [^`]+)`, then SVG in points, `(<circle [^`]+\/>)`, and `alt:`/u.exec(guide);
    expect(line).not.toBeNull();
    const { file: made, saved } = await newDeck(slide(line?.[1] ?? "", `  ${line?.[2] ?? ""}`, "  alt: A mark"));
    expect(saved).toContain('a drawing "Name" added as shapes in one group');
    expect(saved).not.toContain("⚑");
    expect(shown(made)).toContain("  oval · x 1.08 y 2.08 w 0.83 h 0.83 · fill accent1");
  });

  it("keeps words typed in the middle of a shape as the shape's own, and others as a text box", async () => {
    const { file } = await newDeck(
      slide(
        'drawing "Berths" · x 1.00 y 2.00 w 6.00 h 2.00',
        '  <rect x="0" y="0" width="144" height="72" rx="8" fill="accent1"/>',
        '  <text x="72" y="42" font-size="18" text-anchor="middle" fill="white">Berth 1</text>',
        '  <text x="0" y="110" font-size="16">Low water, <tspan font-weight="bold">no landing</tspan></text>',
        "  alt: One berth",
      ),
    );
    const lines = shown(file).slice(2);
    expect(lines).toHaveLength(2);
    expect(lines[0]).toMatch(/^ {2}rounded rectangle · x 1\.00 y 2\.00 w 2\.00 h 1\.00 .*text 18 pt.*: Berth 1$/u);
    expect(lines[1]).toMatch(/^ {2}text box · x 1\.00 .*text 16 pt.*: Low water, \*\*no landing\*\*$/u);
  });

  it("makes a step's arrow and a question's diamond the shapes PowerPoint has for them", async () => {
    const { file } = await newDeck(
      slide(
        'drawing "Boarding" · x 1.00 y 2.00 w 6.00 h 3.00',
        '  <polygon points="0,0 122,0 144,36 122,72 0,72" fill="accent1"/>',
        '  <text x="66" y="42" font-size="16" text-anchor="middle" fill="white">Queue</text>',
        '  <polygon points="288,0 396,36 288,72 180,36" fill="none" stroke="accent2" stroke-width="1.5"/>',
        '  <text x="288" y="42" font-size="16" text-anchor="middle">Full?</text>',
        "  alt: From the queue to the question",
      ),
    );
    const lines = shown(file).filter((l) => l.includes(" · fits"));
    expect(lines).toHaveLength(2);
    expect(lines[0]).toMatch(/^ {2}pentagon arrow · x 1\.00 y 2\.00 w 2\.00 h 1\.00 .*: Queue$/u);
    expect(lines[1]).toMatch(/^ {2}diamond · x 3\.50 y 2\.00 w 3\.00 h 1\.00 .*: Full\?$/u);
    expect(lines.join("\n")).not.toContain("unsure");
    expect(slideXml(file, 2)).toContain('<a:prstGeom prst="homePlate"><a:avLst><a:gd name="adj" fmla="val 30556"/></a:avLst></a:prstGeom>');
  });

  it("names by its line what no native shape is, and draws the rest", async () => {
    const { file, saved } = await newDeck(
      slide(
        'drawing "Slipway" · x 1.00 y 2.00 w 4.00 h 2.00',
        '  <image href="https://example.org/slip.png" x="0" y="0" width="72" height="72"/>',
        '  <rect x="0" y="0" width="72" height="72" fill="accent1" filter="url(#shadow)"/>',
        "  alt: A slipway",
      ),
    );
    expect(saved).toMatch(/line 4: `<image>` is not drawn: a picture goes on a line of its own/u);
    expect(saved).toMatch(/line 5: its filter is left out/u);
    expect(shown(file).filter((l) => !l.includes("⚑")).slice(1)).toEqual(["  alt: A slipway", "  rectangle · x 1.00 y 2.00 w 1.00 h 1.00 · fill accent1"]);
  });

  it("asks once for the alt text it lacks, and writes the drawing", async () => {
    const asked = "say what it shows, for people who cannot see it, on its `alt:` line";
    const { file, saved } = await newDeck(
      slide('drawing "Buoy" · x 1.00 y 2.00 w 1.00 h 1.00', '  <circle cx="36" cy="36" r="36" fill="accent2"/>'),
    );
    expect(saved.split(asked)).toHaveLength(2);
    edit(file, 2, /Ferries on the loch/u, (l) => l.replace("loch", "sound"));
    expect((await ao("save", file)).text).not.toContain(asked);
    edit(file, 2, /^ {2}alt:/u, () => "  alt: A red buoy");
    expect((await ao("save", file)).exit).toBe(0);
    expect(await reread(file, 2)).toContain("\n  alt: A red buoy\n");
  });

  it("is drawn smaller, whole, where its points run past its box, and the receipt says so", async () => {
    const { file, saved } = await newDeck(
      slide(
        'drawing "Quay" · x 1.00 y 2.00 w 4.00 h 2.00',
        '  <rect x="0" y="0" width="576" height="144" fill="accent1"/>',
        "  alt: A quay",
      ),
    );
    expect(shown(file)[2]).toBe("  rectangle · x 1.00 y 2.50 w 4.00 h 1.00 · fill accent1");
    expect(saved).toContain("drawn smaller to stay inside its box, at 50%: as typed it needs w 8.00 h 2.00");
  });

  it("fills the place of a layout's content, `content: drawing`", async () => {
    const { file } = await newDeck(
      [
        '# slide · layout "Title and Content"',
        "title: Ferries on the loch",
        "content: drawing",
        '  <rect x="0" y="0" width="720" height="300" fill="accent1"/>',
        "  alt: The loch",
      ].join("\n"),
    );
    const lines = shown(file);
    expect(lines[0]).toMatch(/^group "/u);
    expect(lines[2]).toMatch(/^ {2}rectangle · x \d+\.\d\d y \d+\.\d\d w 10\.00 h 4\.17 · fill accent1$/u);
    expect(slideXml(file, 2)).not.toContain('<p:ph idx="1"/>');
  });

  it("takes the empty content placeholder it stands over, so text boxes beside it are written in the same save", async () => {
    const { file, saved } = await newDeck(
      [
        '# slide · layout "Title and Content"',
        "title: Ferries on the loch",
        'drawing "Slack" · x 1.00 y 2.00 w 5.00 h 3.00',
        '  <rect x="0" y="0" width="360" height="216" fill="accent1"/>',
        "  alt: Slack water",
        "text box · x 7.00 y 2.00 w 4.00 h 1.00 · text 18 pt: Twice a day",
      ].join("\n"),
    );
    expect(saved).not.toContain("Not written");
    const text = readFileSync(slidePath(file, 2), "utf8");
    expect(text).toMatch(/text box · x 7\.00 y 2\.00 .* text 18 pt.*: Twice a day$/mu);
    expect(slideXml(file, 2)).not.toMatch(/<p:ph idx="1"/u);
  });

  it("is told in one line: where it stands now, by its group's anchor, and the lines its pieces stand on", async () => {
    const { file, saved } = await newDeck(
      slide(
        'drawing "Moorings" · x 1.00 y 2.00 w 4.00 h 1.00',
        ...[0, 1, 2, 3].map((k) => `  <circle cx="${36 + 72 * k}" cy="36" r="30" fill="accent1"/>`),
        "  alt: Four moorings",
      ),
    );
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const [first, group] = [lines.findIndex((l) => l.includes(" oval ")) + 1, lines.findIndex((l) => l.includes(' group "Moorings"')) + 1];
    const anchor = /\{\w+\}/u.exec(lines[group - 1] ?? "")?.[0] ?? "none";
    const told = saved.split("\n").filter((l) => l.includes("Moorings") || l.includes(anchor) || l.includes(" oval "));
    expect(told).toHaveLength(1);
    expect(told[0]).toMatch(/^- slides\/\S+\.md line \d+: a drawing "Moorings" added as shapes in one group, now /u);
    expect(told[0]).toContain(` line ${group}: `);
    expect(told[0]).toContain(`, now ${anchor} · x 1.08 y 2.08 w 3.83 h 0.83 (its 4 pieces: lines ${first} to ${first + 3})`);
  });

  it("draws a ring's share as an arc on the ring, whose ends a person drags, and its words in the ring", async () => {
    const { file, saved } = await newDeck(
      slide(
        'drawing "Berths taken" · x 1.00 y 2.00 w 3.00 h 3.00',
        '  <circle cx="108" cy="108" r="80" fill="none" stroke="accent3" stroke-width="20"/>',
        '  <circle cx="108" cy="108" r="80" fill="none" stroke="accent1" stroke-width="20" stroke-dasharray="376.99 502.65" transform="rotate(-90 108 108)"/>',
        '  <text x="108" y="118" font-size="28" text-anchor="middle" fill="accent1">75%</text>',
        "  alt: Three berths in four are taken",
      ),
    );
    expect(saved).not.toContain("⚑");
    const lines = shown(file).slice(2);
    expect(lines).toHaveLength(2);
    expect(lines[0]).toMatch(/^ {2}oval · x 1\.39 y 2\.39 w 2\.22 h 2\.22 .*: 75%$/u);
    expect(lines[1]).toBe("  arc · x 1.39 y 2.39 w 2.22 h 2.22 · outline 20 pt accent1");
    const ends = /prst="arc"><a:avLst><a:gd name="adj1" fmla="val (\d+)"\/><a:gd name="adj2" fmla="val (\d+)"/u.exec(slideXml(file, 2));
    expect(ends?.slice(1).map((n) => Math.round(Number(n) / 60_000))).toEqual([270, 180]);
  });

  it("stands in the slide's free space when it gives no box, and is refused where that is too small for it", async () => {
    const mark = ['  <rect x="0" y="0" width="144" height="72" fill="accent1"/>', "  alt: A mark"];
    const { file } = await newDeck(slide('drawing "Tide mark"', ...mark));
    expect(shown(file)[2]).toMatch(/^ {2}rectangle · x \d+\.\d\d y \d+\.\d\d w 2\.00 h 1\.00 · fill accent1$/u);
    const full = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", full);
    pieceAdded(full, 3, ['drawing "Tide mark"', ...mark].join("\n"));
    const saved = await ao("save", full);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/the drawing needs [12]\.00 in/u);
    expect(slideXml(full, 3)).not.toContain('name="Tide mark"');
  });
});

describe("a drawing that cannot be read", () => {
  const refused = async (...lines: readonly string[]): Promise<{ exit: number; text: string; slides: string }> => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const was = readFileSync(slidePath(file, 3), "utf8").split("\n").length;
    pieceAdded(file, 3, ['drawing "Loch" · x 1.00 y 2.00 w 4.00 h 2.00', ...lines].join("\n"));
    const saved = await ao("save", file);
    const at = /line (\d+)/u.exec(saved.text)?.[1];
    expect(Number(at)).toBeGreaterThan(was - 3);
    return { ...saved, slides: slideXml(file, 3) };
  };

  it("is not written where an element is not closed, and the line is named", async () => {
    const r = await refused('  <g fill="accent1">', '  <rect x="0" y="0" width="72" height="36"/>');
    expect(r.exit).toBe(1);
    expect(r.text).toMatch(/the drawing is not written: .*<g>/u);
    expect(r.slides).not.toContain('name="Loch"');
  });

  it("is not written where it brings a document type or an entity", async () => {
    const r = await refused(
      '  <!DOCTYPE svg [<!ENTITY a SYSTEM "file:///etc/hostname">]>',
      '  <text x="0" y="20">&a;</text>',
    );
    expect(r.exit).toBe(1);
    expect(r.text).toContain("the drawing is not written: ");
    expect(r.slides).not.toContain('name="Loch"');
  });
});

describe("a drawing that stands", () => {
  const DRAWN = slide(
    'drawing "Pontoon" · x 1.00 y 2.00 w 5.00 h 2.00',
    '  <g id="post"><rect x="0" y="18" width="36" height="72" fill="accent1"/><circle cx="18" cy="18" r="18" fill="accent1"/></g>',
    '  <g id="far post"><rect x="72" y="18" width="36" height="72" fill="accent1"/><circle cx="90" cy="18" r="18" fill="accent1"/></g>',
    '  <line x1="0" y1="108" x2="144" y2="108" stroke="accent3" stroke-width="3" stroke-dasharray="9 6" marker-end="url(#h)"/>',
    '  <rect x="216" y="0" width="72" height="36" fill="accent2"/>',
    '  <text x="252" y="24" text-anchor="middle" font-size="16">Day 1</text>',
    "  alt: Two posts",
  );

  it("is changed in one save: a shape of a group in it filled, a line's width and colour set, its dashes and arrowhead kept", async () => {
    const { file } = await newDeck(DRAWN);
    const line = shown(file).find((l) => l.includes("connector"));
    expect(line).toMatch(/^ {2}connector · x 1\.00 y 3\.50 w 2\.00 h 0\.00 · dashed · outline 3 pt accent3$/u);
    edit(file, 2, / oval · x 2\.00 /u, (l) => l.replace("fill accent1", "fill BFBFBF"));
    edit(file, 2, / connector · /u, (l) => l.replace("outline 3 pt accent3", "outline 1.5 pt accent2"));
    const saved = await ao("save", file);
    expect(saved.text).toContain("outline set to 1.5 pt accent2");
    expect(saved.exit).toBe(0);
    const now = await reread(file, 2);
    expect(now).toMatch(/oval · x 2\.00 .* fill BFBFBF/u);
    expect(now).toMatch(/oval · x 1\.00 .* fill accent1/u);
    expect(now).toMatch(/connector · .* outline 1\.5 pt accent2/u);
    const ln = /<p:cxnSp>[\s\S]*?(<a:ln [\s\S]*?<\/a:ln>)/u.exec(slideXml(file, 2))?.[1] ?? "";
    expect(ln).toMatch(/^<a:ln w="19050".*<a:schemeClr val="accent2"\/>.*<a:prstDash val="sysDash"\/>.*<a:tailEnd type="triangle"\/>/u);
  });

  it("takes one more of a shape on a line of its own under it, and loses one whose line is deleted", async () => {
    const { file } = await newDeck(DRAWN);
    edit(file, 2, /: Day 1$/u, (l) => `${l}\n  rectangle · x 5.50 y 2.00 w 1.00 h 0.50 · words FFFFFF on accent1: Day 2`);
    edit(file, 2, / connector · /u, () => "  ");
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    const now = await reread(file, 2);
    expect(now).toMatch(/ {2}\{\w+\} rectangle · x 5\.50 y 2\.00 w 1\.00 h 0\.50 .*words lt1 on accent1: Day 2/u);
    expect(now).not.toContain("connector");
  });

  it("names an outline in no form a save writes, with the form", async () => {
    const { file } = await newDeck(DRAWN);
    edit(file, 2, / connector · /u, (l) => l.replace("outline 3 pt accent3", "outline thick blue"));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain('"outline thick blue" is no outline a save writes: write `outline 2 pt accent2`');
  });
});
