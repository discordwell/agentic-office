// A drawing typed as lines of SVG becomes shapes a person can edit, each where its points put it, or is a line not
// written.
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
      "  line · x 1.00 y 3.50 w 4.00 h 0.00 · outline 3 pt accent3",
      "  freeform · x 3.00 y 3.50 w 1.00 h 0.50 · fill accent4",
    ]);
    expect(saved).toContain('a drawing "Ferry pier" added as shapes in one group');
    expect({ pictures: xml.includes("<p:pic>"), presets: [...xml.matchAll(/prst="(\w+)"/gu)].map((m) => m[1]) }).toEqual({
      pictures: false,
      presets: ["rect", "ellipse", "ellipse", "line"],
    });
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
    const line = shown(file).find((l) => l.includes("arrow"));
    expect(line).toMatch(/^ {2}arrow · x 1\.00 y 3\.50 w 2\.00 h 0\.00 · dashed · outline 3 pt accent3$/u);
    edit(file, 2, / oval · x 2\.00 /u, (l) => l.replace("fill accent1", "fill BFBFBF"));
    edit(file, 2, / arrow · /u, (l) => l.replace("outline 3 pt accent3", "outline 1.5 pt accent2"));
    const saved = await ao("save", file);
    expect(saved.text).toContain("outline set to 1.5 pt accent2");
    expect(saved.exit).toBe(0);
    const now = await reread(file, 2);
    expect(now).toMatch(/oval · x 2\.00 .* fill BFBFBF/u);
    expect(now).toMatch(/oval · x 1\.00 .* fill accent1/u);
    expect(now).toMatch(/arrow · .* outline 1\.5 pt accent2/u);
    const ln = /<p:cxnSp>[\s\S]*?(<a:ln [\s\S]*?<\/a:ln>)/u.exec(slideXml(file, 2))?.[1] ?? "";
    expect(ln).toMatch(/^<a:ln w="19050".*<a:schemeClr val="accent2"\/>.*<a:prstDash val="sysDash"\/>.*<a:tailEnd type="triangle"\/>/u);
  });
});
