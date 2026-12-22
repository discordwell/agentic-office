// SVG typed as a drawing, read into shapes of its own units: where transforms, a `use` and a path put them, their
// colours and lines, their words, what is left out by its line, and the bounds that hold what is typed.
import { describe, expect, it } from "vitest";
import { readSvg, type Drawing, type DrawnPart } from "./index.ts";

/** Every character half as wide as its size. */
const PAGE = { size: { w: 400, h: 200 }, ascent: 0.9, measure: (r: { text: string; size: number }) => (r.text.length * r.size) / 2 };

function drawn(...lines: readonly string[]): Drawing {
  const r = readSvg(lines.join("\n"), PAGE);
  if (!r.ok) throw new Error(`line ${r.line}: ${r.why}`);
  return r.drawing;
}
function fault(...lines: readonly string[]): { line: number; why: string } {
  const r = readSvg(lines.join("\n"), PAGE);
  if (r.ok) throw new Error("it was read");
  return { line: r.line, why: r.why };
}
const round = (n: number): number => Math.round(n * 100) / 100;
/** A part's kind, box and turn, a group's parts under it. */
const told = (p: DrawnPart): unknown =>
  p.kind === "group"
    ? { group: p.name, parts: p.parts.map(told) }
    : [p.kind === "shape" ? p.geometry.kind : "text", round(p.at.x), round(p.at.y), round(p.at.w), round(p.at.h), round(p.at.turn)];

describe("where a drawing's shapes stand", () => {
  it("follows moves, scales and turns, those of a group round them included", () => {
    const d = drawn(
      '<g transform="translate(100 20) scale(2)">',
      '<rect x="5" y="5" width="10" height="20" fill="accent1"/>',
      '<rect x="0" y="0" width="20" height="10" transform="rotate(90)"/>',
      '<rect x="0" y="0" width="20" height="10" transform="rotate(30 10 5)"/>',
      "</g>",
    );
    expect(d.parts.map(told)).toEqual([
      { group: null, parts: [["preset", 110, 30, 20, 40, 0], ["preset", 80, 20, 20, 40, 0], ["preset", 100, 20, 40, 20, 30]] },
    ]);
  });

  it("draws an element again, by the name it has, where each use puts it", () => {
    const d = drawn(
      '<defs><g id="buoy"><circle cx="0" cy="0" r="10"/><rect x="-1" y="-30" width="2" height="20"/></g></defs>',
      '<use href="#buoy" x="50" y="50"/>',
      '<use xlink:href="#buoy" transform="translate(90 50)"/>',
    );
    const at = (x: number): unknown => ({ group: "buoy", parts: [["preset", x - 10, 40, 20, 20, 0], ["preset", x - 1, 20, 2, 20, 0]] });
    expect(d.parts.map(told)).toEqual([at(50), at(90)]);
  });

  it("bounds a curve by where it runs, not by its handles", () => {
    const [p] = drawn('<path d="M0 0 C 0 40 100 40 100 0" fill="none" stroke="accent1"/>').parts;
    expect(p === undefined ? null : told(p)).toEqual(["path", 0, 0, 100, 30, 0]);
  });
});

describe("what a drawing's shapes look like", () => {
  it("takes theme colours, hex, colour names and see-through ones from the shape, its style or the group round it", () => {
    const d = drawn(
      '<g fill="accent3">',
      '<rect width="9" height="9"/>',
      '<rect width="9" height="9" fill="#fd6"/>',
      '<rect width="9" height="9" style="fill: navy; fill-opacity: 0.5"/>',
      '<rect width="9" height="9" fill="rgba(255, 0, 0, 0.25)"/>',
      "</g>",
    );
    expect(d.parts.map((p) => (p.kind === "shape" ? p.fill : null))).toEqual([
      { color: { ref: "accent3" }, alpha: 1 },
      { color: { rgb: "FFDD66" }, alpha: 1 },
      { color: { rgb: "000080" }, alpha: 0.5 },
      { color: { rgb: "FF0000" }, alpha: 0.25 },
    ]);
    expect(d.left).toEqual([]);
  });

  it("ends a line in an arrowhead where a marker is asked", () => {
    const [p] = drawn('<line x1="0" y1="10" x2="50" y2="10" stroke="tx1" stroke-width="2" marker-end="url(#head)"/>').parts;
    expect(p?.kind === "shape" ? { stroke: p.stroke?.width, heads: p.stroke?.heads } : null).toEqual({
      stroke: 2,
      heads: { start: false, end: true },
    });
  });
});

describe("a drawing's words", () => {
  it("are one text where their lines stand under each other", () => {
    const d = drawn(
      '<text x="0" y="20" font-size="20">Upper lock</text>',
      '<text x="0" y="44" font-size="20">opens at six</text>',
      '<text x="300" y="20" font-size="20">Weir</text>',
    );
    expect(d.parts.map((p) => (p.kind === "text" ? p.words.map((l) => l.runs.map((r) => r.text).join("")) : null))).toEqual([
      ["Upper lock", "opens at six"],
      ["Weir"],
    ]);
  });

  it("are left beside a shape they are wider than", () => {
    const d = drawn(
      '<circle cx="50" cy="50" r="10" fill="accent1"/>',
      '<text x="50" y="54" font-size="12" text-anchor="middle">Lock keeper</text>',
    );
    expect(d.parts.map((p) => p.kind)).toEqual(["shape", "text"]);
  });
});

describe("what a drawing does not take", () => {
  it("is named by its line, and nothing outside the text is asked for", () => {
    const d = drawn(
      '<rect width="9" height="9" fill="accent1" mask="url(#m)"/>',
      '<image href="file:///etc/hostname" width="9" height="9"/>',
      '<use href="https://example.org/a.svg#b"/>',
      "<blink/>",
    );
    expect(d.parts).toHaveLength(1);
    expect(d.left.map((l) => l.line)).toEqual([1, 2, 3, 4]);
  });

  it("is a document type, an element left open, or nothing to draw", () => {
    expect(fault('<rect width="9" height="9"/>', '<!DOCTYPE svg SYSTEM "a.dtd">')).toMatchObject({ line: 2 });
    expect(fault('<rect width="9" height="9"/>', "<g>", '<rect width="9" height="9"/>').why).toMatch(/<g>/u);
    expect(fault("<defs/>").why).toBe("it draws nothing");
  });

  it("is more than its bounds hold, a use of uses included", () => {
    const levels = Array.from({ length: 40 }, (_, k) => `<g id="l${k}"><use href="#l${k + 1}"/><use href="#l${k + 1}"/></g>`);
    const bombs = [
      `<defs>${levels.join("")}<g id="l40"/></defs><use href="#l0"/>`,
      "<g>".repeat(60) + "</g>".repeat(60),
      '<rect width="1" height="1"/>'.repeat(2_100),
      `<text>${"a".repeat(200_001)}</text>`,
    ];
    const before = performance.now();
    expect(bombs.map((b) => fault(b).why)).toEqual([
      expect.stringMatching(/more than 2000 shapes/u),
      expect.stringMatching(/deep/u),
      expect.stringMatching(/elements/u),
      expect.stringMatching(/characters long/u),
    ]);
    expect(performance.now() - before).toBeLessThan(2_000);
  });

  it("is an element that draws itself", () => {
    const d = drawn('<g id="a"><rect width="9" height="9"/><use href="#a"/></g>');
    expect({ parts: d.parts.length, left: d.left.map((l) => l.line) }).toEqual({ parts: 1, left: [1] });
  });
});
