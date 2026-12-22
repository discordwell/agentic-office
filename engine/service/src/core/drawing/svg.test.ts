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

  it("fits a drawing or a symbol of its own area in the box it is given, as sets of icons are drawn", () => {
    const d = drawn(
      '<symbol id="mast" viewBox="0 0 24 24"><rect x="0" y="0" width="12" height="24"/></symbol>',
      '<use href="#mast" x="100" y="10" width="48" height="48"/>',
      '<svg x="200" y="10" width="96" height="48" viewBox="0 0 24 24"><rect x="0" y="0" width="12" height="24"/></svg>',
      '<svg x="300" y="10"><rect x="5" y="5" width="12" height="24"/></svg>',
    );
    expect(d.parts.map(told)).toEqual([
      ["preset", 100, 10, 24, 48, 0],
      ["preset", 224, 10, 24, 48, 0],
      ["preset", 305, 15, 12, 24, 0],
    ]);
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

describe("an outline PowerPoint has a shape for", () => {
  /** Each part's preset, adjusts, box and turn; a freeform's kind alone. */
  const presets = (d: Drawing): unknown =>
    d.parts.map((p) => {
      if (p.kind !== "shape" || p.geometry.kind !== "preset") return p.kind === "shape" ? p.geometry.kind : p.kind;
      return [p.geometry.prst, (p.geometry.adj ?? []).map(round), ...[p.at.x, p.at.y, p.at.w, p.at.h, p.at.turn].map(round)];
    });

  it("is that shape, whichever corner it is typed from and whichever way round", () => {
    const d = drawn(
      '<path d="M10 10 H 110 V 60 H 10 Z"/>',
      '<polygon points="100,0 200,40 100,80 0,40"/>',
      '<polygon points="0,60 60,60 20,0"/>',
      '<polygon points="0,0 80,0 100,25 80,50 0,50"/>',
      '<path d="M 0 0 L 20 25 L 0 50 L 80 50 L 100 25 L 80 0 Z"/>',
      '<polygon points="0,15 70,15 70,0 100,30 70,60 70,45 0,45"/>',
    );
    expect(presets(d)).toEqual([
      ["rect", [], 10, 10, 100, 50, 0],
      ["diamond", [], 0, 0, 200, 80, 0],
      ["triangle", [0.33], 0, 0, 60, 60, 0],
      ["homePlate", [0.4], 0, 0, 100, 50, 0],
      ["chevron", [0.4], 0, 0, 100, 50, 0],
      ["rightArrow", [0.5, 0.5], 0, 0, 100, 60, 0],
    ]);
  });

  it("is turned where it points another way, about the box it was typed in", () => {
    const d = drawn(
      '<polygon points="0,0 80,0 40,30"/>',
      '<polygon points="15,100 15,30 0,30 30,0 60,30 45,30 45,100"/>',
      '<polygon points="100,0 20,0 0,25 20,50 100,50"/>',
    );
    expect(presets(d)).toEqual([
      ["triangle", [0.5], 0, 0, 80, 30, 180],
      ["rightArrow", [0.5, 0.5], -20, 20, 100, 60, 270],
      ["homePlate", [0.4], 0, 0, 100, 50, 180],
    ]);
  });

  it("stays a freeform where its words have no room in that shape, or no shape has its corners", () => {
    const d = drawn(
      '<polygon points="100,0 200,40 100,80 0,40"/>',
      '<text x="100" y="45" font-size="14" text-anchor="middle">Is it open?</text>',
      '<polygon points="100,100 200,140 100,180 0,140"/>',
      '<text x="100" y="145" font-size="14" text-anchor="middle">Is the upper gate open?</text>',
      '<polygon points="0,0 80,5 90,50 10,60"/>',
    );
    expect(presets(d)).toEqual([["diamond", [], 0, 0, 200, 80, 0], "path", "path"]);
  });
});

describe("a line whose dashes fall where they mean something", () => {
  const RING = '<circle cx="100" cy="100" r="80" fill="none" stroke="accent3" stroke-width="20"/>';
  const arcs = (d: Drawing): unknown =>
    d.parts.flatMap((p) => (p.kind === "shape" && p.geometry.kind === "arc" ? [[p.geometry.from, p.geometry.to].map((x) => Math.round(x))] : []));
  /** The lengths typed for a share of a circle of 80: what is drawn, and the whole way round. */
  const way = 2 * Math.PI * 80;

  it("is an arc from where it starts to its share of the ring, however the share is typed", () => {
    const d = drawn(
      RING,
      `<circle cx="100" cy="100" r="80" fill="none" stroke="accent1" stroke-width="20" stroke-dasharray="${way * 0.62} ${way}" transform="rotate(-90 100 100)"/>`,
      `<circle cx="100" cy="100" r="80" fill="none" stroke="accent1" stroke-width="20" stroke-dasharray="${way * 0.62} ${way * 0.38}" stroke-dashoffset="${way / 4}"/>`,
      '<circle cx="100" cy="100" r="80" fill="none" stroke="accent1" stroke-width="20" pathLength="100" stroke-dasharray="62 38" stroke-dashoffset="25"/>',
      '<path d="M 100 20 A 80 80 0 1 1 45.2 158.3" fill="none" stroke="accent1" stroke-width="20"/>',
      '<path d="M 45.2 158.3 A 80 80 0 1 0 100 20" fill="none" stroke="accent1" stroke-width="20"/>',
    );
    expect(arcs(d)).toEqual(Array.from({ length: 5 }, () => [270, 133]));
    expect(d.parts.map(told).slice(1)).toEqual(Array.from({ length: 5 }, () => ["arc", 20, 20, 160, 160, 0]));
  });

  it("leaves the words in the middle to the ring under the arc", () => {
    const d = drawn(
      RING,
      `<circle cx="100" cy="100" r="80" fill="none" stroke="accent1" stroke-width="20" stroke-dasharray="${way / 2} ${way}"/>`,
      '<text x="100" y="110" font-size="30" text-anchor="middle">50%</text>',
    );
    expect(d.parts.map((p) => (p.kind === "shape" ? [p.geometry.kind, p.words.length] : p.kind))).toEqual([["preset", 1], ["arc", 0]]);
  });

  it("is one shape of twelve stretches for a wheel in twelve parts, and a whole ring where all of it is drawn", () => {
    const d = drawn(
      `<circle cx="100" cy="100" r="80" fill="none" stroke="accent1" stroke-width="20" stroke-dasharray="${way / 12 - 4} 4"/>`,
      `<circle cx="100" cy="100" r="80" fill="none" stroke="accent1" stroke-width="20" stroke-dasharray="${way} ${way}"/>`,
    );
    const starts = d.parts.map((p) => (p.kind === "shape" && p.geometry.kind === "path" ? p.geometry.segments.filter((s) => s[0] === "M").length : null));
    expect(starts).toEqual([12, null]);
    expect(d.parts.map((p) => (p.kind === "shape" ? p.stroke?.dash : null))).toEqual([[], []]);
  });

  it("stays the line's own look where its dashes are short", () => {
    const d = drawn(
      '<circle cx="100" cy="100" r="80" fill="none" stroke="accent1" stroke-width="1.5" stroke-dasharray="6 4"/>',
      '<line x1="0" y1="0" x2="30" y2="0" stroke="accent1" stroke-width="3" stroke-dasharray="9 6"/>',
      '<path d="M 0 0 C 0 40 60 40 60 0" fill="none" stroke="accent1" stroke-width="2" stroke-dasharray="4" marker-end="url(#h)"/>',
    );
    expect(d.parts.map((p) => (p.kind === "shape" ? [p.geometry.kind, p.stroke?.dash] : null))).toEqual([
      ["preset", [6, 4]],
      ["line", [9, 6]],
      ["path", [4]],
    ]);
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
