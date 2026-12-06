// The icon set through core/icons: every Lucide icon draws inside its 24 grid as well-formed DrawingML, a few drawn
// against Lucide's own SVG worked by hand, and the words a deck needs find the icons Lucide names or tags for them.
import { describe, expect, test } from "vitest";
import { tokenizeXml } from "../xml/index.ts";
import { findIcons, iconGeometry, iconStroke, resolveIcon } from "./index.ts";
import table from "./lucide.generated.json" with { type: "json" };

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const names = Object.keys(table.paths);
const tags: Readonly<Record<string, string>> = table.tags;
const tagsOf = (name: string): readonly string[] => tags[name]?.split(", ") ?? [];

/** The geometry's path children as "moveTo 2200 1200", one per command, its points in order. */
function commands(xml: string): string[] {
  return [...xml.matchAll(/<a:(moveTo|lnTo|cubicBezTo)>(.*?)<\/a:\1>|<a:(close)\/>/gu)].map((m) =>
    [
      m[1] ?? m[3],
      ...[...(m[2] ?? "").matchAll(/x="(-?\d+)" y="(-?\d+)"/gu)].flatMap((p) => [p[1], p[2]]),
    ].join(" "),
  );
}

describe("every icon", () => {
  test("draws inside Lucide's 24 grid, 0 to 2400, as well-formed XML that starts each subpath with a move", () => {
    let drawn = 0;
    for (const name of names) {
      const xml = iconGeometry("a:", name) ?? "";
      const parsed = tokenizeXml(`<a:r xmlns:a="${A}">${xml}</a:r>`);
      const values = [...xml.matchAll(/ [xy]="(-?\d+)"/gu)].map((m) => Number(m[1]));
      const outside = values.filter((v) => v < 0 || v > 2400);
      const body = /fill="none">(.*)<\/a:path>/u.exec(xml)?.[1] ?? "";
      const starts = body.split("<a:close/>").filter((part) => part !== "");
      expect([name, parsed.ok, values.length > 0, outside]).toEqual([name, true, true, []]);
      expect([name, starts.every((part) => part.startsWith("<a:moveTo>"))]).toEqual([name, true]);
      drawn++;
    }
    expect([drawn, drawn > 2000]).toEqual([names.length, true]);
  });

  test("Lucide's older names draw their icon, and a name Lucide lacks draws nothing", () => {
    for (const [older, name] of Object.entries(table.aliases))
      expect([older, iconGeometry("a:", older)]).toEqual([older, iconGeometry("a:", name)]);
    expect(iconGeometry("a:", "no-such-icon")).toBeNull();
  });
});

describe("an icon drawn as Lucide's SVG says", () => {
  test("check, the path M20 6 9 17l-5-5: a move and two lines", () => {
    expect(commands(iconGeometry("a:", "check") ?? "")).toEqual([
      "moveTo 2000 600",
      "lnTo 900 1700",
      "lnTo 400 1200",
    ]);
  });

  test("circle, r 10 about (12,12): four quarter Beziers with handles 10 x 0.5523 long, closed", () => {
    expect(commands(iconGeometry("a:", "circle") ?? "")).toEqual([
      "moveTo 2200 1200",
      "cubicBezTo 2200 1752 1752 2200 1200 2200",
      "cubicBezTo 648 2200 200 1752 200 1200",
      "cubicBezTo 200 648 648 200 1200 200",
      "cubicBezTo 1752 200 2200 648 2200 1200",
      "close",
    ]);
  });

  test("a dot Lucide fills, r 0.5 at (17.5,5.5) in chart-quadrant, is stroked over its centre too", () => {
    // PowerPoint leaves open the inside of a circle narrower than its stroke; a line of .01 at the centre closes it.
    expect(commands(iconGeometry("a:", "chart-quadrant") ?? "")).toEqual(
      expect.arrayContaining(["moveTo 1800 550", "moveTo 1750 550", "lnTo 1751 550"]),
    );
  });

  test("the geometry is one unfilled path in a 2400 square, in the prefix asked for", () => {
    const xml = iconGeometry("", "minus") ?? "";
    expect(xml).toMatch(
      /^<custGeom><avLst\/><gdLst\/><ahLst\/><cxnLst\/><rect l="0" t="0" r="r" b="b"\/>/u,
    );
    expect(xml).toContain(
      '<pathLst><path w="2400" h="2400" fill="none"><moveTo><pt x="500" y="1200"/>',
    );
    expect(tokenizeXml(`<r xmlns="${A}">${xml}</r>`).ok).toBe(true);
  });

  test("the stroke is Lucide's 2 on 24: a twelfth of the size, in whole EMU", () => {
    expect([iconStroke(240_000), iconStroke(457_200), iconStroke(100)]).toEqual([
      20_000, 38_100, 8,
    ]);
  });
});

describe("the words a deck needs", () => {
  test("an icon's own name is exact, however it is written", () => {
    const exact = [
      ["wifi", "wifi"],
      ["tablet", "tablet"],
      ["languages", "languages"],
      ["clock", "clock"],
      ["shield", "shield"],
      ["calendar", "calendar"],
      ["check", "check"],
      ["Shield Check", "shield-check"],
      ["ShieldCheck", "shield-check"],
      ["alert-triangle", "triangle-exclamation-point"],
    ] as const;
    for (const [word, name] of exact)
      expect([word, resolveIcon(word)?.name, resolveIcon(word)?.exact]).toEqual([word, name, true]);
  });

  test("a word that is no name finds an icon Lucide names or tags for it, with others beside it", () => {
    const fits: Readonly<Record<string, readonly string[]>> = {
      money: [
        "banknote",
        "wallet",
        "dollar-sign",
        "circle-dollar-sign",
        "piggy-bank",
        "coins",
        "hand-coins",
      ],
      dollar: ["dollar-sign", "circle-dollar-sign", "badge-dollar-sign"],
      alert: [
        "triangle-exclamation-point",
        "circle-exclamation-point",
        "octagon-exclamation-point",
      ],
      warning: ["triangle-exclamation-point", "circle-exclamation-point", "exclamation-mark"],
      language: ["languages"],
    };
    for (const [word, good] of Object.entries(fits)) {
      const got = resolveIcon(word);
      const said = [got?.name ?? "", ...tagsOf(got?.name ?? "")].join(" ");
      expect([word, good.includes(got?.name ?? ""), got?.exact, said.includes(word)]).toEqual([
        word,
        true,
        false,
        true,
      ]);
      expect([word, (got?.others.length ?? 0) > 0]).toEqual([word, true]);
    }
  });

  test("findIcons puts the exact name first, keeps to its limit, and every icon it gives holds the word", () => {
    const found = findIcons("shield", 6);
    expect(found[0]).toBe("shield");
    expect(found.length).toBe(6);
    for (const name of found)
      expect([name, `${name} ${tagsOf(name).join(" ")}`.includes("shield")]).toEqual([name, true]);
  });

  test("nothing to match finds nothing", () => {
    expect([findIcons("", 5), findIcons("!", 5), resolveIcon("zzqxv")]).toEqual([[], [], null]);
  });
});
