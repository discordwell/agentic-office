import { describe, expect, it } from "vitest";
import { inPlaceOf, usual } from "./shelf.ts";

const PLAIN = { bold: false, italic: false, serif: false, fixed: false };

describe("the usual faces for the letters of the East", () => {
  it.each([
    ["sc", "Microsoft YaHei", "SimSun"],
    ["tc", "Microsoft JhengHei", "PMingLiU"],
    ["jp", "MS Gothic", "MS Mincho"],
    ["kr", "Malgun Gothic", "Batang"],
  ] as const)("are that region's own, without serifs and with: %s", (region, sans, serif) => {
    expect(usual(region, PLAIN)[0]).toBe(sans);
    expect(usual(region, { ...PLAIN, serif: true })[0]).toBe(serif);
  });
});

describe("a font known by its name alone", () => {
  it("is asked for by its own name first, then by faces of its kind for the letters", () => {
    const { families, style } = inPlaceOf("HeiseiMin-W3", "借主は");
    expect(families.slice(0, 2)).toEqual(["HeiseiMin-W3", "MS Mincho"]);
    expect(style.serif).toBe(true);
    expect(inPlaceOf("HeiseiKakuGo-W5", "借主は").families[1]).toBe("MS Gothic");
    expect(inPlaceOf("HYSMyeongJo-Medium", "임차인").families[1]).toBe("Batang");
    expect(inPlaceOf("STSong-Light", "这是").families[1]).toBe("SimSun");
  });
});
