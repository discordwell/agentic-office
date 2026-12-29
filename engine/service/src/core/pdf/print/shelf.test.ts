import { expect, test } from "vitest";
import { inPlaceOf } from "./shelf.ts";

test("a font that the file only names is asked for by its name, then by the usual faces of its region and kind", () => {
  for (const [name, words, next] of [
    ["HeiseiMin-W3", "借主は", "MS Mincho"],
    ["HeiseiKakuGo-W5", "借主は", "MS Gothic"],
    ["HYSMyeongJo-Medium", "임차인", "Batang"],
    ["STSong-Light", "这是", "SimSun"],
  ] as const)
    expect(inPlaceOf(name, words).families.slice(0, 2)).toEqual([name, next]);
});
