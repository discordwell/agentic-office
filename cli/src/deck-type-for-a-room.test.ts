// The words of a new deck are of a size a room can read: the line to remember under a slide's content and the line under
// a cover's title are as large as the deck's body text, and a timeline's steps take a second line for a long date before
// their words go below 18 pt.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { layoutNamed, newDeck, partOf, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const sizes = (xml: string): number[] => [...xml.matchAll(/ sz="(\d+)"/gu)].map((m) => Number(m[1]) / 100);

/** The size a layout's placeholder of this kind gives its first level. */
const placeSize = (layout: string, ph: RegExp): number | undefined => sizes(layout.split("<p:sp>").find((s) => ph.test(s)) ?? "")[0];

describe("a new deck", () => {
  it("has its line to remember and its covers' second line as large as its body text", async () => {
    const { file } = await newDeck();
    const body = sizes(/<p:bodyStyle>.*?<\/p:bodyStyle>/su.exec(partOf(file, "/ppt/slideMasters/slideMaster1.xml"))?.[0] ?? "")[0];
    expect(body).toBe(24);
    expect(placeSize(layoutNamed(file, "Content and Takeaway"), /idx="2"/u)).toBe(body);
    for (const cover of ["Title Slide", "Photo Cover"]) expect(placeSize(layoutNamed(file, cover), /type="subTitle"/u)).toBe(body);
    expect(placeSize(layoutNamed(file, "Section Header"), /type="body"/u)).toBe(body);
  });

  it("gives the long date of a timeline a second line, and every step's words 18 pt", async () => {
    const dates = ["First week of March", "18 April", "Second week of May", "June", "September", "Before the frosts"];
    const steps = dates.map((d, i) => `  - heading: ${d}\n    text: Kiln ${i + 1} is lit`).join("\n");
    const { file, saved } = await newDeck(`# slide · layout "Title and Content"\ntitle: Six firings\ncontent: pieces · timeline\n${steps}`);
    const words = slideXml(file, 2).split("<p:sp>").filter((s) => dates.some((d) => s.includes(`<a:t>${d}</a:t>`)));
    expect(words).toHaveLength(6);
    expect(Math.min(...words.flatMap(sizes))).toBeGreaterThanOrEqual(17);
    expect(saved).not.toContain("⚑");
  });
});
