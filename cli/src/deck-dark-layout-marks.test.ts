// The numbers and bullets of a list on a new deck's dark layouts, its closing slide and its section slides, are in a
// colour that shows on that ground: 3 to 1 at least, what WCAG 2 asks of large text, at every level a list may have.
// The master's own marks are dark blue, which the dark blue ground swallowed. On white they stay as they are.
import { afterEach, describe, expect, it } from "vitest";
import { contrast } from "@agentic-office/service/core/checks";
import { removeCopies } from "./testing/files.ts";
import { layoutNamed, newDeck, partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

/** A theme slot's colour, by the master's colour map: tx2 is dk2, bg1 is lt1. */
function colourOf(theme: string, slot: string): string {
  const named: Readonly<Record<string, string>> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };
  const el = named[slot] ?? slot;
  return new RegExp(`<a:${el}><a:srgbClr val="([0-9A-F]{6})"`, "u").exec(theme)?.[1] ?? "";
}

/** The mark's theme slot at each level the content placeholder of `layout` sets, the master's where it sets none. */
function marksOf(file: string, layout: string): (string | undefined)[] {
  const place = /<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph [^>]*idx="1"\/>[\s\S]*?<\/p:sp>/u;
  const slot = /<a:buClr><a:schemeClr val="(\w+)"/u;
  const levels = (xml: string): Map<string, string> =>
    new Map([...xml.matchAll(/<a:(lvl\d)pPr[\s\S]*?<\/a:\1pPr>/gu)].map((m) => [m[1] ?? "", m[0]]));
  const own = levels(place.exec(layoutNamed(file, layout))?.[0] ?? "");
  const master = partOf(file, "/ppt/slideMasters/slideMaster1.xml");
  const body = levels(/<p:bodyStyle>[\s\S]*<\/p:bodyStyle>/u.exec(master)?.[0] ?? "");
  return [...own.keys()].map((l) => slot.exec(own.get(l) ?? "")?.[1] ?? slot.exec(body.get(l) ?? "")?.[1]);
}

const LIST = "content:\n  1. Dig the second pond\n  2. Move the bays\n  • Ask the neighbours";

describe("a list on a new deck's dark layouts", () => {
  it.each([
    ["Closing", 9],
    ["Section Header", 1],
  ])("has marks that show on the ground of %s", async (layout, levels) => {
    const { file } = await newDeck(`# slide · layout "${layout}"\ntitle: Two votes by May\n${LIST}`);
    const theme = partOf(file, "/ppt/theme/theme1.xml");
    const ground = /<p:bg><p:bgPr><a:solidFill><a:schemeClr val="(\w+)"/u.exec(layoutNamed(file, layout));
    const marks = marksOf(file, layout);
    expect({
      levels: marks.length,
      dim: marks.filter((m) => contrast(colourOf(theme, m ?? ""), colourOf(theme, ground?.[1] ?? "")) < 3),
    }).toEqual({ levels, dim: [] });
  });

  it("keeps the master's marks on a white layout", async () => {
    const { file } = await newDeck(`# slide · layout "Title and Content"\ntitle: The pond\n${LIST}`);
    expect(layoutNamed(file, "Title and Content")).not.toContain("<a:buClr>");
  });
});
