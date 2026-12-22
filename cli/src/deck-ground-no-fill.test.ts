// What stands behind a slide's words is shown on their line and is not theirs: over a picture the line names the picture
// and its colour there, and a new slide whose lines are typed as another slide's show them gets no fill behind its
// title, in a layout that draws a picture and in one that draws a plain colour. A colour of the writer's own is a fill.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { masterPictureOn, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const DUSK = "14304A";
const words = { color: { rgb: "F4C95D" } } as const;

/** Four slides, the titles of the first two in a colour of their own, the second's layout on a dusk background. */
function kilnDeck(): Uint8Array {
  const slides: GSlide[] = [
    { layout: "Title and Content", pieces: [titleOf("Kiln log", words), contentOf(["Fired twice a week"])] },
    { layout: "Section Header", pieces: [titleOf("The first firing", words)] },
    { layout: "Title and Content", pieces: [titleOf("What cracked"), contentOf(["Two bowls and a lid"])] },
    { layout: "Title and Content", pieces: [titleOf("What held"), contentOf(["Every tile"])] },
  ];
  return partsRewritten(
    smallDeck("Kiln log", slides, [{ w: 60, h: 40, bands: ["7FA3B5"], disc: "2E5266" }]),
    (d) => d.masters.flatMap((m) => m.layouts).filter((l) => l.name === "Section Header").map((l) => l.part),
    (xml) => xml.replace(/<p:cSld([^>]*)>/u, `<p:cSld$1><p:bg><p:bgPr><a:solidFill><a:srgbClr val="${DUSK}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`),
  );
}

const titleLine = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8").split("\n").find((l) => / title\b/u.test(l)) ?? "";
/** The facts of slide n's title without its anchor and words. */
const factsOf = (file: string, n: number): string => titleLine(file, n).replace(/^\{\w+\} /u, "").replace(/: [^:]*$/u, "");

function added(file: string, layout: string, title: string): void {
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "${layout}"\n${title}: The second firing\n`);
}
const titleFill = (file: string, n: number): unknown => savedDeck(file).deck.slides[n - 1]?.pieces.find((p) => /^(?:title|ctrTitle)$/u.test(p.placeholder?.type ?? ""))?.fill;

describe("what is behind a title", () => {
  let file = "";
  beforeEach(async () => {
    file = written("Kiln.pptx", kilnDeck());
    expect((await ao("open", file)).exit).toBe(0);
  });

  it("is no fill of a new slide's title typed as another slide shows it", async () => {
    expect(factsOf(file, 2)).toContain(`words F4C95D on ${DUSK}`);
    added(file, "Section Header", factsOf(file, 2));
    const saved = await ao("save", file);
    expect(saved).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain("filled with");
    expect(titleFill(file, 3)).toBe("inherited");
  });

  it("is none in a new deck of that look, whose lines are typed from the old one's", async () => {
    const like = freeFile("Glaze.pptx");
    expect((await ao("new", like, "--like", file)).exit).toBe(0);
    writeFileSync(join(`${like}.ao`, "slides", "01.md"), `# slide · layout "Divider"\n${factsOf(file, 2)}: Glazes\n`);
    const saved = await ao("save", like);
    expect(saved).toMatchObject({ exit: 0 });
    expect(titleFill(like, 1)).toBe("inherited");
  });

  it("gives way to a fill where the line names another colour", async () => {
    added(file, "Section Header", factsOf(file, 2).replace(DUSK, "7A2E3A"));
    expect((await ao("save", file)).text).toContain("filled with 7A2E3A");
    expect(titleFill(file, 3)).toMatchObject({ rgb: "7A2E3A" });
  });
});

describe("a picture behind a title", () => {
  let file = "";
  beforeEach(async () => {
    file = written("Kiln.pptx", underPicture(kilnDeck()));
    expect((await ao("open", file)).exit).toBe(0);
  });

  it("is named on its line with its colour there", () => {
    expect(factsOf(file, 1)).toMatch(/words \S+ on a picture the master draws \([0-9A-F]{6} there\)/u);
  });

  it("is no fill of a new slide's title typed as shown, nor with its colour alone", async () => {
    const shown = factsOf(file, 1);
    const there = /\(([0-9A-F]{6}) there\)/u.exec(shown)?.[1] ?? "";
    added(file, "Title and Content", shown.replace(/on a picture .*? there\)/u, `on ${there}`));
    edit(file, 1, / title\b/u, (l) => l.replace(/words (\S+) on a picture .*? there\)/u, `words 7A2E3A on ${there}`));
    const saved = await ao("save", file);
    expect(saved).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain("filled with");
    expect([titleFill(file, 1), titleFill(file, 3)]).toEqual(["inherited", "inherited"]);
    expect(titleLine(file, 1)).toContain("words 7A2E3A on a picture the master draws");
  });
});

/** The deck with a picture its master draws under every slide's whole width, at the top. */
function underPicture(bytes: Uint8Array): Uint8Array {
  return partsRewritten(masterPictureOn(bytes), (d) => d.masters.map((m) => m.part), (xml) =>
    xml.replace(/(<p:pic>.*?<a:xfrm>).*?(<\/a:xfrm>)/su, '$1<a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/>$2'),
  );
}
