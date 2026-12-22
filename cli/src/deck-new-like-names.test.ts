// A new deck in the look of another names each of its layouts apart, as a slide's file names its layout by name alone:
// where two layouts of the other deck share a name, or a kind of slide it drew by hand has the name of one of them, a
// slide on each is made on that one.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { layoutOf } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterAll(removeCopies);

const page = (title: string): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf(["Oars", "Rope"])] });

/** The new deck's layouts by name, each with its places, as theme.md lists them. */
async function made(name: string, from: Uint8Array): Promise<{ readonly file: string; readonly layouts: Map<string, string> }> {
  const file = freeFile(`${name}.pptx`);
  expect(await ao("new", file, "--like", written(`${name} old.pptx`, from))).toMatchObject({ exit: 0 });
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  return { file, layouts: new Map([...theme.matchAll(/^- "([^"]*)": ([^·\n]*)/gmu)].map((m) => [m[1] ?? "", (m[2] ?? "").trim()])) };
}

/** A slide on `layout` with a line for each of its places, saved; the layout it stands on in the file. */
async function onLayout(file: string, layout: string, places: string): Promise<string | undefined> {
  const lines = places.split(", ").map((p) => `${p}: Four new oars`);
  writeFileSync(join(`${file}.ao`, "slides", "01.md"), `# slide · layout "${layout}"\n${lines.join("\n")}\n`);
  expect((await ao("save", file)).text).not.toContain("ot written");
  const { deck } = savedDeck(file);
  return deck.slides[0] === undefined ? undefined : layoutOf(deck, deck.slides[0])?.name;
}

test("two layouts of the other deck with one name have two in the new one", async () => {
  const twins = partsRewritten(
    smallDeck("Oars", [page("What we have"), page("What we lack")]),
    (d) => d.masters.flatMap((m) => m.layouts.filter((l) => l.name === "Two Content").map((l) => l.part)),
    (xml) => xml.replace('name="Two Content"', 'name="title and content"'),
  );
  const { file, layouts } = await made("Oars", twins);
  expect(layouts.get("Title and Content")).toBe("title, content");
  expect(layouts.get("title and content 2")).toBe("title, left, right");
  expect(await onLayout(file, "title and content 2", "title, left, right")).toBe("title and content 2");
});

test("a kind of slide drawn by hand keeps its name beside the other deck's layout of that name", async () => {
  const words = (name: string, y: number, size: number, text: string): GPiece => ({ kind: "shape", name, textBox: true, box: box(1, y, 9, 1.2), body: { paras: [{ runs: [{ text, size, bold: true }] }] } });
  const cover: GSlide = { layout: "Blank", pieces: [{ kind: "shape", name: "Band", box: box(0, 0, 13.333, 2), fill: { rgb: "7A2E3A" } }, words("Head", 2.6, 44, "The boathouse in spring"), words("Under", 4.2, 20, "Oars, ropes and paint")] };
  const { file, layouts } = await made("Boathouse", smallDeck("Boathouse", [cover, page("What we have"), page("What we lack"), page("What it costs")]));
  expect(layouts.get("Title slide")).toBe("title, subtitle");
  expect(layouts.get("Title Slide 2")).toBe("title, subtitle");
  expect(layouts.has("Title Slide")).toBe(false);
  expect(await onLayout(file, "Title slide", "title, subtitle")).toBe("Title slide");
});
