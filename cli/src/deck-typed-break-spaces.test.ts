// A line break typed as " ↵ " in a deck's title, bullet, table cell or notes: the spaces only set the sign apart as it
// is typed, so the next line starts at its first word. A break the slide has with its spaces stays as it is, also
// where other words of its line change, and so does an indent of several spaces.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { partsRewritten } from "./testing/decks.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Each paragraph with words of slide 2, its number left out, a break as "/", its spaces as they are. */
function shown(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const xml = partXml(opened.doc, "/ppt/slides/slide2.xml" as Parameters<typeof partXml>[1]);
  if (xml?.ok !== true) throw new Error("no slide 2");
  return [...xml.xml.text.matchAll(/<a:p>.*?<\/a:p>/gsu)]
    .map(([p]) =>
      [...p.matchAll(/<a:br(?:\/>|>)|<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "/").join(""),
    )
    .filter((t) => /[a-z]/u.test(t));
}

/** A new deck whose second slide holds a title and these lines. */
async function deckWith(title: string, ...lines: string[]): Promise<string> {
  const file = written("Slipway.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const slide = ['# slide · layout "Title and Content"', `title: ${title}`, ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides/02.md"), slide.join("\n"));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

async function put(file: string, from: string, to: string): Promise<void> {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  expect(text).toContain(from);
  writeFileSync(path, text.replace(from, to));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
}

describe("the spaces beside a line break typed in a deck", () => {
  it("are no part of a new slide's title and bullets", async () => {
    const file = await deckWith("The slipway ↵ opens at nine", "- **Bring a line** ↵ and a hook", "- Hours: ↵ nine to five");
    expect(shown(file)).toEqual([
      "The slipway/opens at nine",
      "Bring a line/and a hook",
      "Hours: /nine to five",
    ]);
  });

  it("are no part of a break typed into a line the slide has", async () => {
    const file = await deckWith("The slipway opens at nine", "- Bring a line");
    await put(file, "slipway opens", "slipway ↵ opens");
    expect(shown(file)[0]).toBe("The slipway/opens at nine");
  });

  it("stay where the slide has them, and where several set the next line in", async () => {
    const file = await deckWith("The slipway↵opens at nine", "- Bring a line↵   and a hook");
    expect(shown(file)).toEqual(["The slipway/opens at nine", "Bring a line/   and a hook"]);
    writeFileSync(
      file,
      partsRewritten(new Uint8Array(readFileSync(file)), (d) => d.slides.slice(1, 2).map((x) => x.part), (x) =>
        x.replace("The slipway<", "The slipway <").replace(">opens at nine", "> opens at nine"),
      ),
    );
    await ao("open", file, "--fresh");
    await put(file, "opens at nine", "opens at ten");
    expect(shown(file)[0]).toBe("The slipway / opens at ten");
  });
});

describe("a line break typed as the tag <br>", () => {
  it("is the ↵ of a new slide's lines and of a cell of a table that stands", async () => {
    const file = await deckWith("The slipway<br>opens at nine", "- Bring a line<br/>and a hook", "- Hours: <br /> nine to five");
    expect(shown(file)).toEqual(["The slipway/opens at nine", "Bring a line/and a hook", "Hours: /nine to five"]);
    const table = await deckWith("Berths", "table", "  | Berth | Boat |", "  | Three | Heron |");
    await put(table, "} Heron |", "} Heron<br>and tender |");
    expect(shown(table)).toContain("Heron/and tender");
  });

  it("stays the slide's words where the deck's own hold it", async () => {
    const file = await deckWith("The tag XX ends a line", "- One line");
    const xx = (x: string): string => x.replace("tag XX ends", "tag &lt;br&gt; ends");
    writeFileSync(file, partsRewritten(new Uint8Array(readFileSync(file)), (d) => d.slides.slice(1, 2).map((x) => x.part), xx));
    await ao("open", file, "--fresh");
    await put(file, "ends a line", "breaks a line");
    expect(shown(file)[0]).toBe("The tag &lt;br&gt; breaks a line");
  });
});
