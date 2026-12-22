// A picture for every slide typed in deck.md or theme.md is refused with the lines master.md takes, which then work as
// they are.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, describe, expect, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

afterAll(removeCopies);

const read = (file: string, name: string): string => readFileSync(join(`${file}.ao`, name), "utf8");
const pictures = (file: string): (string | null)[] =>
  savedDeck(file).deck.masters.flatMap((m) => m.shapes.filter((p) => p.kind === "picture").map((p) => p.alt));

async function deck(): Promise<string> {
  const file = await deckOf("depot.pptx", [pointSlide("Van routes"), pointSlide("Depot hours")]);
  writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
  return file;
}
/** `text` put above the first `##` of master.md. */
const onMasters = (file: string, text: string): void =>
  writeFileSync(join(`${file}.ao`, "master.md"), read(file, "master.md").replace(/^## /mu, () => `${text}\n\n## `));

describe.each(["deck.md", "theme.md"])("a picture typed in %s", (name) => {
  test("is refused with its own lines for master.md, which put it on every slide", async () => {
    const file = await deck();
    writeFileSync(
      join(`${file}.ao`, name),
      `${read(file, name)}picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png\n  alt: Depot logo\n`,
    );
    const saved = await ao("save", file);
    expect(saved).toMatchObject({ exit: 1 });
    // One refusal, not one for each line.
    expect(saved.text.match(/^- .*read only|^- .*is ao's own|^- .*master\.md, above/gmu)).toHaveLength(1);
    const [, line = "", alt = ""] =
      /master\.md, above its first `##`: write `(picture · .*?)` there, with `( {2}alt: .*?)` under it/u.exec(saved.text) ?? [];
    expect([line, alt]).toEqual(["picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png", "  alt: Depot logo"]);
    onMasters(file, `${line}\n${alt}`);
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    expect(pictures(file)).toEqual(["Depot logo"]);
  });

  test("with no box takes the place master.md's example gives, and its image file", async () => {
    const file = await deck();
    writeFileSync(join(`${file}.ao`, name), `${read(file, name)}logo: logo.png\n`);
    const example = /`picture · (x .*?): logo\.png`/u.exec(read(file, "master.md"))?.[1] ?? "none";
    expect((await ao("save", file)).text).toContain(
      `write \`picture · ${example}: logo.png\` there, with its \`alt:\` under it`,
    );
  });
});
