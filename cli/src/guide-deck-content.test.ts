// What the deck guide and the skill tell a model about a deck's own look and the user's content. New content in a deck
// with slides draws only the deck's kinds of shape, a new diagram copying the deck's own; icons are for a new deck or
// one that draws them; body text keeps its placeholder's size; a chart keeps its released figures when others are
// withheld; what the room weighs stays on the slides; a footer and slide numbers are deck.md's lines; and what the
// request asks to keep is kept, said to look stale rather than dropped, with a reply that names no tool. Read from the
// guide of a new deck and from SKILL.md.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SKILL = readFileSync(
  join(import.meta.dirname, "../../plugin/skills/office/SKILL.md"),
  "utf8",
);

it("keeps a deck's own kinds of shape, icons and body size, a chart's released figures, and the argument on slides", async () => {
  const file = written("Deck.pptx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const text = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
  expect({
    shapes:
      /new content draws only the deck's kinds of shape, and a new diagram copies the deck's own/u.test(
        text,
      ),
    icons: /takes an `icon:`, in a new deck or one with icons/u.test(text),
    body: /Body text keeps its placeholder's size: fewer words fit it \(a table keeps its own\)/u.test(
      text,
    ),
    chart: /withheld figure is emptied and the chart kept/u.test(text),
    slides: /What the room must weigh to decide stays on the slides/u.test(text),
    order: /reading and drawing order, back to front/u.test(text),
  }).toEqual({ shapes: true, icons: true, body: true, chart: true, slides: true, order: true });
});

it("names the lines of deck.md that put a footer and slide numbers on every slide", async () => {
  const file = written("Skelder.pptx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], {});
  expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8")).toMatch(
    /deck\.md's `footer:` and `slide numbers:` put them on every slide; a new deck takes a footer\./u,
  );
});

it("keeps what the request asks to keep, saying it looks stale, and names no tool in the reply", () => {
  expect({
    keep: /not what it asks to keep: say it looks stale/u.test(SKILL),
    tool: /Say plainly what changed; name no tool\./u.test(SKILL),
  }).toEqual({ keep: true, tool: true });
});
