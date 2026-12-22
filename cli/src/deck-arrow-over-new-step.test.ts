// An arrow that joins two cards runs through a card put between them: the save names it with the way round and, where
// the new card is a step between the two, with the two arrows that go by way of it; both, once written, clear the fault.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

it("says what to write for an arrow over a step put between the two it joins", async () => {
  const { file } = await newDeck(
    '# slide · layout "Title Only"\ntitle: Three jobs\npieces · row\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled',
  );
  const path = slidePath(file, 2);
  const text = (): string => readFileSync(path, "utf8");
  const [wash, fill] = [...text().matchAll(/^ {2}\{([a-z0-9]+)\} rounded rectangle/gmu)].map((m) => m[1] ?? "");
  writeFileSync(path, text().replace(/^notes /mu, () => `arrow from {${wash}} to {${fill}}\nnotes `));
  expect((await ao("save", file)).exit).toBe(0);
  writeFileSync(path, text().replace(/^( +\{[a-z0-9]+\} Jars washed)$/mu, (l) => `${l}\n  rounded rectangle\n    **Rinse**\n    Jars rinsed`));
  const save = await ao("save", file);
  const said = /or, where \{([a-z0-9]+)\} is a step between the two, delete it and write `(arrow from [^`]+)` and `(arrow from [^`]+)`/u.exec(save.text);
  expect(said, save.text).not.toBeNull();
  const [, rinse = "", one = "", two = ""] = said ?? [];
  expect([one, two]).toEqual([`arrow from {${wash}} to {${rinse}}`, `arrow from {${rinse}} to {${fill}}`]);
  writeFileSync(path, text().replace(/^ *\{[a-z0-9]+\} arrow from .*$/mu, () => `${one}\n${two}`));
  const last = await ao("save", file);
  expect(last.exit, last.text).toBe(0);
  expect(last.text).not.toContain("runs through");
  expect(text().match(/\} arrow from /gu)).toHaveLength(2);
});
