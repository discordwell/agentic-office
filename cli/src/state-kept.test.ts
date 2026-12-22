// The state a save leaves in the folder holds what the next command reads and nothing of the turn that wrote it: no
// words of the document and no figure of its receipt, so no save can leave a state the next command cannot read. A
// state an older ao left, which holds its last turn, is read whatever that turn's record says.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { sealedText, unsealedText } from "@agentic-office/host/sealed";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { slidePath } from "./testing/deck-folder.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const stateOf = (file: string): string => join(`${file}.ao`, ".state", "sidecar.json");
const held = (file: string): Record<string, unknown> =>
  JSON.parse(unsealedText(readFileSync(stateOf(file)))) as Record<string, unknown>;

const FILES: readonly [string, () => string, (file: string, to: string) => void][] = [
  [
    "deck",
    () => written("Kiln.pptx", smallDeck("Kiln", [{ layout: "Blank", pieces: [boxOf("TextBox 1", 1, "Raku quern")] }])),
    (file, to) => {
      const path = slidePath(file, 1);
      writeFileSync(path, readFileSync(path, "utf8").replace(/: Raku .*$/mu, `: ${to}`));
    },
  ],
  [
    "Word file",
    () => wordFile("Kiln.docx", "<w:p><w:r><w:t>Raku quern</w:t></w:r></w:p>"),
    (file, to) => editBody(file, (lines) => lines.map((l) => l.replace(/Raku .*$/u, to))),
  ],
];

it.each(FILES)("leaves no words of a %s in the state a save writes", async (_, make, edit) => {
  const file = make();
  await runAo(["open", file], {});
  edit(file, "Raku saggar");
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const state = held(file);
  expect(JSON.stringify(state)).not.toMatch(/Raku|saggar/u);
  expect(Object.keys(state).sort()).toEqual(["anchors", "carried", "closed", "next", "proposals", "schema", "stamps"]);
});

it.each(FILES)("saves a %s whose state holds an older turn with a figure no ao can read", async (_, make, edit) => {
  const file = make();
  await runAo(["open", file], {});
  const turn = { turn: "turn-1", terminal: "done", statement: { flag: { by: 1427870.4 } } };
  writeFileSync(stateOf(file), sealedText(JSON.stringify({ ...held(file), closed: turn, proposals: [turn] })));
  edit(file, "Raku saggar");
  const saved = await runAo(["save", file], {});
  expect(saved.text).toMatch(/^Saved Kiln\.\w+: 1 change/u);
  expect(saved.exit).toBe(0);
});
