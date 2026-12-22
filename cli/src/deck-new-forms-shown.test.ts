// A deck made from nothing shows the forms its content may take as lines ready to change, in theme.md under its layouts:
// written as they stand, each makes its slide with nothing refused, no ⚑ and no part of it empty. The deck shows them
// no more once it has slides.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const HEAD = "Content in the form it has";

it("a new deck shows its forms as lines that write as they stand", async () => {
  const file = written("Forms.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = (): string => readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const shown = theme().slice(theme().indexOf(HEAD)).trimEnd().split("\n").slice(1).join("\n");
  const forms = shown.split(/^[a-z][^:\n]*:$/mu).filter((f) => f.trim() !== "");
  for (const [i, form] of forms.entries())
    writeFileSync(
      join(`${file}.ao`, `slides/01${String.fromCodePoint(97 + i)}.md`),
      `# slide · layout "Title and Content"\ntitle: Form ${i + 1}\n${form.trim()}\n`,
    );
  const saved = await ao("save", file);
  expect({
    forms: forms.length,
    exit: saved.exit,
    faults: saved.text.split("\n").filter((l) => /^(?:- .*⚑|Not written|Slides this save|Slides in a row)/u.test(l)),
    after: theme().includes(HEAD),
  }).toEqual({ forms: 4, exit: 0, faults: [], after: false });
});
