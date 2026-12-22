// A new deck's cover title of two lines whose second is one word: its line and the receipt offer the ↵ (a line break)
// that gives two even lines, with no ⚑, and with that one edit the offer is gone. In every starter theme.
import { readFileSync } from "node:fs";
import { DECK_THEMES } from "@agentic-office/contracts";
import { pptxStarter } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Seven words whose last line is one word on every starter's cover. */
const TITLE = "How we cut delivery times in half";
const OFFER = /a ↵ before "([^"]+)" would even its two lines/u;

/** The cover's `label` line with `words` in place of what it holds. */
const fill = (file: string, label: string, words: string): void => {
  edit(
    file,
    1,
    new RegExp(`^\\{[a-z0-9]+\\} ${label} · `, "u"),
    (l) => `${l.replace(/:.*$/u, "")}: ${words}`,
  );
};

describe("a new deck's cover title whose last line is one word", () => {
  it.each(DECK_THEMES)(
    "in the %s theme is offered the ↵ that evens its lines, with no ⚑, and written so it is offered none",
    async (theme) => {
      const file = written("Cover.pptx", pptxStarter(theme));
      await ao("open", file);
      fill(file, "kicker", "Operations review");
      fill(file, "subtitle", "Director of Operations");
      fill(file, "title", TITLE);
      const first = await ao("save", file);
      const made = readFileSync(slidePath(file, 1), "utf8");
      const word = OFFER.exec(made)?.[1] ?? "none";
      const even = TITLE.replace(` ${word}`, `↵${word}`);
      // The one edit: the title's words, which print on a line of their own.
      edit(file, 1, new RegExp(`^ {2}\\{[a-z0-9]+\\} ${TITLE}$`, "u"), (l) =>
        l.replace(TITLE, even),
      );
      const after = await ao("save", file);
      expect({
        told: /^Titles whose second line is one word.*\n- slides\/01-\w+\.md line \d+ \{\w+\} title: a ↵ before /mu.test(first.text),
        asked: /⚑ title/u.test(made),
        oneBreak: even.includes("↵"),
        written: /^Saved Cover\.pptx: 1 change written\./mu.test(after.text),
        saved: after.exit,
        after: /⚑ title|a ↵ before /u.test(readFileSync(slidePath(file, 1), "utf8")),
        faults: /No fault new since ao open is left in the file\./u.test(after.text),
      }).toEqual({
        told: true,
        asked: false,
        oneBreak: true,
        written: true,
        saved: 0,
        after: false,
        faults: true,
      });
    },
  );
});
