// A new deck's cover title whose last line is one word: its ⚑ names the title written with a ↵ (a line break) that
// gives balanced lines, so one edit fixes it, and with that edit the save names no fault. In every starter theme.
// Expected values are the rule's: the ⚑ there, its ↵ standing for one of the title's spaces, none after the edit.
import { readFileSync } from "node:fs";
import { DECK_THEMES } from "@agentic-office/contracts";
import { pptxStarter } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Seven words whose last line is one word on every starter's cover. */
const TITLE = "How we cut delivery times in half";
const FLAG =
  /⚑ title's last line is one word, "([^"]+)": "([^"]+)" \(↵ a line break\) gives balanced lines/u;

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
    "in the %s theme is named with the ↵ that balances its lines, and written so it is no fault",
    async (theme) => {
      const file = written("Cover.pptx", pptxStarter(theme));
      await ao("open", file);
      fill(file, "kicker", "Operations review");
      fill(file, "subtitle", "Director of Operations");
      fill(file, "title", TITLE);
      await ao("save", file);
      const m = FLAG.exec(readFileSync(slidePath(file, 1), "utf8"));
      const even = m?.[2] ?? "";
      // The one edit: the title's words, which print on their own line under its ⚑, written as the ⚑ names them.
      edit(file, 1, new RegExp(`^ {2}\\{[a-z0-9]+\\} ${TITLE}$`, "u"), (l) =>
        l.replace(TITLE, even),
      );
      const after = await ao("save", file);
      expect({
        alone: m?.[1],
        oneBreak: even.split("↵").length === 2 && even.replace("↵", " ") === TITLE,
        written: /^Saved Cover\.pptx: 1 change written\./mu.test(after.text),
        saved: after.exit,
        flagged: /⚑ title/u.test(readFileSync(slidePath(file, 1), "utf8")),
        faults: /No fault new since ao open is left in the file\./u.test(after.text),
      }).toEqual({
        alone: "half",
        oneBreak: true,
        written: true,
        saved: 0,
        flagged: false,
        faults: true,
      });
    },
  );
});
