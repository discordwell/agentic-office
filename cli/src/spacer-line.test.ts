// A new line with no words, typed to space the text, is refused as the guide says spacing is written, and the refusal
// names the line beside it with the words that space it: the next line's [12 pt before], else the last's [12 pt after].
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const tides = (): string =>
  wordFile(
    "Quillhaven tide table.docx",
    [p("Quillhaven tide table"), p("High water is at noon.")].join(""),
  );

describe("an empty line typed as a spacer", () => {
  it("is refused, naming the next line with its space before", async () => {
    const file = tides();
    await runAo(["open", file], {});
    editBody(
      file,
      inserted("High water is at noon.", "Low water follows.", "⍽", "Boats leave at one."),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(
      /body\.md line 4: An empty line spaces nothing[^\n]*give body\.md line 5 its space: \[12 pt before\] Boats leave at one\./u,
    );
  });

  it("is refused, naming the line before it with its space after where none follows", async () => {
    const file = tides();
    await runAo(["open", file], {});
    editBody(file, inserted("High water is at noon.", "Low water follows.", "⍽"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(
      /give body\.md line 3 its space: \[12 pt after\] Low water follows\./u,
    );
  });
});
