// A reference typed in one save of a piece of work, "clause 3" in a clause the work itself wrote, goes stale like any
// other when a later save moves the number it names: the receipt of that save says so, with what to write.
import { afterEach, expect, it } from "vitest";
import { inserted, removeCopies } from "./testing/files.ts";
import { left, next, para } from "./testing/untrue.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const head = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const mooring = (): string =>
  wordFile(
    "Mooring terms.docx",
    ["1. Berths", "2. Dues", "3. Winter"].flatMap((h) => [head(h), para(`This is about ${h.slice(3)}.`)]).join(""),
  );

it("a reference the work typed itself is named when a later save moves its number", async () => {
  const file = mooring();
  expect(await left(file, inserted("This is about Winter.", "# 4. Keys", "Keys come back as clause 3 asks."))).toEqual([]);
  const again = await next(file, inserted("This is about Berths.", "# 2. Ropes", "Each boat brings its own."), (lines) =>
    lines.map((l) => l.replace("2. Dues", "3. Dues").replace("3. Winter", "4. Winter").replace("4. Keys", "5. Keys")),
  );
  expect(again).toHaveLength(1);
  expect(again[0]).toMatch(
    /^body\.md line \d+ \("Keys come back as clause 3 asks\."\): "clause 3" names "Winter", which has another number now\. Write "clause 4" there\.$/u,
  );
});

it("one typed anew in the save that moves the number is the writer's", async () => {
  const file = mooring();
  await left(file, inserted("This is about Winter.", "# 4. Keys", "Keys come back as clause 3 asks."));
  const again = await next(file, inserted("This is about Berths.", "# 2. Ropes", "Each boat brings its own."), (lines) =>
    lines.map((l) =>
      l.replace("2. Dues", "3. Dues").replace("3. Winter", "4. Winter").replace("4. Keys", "5. Keys").replace("clause 3", "clause 4"),
    ),
  );
  expect(again).toEqual([]);
});
