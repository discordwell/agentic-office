// A list of its own beside a contract's clauses, which their paragraph style numbers: one typed "1." after other words,
// or bullets made numbers, looks as the document's lists do and never as a clause, whether the clauses read "Clause 1:"
// or "1."; a number typed right under a clause that goes on from its number is the next clause. The new items took the
// clauses' style and read "Clause 1:" beside the contract's own, and the bullets were refused for a tag nobody changed.
import { afterEach, describe, expect, it } from "vitest";
import { clause, contract, table } from "./testing/clauses.ts";
import { removeCopies } from "./testing/files.ts";
import { item, numbersOf, para, paragraphOf, savedWith, SAVES } from "./testing/lists.ts";

afterEach(removeCopies);

const CLAUSES = ["The mill is let.", "Rent falls due in May.", "Either side may end it."] as const;
const STEPS = ["Lift the latch", "Oil the hinge"] as const;
/** ao's own new file's bulleted list. */
const BULLETS = 1;

/** The contract: two clauses, `between`, and a clause, numbered in the form `number`. */
const lease = (between: string, number: string): string =>
  contract(
    "Mill lease.docx",
    [clause(CLAUSES[0]), clause(CLAUSES[1]), between, para("Kept as it is."), clause(CLAUSES[2])].join(""),
    number,
  );
const listParagraph = (words: string): string =>
  para(
    words,
    `<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${BULLETS}"/></w:numPr>`,
  );
/** The lines with each bullet's sign typed as the next number. */
const numbered = (lines: string[]): string[] => {
  let k = 0;
  return lines.map((l) => l.replace(/- ⟨•⟩ /gu, () => `${++k}. `));
};
const under = (words: string, ...now: string[]) => (lines: string[]) =>
  lines.flatMap((l) => (l.includes(words) ? [l, ...now] : [l]));

const FORMS = [
  ["Clause 1:", "Clause %1:"],
  ["1.", "%1."],
] as const;
describe.each(SAVES.flatMap((s) => FORMS.map(([shown, form]) => ({ ...s, shown, form }))))(
  "beside clauses numbered $shown, saved $how",
  ({ flags, form }) => {
    const own = (...ks: number[]): string[] => ks.map((k) => form.replace("%1", String(k)));
    const styles = (file: string): (string | null)[] => STEPS.map((w) => paragraphOf(file, w).style);

    it("a list typed after other words is a plain one from 1", async () => {
      const file = lease(para("In this order:"), form);
      await savedWith(file, flags, under("In this order", "1. Lift the latch", "2. Oil the hinge"));
      expect(await numbersOf(file, ...STEPS)).toEqual(["1.", "2."]);
      expect(await numbersOf(file, ...CLAUSES)).toEqual(own(1, 2, 3));
      expect(styles(file)).not.toContain("Clause");
    });

    it("bullets made numbers keep their own style", async () => {
      const file = lease([listParagraph(STEPS[0]), item(STEPS[1], BULLETS)].join(""), form);
      const was = styles(file);
      await savedWith(file, flags, (ls) => numbered(under("Rent falls", "In this order:")(ls)));
      expect(await numbersOf(file, ...STEPS)).toEqual(["1.", "2."]);
      expect(await numbersOf(file, ...CLAUSES)).toEqual(own(1, 2, 3));
      expect(styles(file)).toEqual(was);
    });

    it("bullets of a cell made numbers keep their own style", async () => {
      const file = lease(table([para("Gate"), STEPS.map((s) => item(s, BULLETS)).join("")]), form);
      await savedWith(file, flags, numbered);
      expect(styles(file)).toEqual([null, null]);
      expect(await numbersOf(file, ...CLAUSES)).toEqual(own(1, 2, 3));
    });

    it("a number that goes on from the clause over it is the next clause", async () => {
      const file = lease("", form);
      await savedWith(file, flags, under("Rent falls", "3. The gate is kept shut."));
      expect(await numbersOf(file, "The gate is kept shut.", ...CLAUSES)).toEqual(own(3, 1, 2, 4));
      expect(paragraphOf(file, "The gate is kept shut.")).toEqual({ style: "Clause", numId: null });
    });
  },
);

it("a List Bullet made a number beside many List Numbers is a List Number, under the tag its line shows", async () => {
  const styled = (style: string, words: string): string => para(words, `<w:pStyle w:val="${style}"/>`);
  const file = contract(
    "Mill lease.docx",
    [
      ...["Open the sluice", "Set the stones", "Weigh the flour"].map((w) => styled("ListNumber", w)),
      para("In this order:"),
      ...STEPS.map((w) => styled("ListBullet", w)),
    ].join(""),
  );
  await savedWith(file, [], (ls) => {
    expect(ls.filter((l) => l.includes("[List Bullet] - ⟨•⟩"))).toHaveLength(2);
    return numbered(ls);
  });
  expect(await numbersOf(file, ...STEPS, "Weigh the flour")).toEqual(["1.", "2.", "3."]);
  expect(STEPS.map((w) => paragraphOf(file, w).style)).toEqual(["ListNumber", "ListNumber"]);
});
