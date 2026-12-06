// The render check's rules: which base page holds the first edited block, and which pages before it a
// draft changed, kept only when a second render of both sides shows it too, less what the page count explains.
import type { RenderedPages } from "@agentic-office/contracts/render";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { comparePages, firstEditedPage, type PlacedBlock } from "./index.ts";

const a = (s: string): AnchorId => s as AnchorId;
const block = (anchor: string, text: string, scope: StoryScope = "body"): PlacedBlock => ({
  anchor: a(anchor),
  scope,
  text,
});

// Three pages: a footer line on each, and paragraph c starting at the foot of page 1 and running onto page 2.
const PAGES = [
  [
    "Supply agreement",
    "The supplier delivers the goods each month.",
    "The parties agree that",
    "Page 1 of 3",
  ],
  [
    "the terms below apply to every order placed under it.",
    "Payment is due thirty days after delivery.",
    "Page 2 of 3",
  ],
  ["Either party may end this agreement on notice.", "Page 3 of 3"],
];
const BASE = [
  block("t", "Supply agreement"),
  block("a", "The supplier delivers the goods each month."),
  block("c", "The parties agree that the terms below apply to every order placed under it."),
  block("p", "Payment is due thirty days after delivery."),
  block("e", "Either party may end this agreement on notice."),
];
const order = (anchors: string): Pick<PlacedBlock, "anchor" | "scope">[] =>
  anchors.split("").map((x) => ({ anchor: a(x), scope: "body" }));

describe("firstEditedPage", () => {
  test("gives the base page of an edited block", () => {
    expect(firstEditedPage(PAGES, { base: BASE, draft: order("tacpe"), edited: [a("p")] })).toBe(2);
    expect(firstEditedPage(PAGES, { base: BASE, draft: order("tacpe"), edited: [a("e")] })).toBe(3);
  });

  test("gives the page where a block's text starts, for one that starts at the foot of a page", () => {
    expect(firstEditedPage(PAGES, { base: BASE, draft: order("tacpe"), edited: [a("c")] })).toBe(1);
  });

  test("finds a block whose match text starts with a token by the words after it", () => {
    const base = BASE.map((b) =>
      b.anchor === a("p")
        ? block("p", "⟦column break⟧Payment is due thirty days after delivery.")
        : b,
    );
    expect(firstEditedPage(PAGES, { base, draft: order("tacpe"), edited: [a("p")] })).toBe(2);
  });

  test("gives an inserted block the page of the block before it in the draft", () => {
    expect(firstEditedPage(PAGES, { base: BASE, draft: order("tacpxe"), edited: [a("x")] })).toBe(
      2,
    );
  });

  test("gives the earliest page of several edited blocks", () => {
    expect(
      firstEditedPage(PAGES, { base: BASE, draft: order("tacpe"), edited: [a("e"), a("p")] }),
    ).toBe(2);
  });

  test("gives page 1 for an edited block outside the body", () => {
    const base = [...BASE, block("h", "Supply agreement, draft", "hdr1")];
    expect(firstEditedPage(PAGES, { base, draft: order("tacpe"), edited: [a("h")] })).toBe(1);
  });

  test("gives a block whose text no page holds the page of the block before it", () => {
    const base = BASE.map((b) =>
      b.anchor === a("e") ? block("e", "A sentence that was never drawn.") : b,
    );
    expect(firstEditedPage(PAGES, { base, draft: order("tacpe"), edited: [a("e")] })).toBe(2);
  });

  test("gives null with no edited block, when every page is compared", () => {
    expect(firstEditedPage(PAGES, { base: BASE, draft: order("tacpe"), edited: [] })).toBeNull();
  });
});

const ENGINE = { image: "office conversion", rasterizer: "pdfium 7000" };
/** Pages whose image bytes are the given tags, with their lines. */
function drawn(
  pageCount: number,
  pages: readonly (readonly [string, readonly string[]])[],
): RenderedPages {
  return {
    pageCount,
    engine: ENGINE,
    pages: pages.map(([tag, lines], i) => ({
      page: i + 1,
      png: new TextEncoder().encode(tag),
      width: 773,
      height: 1000,
      lines,
    })),
  };
}
const same = (n: number): [string, string[]][] =>
  Array.from({ length: n }, (_, i) => [
    `page ${i + 1}`,
    [`Body of page ${i + 1}`, `Page ${i + 1} of ${n}`],
  ]);

describe("comparePages", () => {
  test("finds nothing when every page draws to the same bytes", () => {
    const base = drawn(3, same(3));
    const diff = comparePages([base], [drawn(3, same(3))], 3);
    expect(diff).toEqual({ pageCount: null, compared: [1, 2], changed: [], confirmed: true });
  });

  test("states a page before the first edited one that differs in both renders", () => {
    const draft = drawn(3, [["moved", ["Body of page 1, moved"]], ...same(3).slice(1)]);
    const once = comparePages([drawn(3, same(3))], [draft], 3);
    expect(once).toMatchObject({ changed: [{ page: 1 }], confirmed: false });
    const twice = comparePages([drawn(3, same(3)), drawn(3, same(3))], [draft, draft], 3);
    expect(twice).toMatchObject({ changed: [{ page: 1 }], confirmed: true });
    expect(twice.changed[0]?.lines).toEqual([
      { base: "Body of page 1", draft: "Body of page 1, moved" },
      { base: "Page 1 of 3", draft: null },
    ]);
  });

  test("keeps no difference that one render alone shows", () => {
    const moved = drawn(3, [["moved", ["Body of page 1, moved"]], ...same(3).slice(1)]);
    const diff = comparePages(
      [drawn(3, same(3)), drawn(3, same(3))],
      [moved, drawn(3, same(3))],
      3,
    );
    expect(diff).toMatchObject({ changed: [], pageCount: null, confirmed: true });
  });

  test("compares no page from the first edited one on, where the text reflows", () => {
    const draft = drawn(3, [same(3)[0] ?? ["", []], ["reflowed", ["x"]], ["reflowed", ["y"]]]);
    const diff = comparePages([drawn(3, same(3))], [draft], 2);
    expect(diff).toEqual({ pageCount: null, compared: [1], changed: [], confirmed: true });
  });

  test("states a page-count change that both renders show, and drops one the second does not", () => {
    const longer = drawn(4, same(4));
    expect(comparePages([drawn(3, same(3))], [longer], 4)).toMatchObject({
      pageCount: { base: 3, draft: 4 },
      confirmed: false,
    });
    const both = comparePages([drawn(3, same(3)), drawn(3, same(3))], [longer, longer], 4);
    expect(both.pageCount).toEqual({ base: 3, draft: 4 });
    const once = comparePages(
      [drawn(3, same(3)), drawn(3, same(3))],
      [longer, drawn(3, same(3))],
      4,
    );
    expect(once.pageCount).toBeNull();
  });

  describe("the page-count rule", () => {
    // The base has 15 pages and the draft 16; each page's footer is a NUMPAGES field.
    const footer = (
      page: number,
      of: number,
      extra: readonly string[] = [],
    ): [string, string[]] => [
      `page ${page} of ${of} ${extra.join()}`,
      ["Body text that does not change.", ...extra, `Page ${page} of ${of}`],
    ];
    const pages = (
      of: number,
      edit: (page: number) => readonly string[] = () => [],
    ): RenderedPages =>
      drawn(
        of,
        Array.from({ length: of }, (_, i) => footer(i + 1, of, edit(i + 1))),
      );
    const twice = (base: RenderedPages, draft: RenderedPages, firstEdited: number) =>
      comparePages([base, base], [draft, draft], firstEdited);

    test("does not state a page whose only differing line is the count, as Page 3 of 15 against Page 3 of 16", () => {
      expect(twice(pages(15), pages(16), 15).changed.map((c) => c.page)).toEqual([]);
    });

    test("does not state Page 15 of 15 against Page 15 of 16", () => {
      const diff = twice(pages(15), pages(16), 16);
      expect(diff.compared).toContain(15);
      expect(diff.changed).toEqual([]);
      expect(diff.pageCount).toEqual({ base: 15, draft: 16 });
    });

    test("states a page with a second differing line", () => {
      const draft = pages(16, (page) => (page === 3 ? ["A line the draft added."] : []));
      expect(twice(pages(15), draft, 15).changed.map((c) => c.page)).toEqual([3]);
    });

    test("states a page whose bytes alone differ, with no differing line for the count to explain", () => {
      // No NUMPAGES footer here: the text lines are the same, and the count changed with a page added at the end.
      const lines = (n: number): [string, string[]][] =>
        Array.from({ length: n }, (_, i) => [`page ${i + 1}`, [`Body of page ${i + 1}`]]);
      const draft = drawn(16, [
        ["page 1, a wider margin", ["Body of page 1"]],
        ...lines(16).slice(1),
      ]);
      expect(twice(drawn(15, lines(15)), draft, 15).changed).toEqual([{ page: 1, lines: [] }]);
    });
  });

  test("refuses two engines' pages, which differ everywhere", () => {
    const other = { ...drawn(3, same(3)), engine: { ...ENGINE, rasterizer: "pdfium 7001" } };
    expect(() => comparePages([drawn(3, same(3))], [other], null)).toThrow(/one engine/);
  });
});
