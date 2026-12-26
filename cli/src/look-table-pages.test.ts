// What ao look says of a table at a page break comes from the lines a drawn page opens and closes with: a page that
// opens with a one-letter heading is not taken to open inside the row above it, and a table whose last row has no
// words, drawn whole on its page, is not said to run on.
import { describe, expect, it } from "vitest";
import { bodyLinesIn, headlessBreaks, loneRows, pageAnchors, pageSpans } from "./page-lines.ts";

/** A tool library's guide: its key, a table of five rows, then the first letter of its list on a page of its own. */
const GUIDE = [
  "{kk0001} # Key",
  "{kk0002} [widths 110 pt, 372 pt] ⟦table · 5 rows × 2 columns · Table Grid⟧",
  "{kk0003} | Spade | A digging tool |",
  "{kk0004} | Fork | For turning soil |",
  "{kk0005} | Rake | For levelling beds |",
  "{kk0006} | Hoe | For weeding rows |",
  "{kk0007} | Barrow | Kept in the back shed |",
  "{kk0008} [page break before] # A",
  "{kk0009} Apple picker, on loan from the orchard group.",
].join("\n");

describe("ao look at a page that opens with a one-letter heading", () => {
  it("finds the page's first line at the heading, so the table above it is drawn whole", () => {
    const lines = bodyLinesIn([GUIDE]);
    const body = [
      [
        "Key",
        "Spade A digging tool",
        "Fork For turning soil",
        "Rake For levelling beds",
        "Hoe For weeding rows",
        "Barrow Kept in the back shed",
      ],
      ["A", "Apple picker, on loan from the orchard group."],
    ];
    expect({
      pages: pageAnchors(body, lines),
      breaks: headlessBreaks([1, 2], pageSpans(body, lines), lines),
    }).toEqual({ pages: ["{kk0001} to {kk0007}", "{kk0008} to {kk0009}"], breaks: [] });
  });

  it("still says a table that runs onto the next page where its first row does not repeat", () => {
    const lines = bodyLinesIn([GUIDE]);
    const body = [
      ["Key", "Spade A digging tool", "Fork For turning soil", "Rake For levelling beds"],
      [
        "Hoe For weeding rows",
        "Barrow Kept in the back shed",
        "A",
        "Apple picker, on loan from the orchard group.",
      ],
    ];
    expect(headlessBreaks([1, 2], pageSpans(body, lines), lines)).toEqual([
      expect.stringContaining(
        'page 1: the table {kk0002} under "Key" runs onto page 2 (2 of its 5 rows)',
      ) as unknown,
    ]);
  });
});

/** A plot's form: a guidance row and an empty answer row, then the next heading. */
const FORM = [
  "{ff0001} ## Who uses the plot",
  "{ff0002} [kept on one page · widths 482 pt] ⟦table · 2 rows × 1 column · Normal Table⟧",
  "{ff0003} | Say who works the plot and on which days of the week. |",
  "{ff0004} |  |",
  "{ff0005} ## What is grown",
  "{ff0006} Beans and greens in the spring.",
].join("\n");

describe("ao look at a table whose last row has no words", () => {
  it("says nothing of a lone row where the next page opens past the table", () => {
    const lines = bodyLinesIn([FORM]);
    const body = [
      ["Who uses the plot", "Say who works the plot and on which days of the week."],
      ["What is grown", "Beans and greens in the spring."],
    ];
    expect(loneRows([1, 2], pageSpans(body, lines), lines)).toEqual([]);
  });

  it("says the last row is alone where the next page opens with it", () => {
    const lines = bodyLinesIn([FORM.replace("|  |", "| Tuesdays and Saturdays |")]);
    const body = [
      ["Who uses the plot", "Say who works the plot and on which days of the week."],
      ["Tuesdays and Saturdays", "What is grown", "Beans and greens in the spring."],
    ];
    expect(loneRows([1, 2], pageSpans(body, lines), lines)).toEqual([
      expect.stringContaining(
        'page 2: the table {ff0002} under "Who uses the plot" runs onto it with its last row alone, {ff0004}',
      ) as unknown,
    ]);
  });
});
