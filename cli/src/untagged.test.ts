// A line written with no [style] takes the style most plain lines of the body share, and Normal in a new file whose
// one plain line is a title, so lines written after a title do not become titles.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const styled = (style: string, text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** The style id of the paragraph that holds `text`, "" for none. */
const styleOf = (xml: string, text: string): string =>
  /<w:pStyle w:val="([^"]+)"/u.exec(xml.split("</w:p>").find((p) => p.includes(text)) ?? "")?.[1] ??
  "";

describe("a line written with no style tag", () => {
  it("takes Normal in a file whose one plain line is a title", async () => {
    const file = wordFile("Handout.docx", styled("Title", "Staff handout"));
    await runAo(["open", file], {});
    editBody(file, inserted("Staff handout", "Testing is in March.", "Bring a pencil."));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const xml = mainXml(file);
    expect(styleOf(xml, "Staff handout")).toBe("Title");
    const written = ["Testing is in March.", "Bring a pencil."].map((t) => styleOf(xml, t));
    expect(written.filter((s) => s !== "" && s !== "Normal")).toEqual([]);
  });

  it("takes the style the body's plain lines share", async () => {
    const file = wordFile(
      "Minutes.docx",
      `${styled("Title", "Minutes")}${styled("Quote", "The meeting opened.")}${styled("Quote", "It closed.")}`,
    );
    await runAo(["open", file], {});
    editBody(file, inserted("It closed.", "Tea was served."));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(styleOf(mainXml(file), "Tea was served.")).toBe("Quote");
  });
});
