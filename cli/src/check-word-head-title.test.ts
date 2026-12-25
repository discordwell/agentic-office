// ao check on a Word file given another title while the header that repeats the title on every page still says the old one.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const styled = (style: string, text: string): string => `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${run(text)}</w:p>`;
const TEXT = para("The nets are dried on the upper racks.") + para("The racks are let by the week.");
const file = (title: string, head: string, more = "", style = "Title"): string => wordFile("Racks.docx", styled(style, title) + more + TEXT, para(head));

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const OLD = "Rules for the Net Racks";
const HEAD = "Rules for the net racks | for all crews";

it("names a header that keeps the title the file had, in the style of a title or of a first heading", async () => {
  const said = '- the header: still says "Rules for the Net Racks", the title that the file had: it begins with "Terms of Letting" now. Write the new title there, or say in your reply that the line keeps the old one.';
  expect(await findings(file("Terms of Letting", HEAD), file(OLD, HEAD))).toEqual([said]);
  expect(await findings(file("Terms of Letting", HEAD, "", "Heading1"), file(OLD, HEAD, "", "Heading1"))).toEqual([said]);
});

it("says nothing where the header went with the title, where the text still says the old one, or where the header never did", async () => {
  expect(await findings(file("Terms of Letting", "Terms of Letting | for all crews"), file(OLD, HEAD))).toEqual([]);
  expect(await findings(file("Terms of Letting", HEAD, para("These terms go with the Rules for the Net Racks.")), file(OLD, HEAD))).toEqual([]);
  expect(await findings(file("Terms of Letting", "For all crews"), file(OLD, "For all crews"))).toEqual([]);
  expect(await findings(file("Rules for the Net Racks, second issue", HEAD), file(OLD, HEAD))).toEqual([]);
});
