// ao check on a Word form whose fields are content controls: a field that still prints its own prompt where the others
// were filled in; and nothing for a form nobody has begun on, a new one, or a line that waits for a signer.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const ENTER = "Click or tap here to enter text.";
/** A control `id`, showing its prompt or `answer`. */
const field = (id: number, answer: string | null): string =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:placeholder><w:docPart w:val="DefaultPlaceholder_1"/></w:placeholder>${answer === null ? "<w:showingPlcHdr/>" : ""}<w:text/></w:sdtPr><w:sdtContent>${run(answer ?? ENTER)}</w:sdtContent></w:sdt>`;
const line = (label: string, id: number, answer: string | null): string => `<w:p>${run(`${label}: `)}${field(id, answer)}</w:p>`;
const LABELS = ["Boat", "Berth", "Owner", "Phone", "Home port"];

/** A boarding form that got these answers, null for one still open. */
const form = (answers: readonly (string | null)[], more = ""): string =>
  wordFile("Boarding.docx", para("Boarding form") + LABELS.map((l, k) => line(l, k + 11, answers[k] ?? null)).join("") + more);
const EMPTY: readonly null[] = [null, null, null, null, null];

it("names a field left with its prompt where the others were filled in, with the old form and without it", async () => {
  const now = form(["Tern", "B04", "Marta Lind", null, "Vik"]);
  const said = `- the form: a field still prints the form's own prompt "${ENTER}" ("Phone:"), where 4 others were filled in. Fill it in, or name in your reply what is still open.`;
  expect(await findings(now, form(EMPTY))).toEqual([said]);
  // With no form to go by, nobody knows who wrote the words of the others.
  expect(await findings(now)).toEqual([said.replace("were filled in", "hold other words")]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("names the field of a table by the cell before it", async () => {
  const cell = (words: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${words}</w:tc>`;
  const table = (answers: readonly (string | null)[]): string =>
    wordFile(
      "Boarding.docx",
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${LABELS.map((l, k) => `<w:tr>${cell(para(l))}${cell(`<w:p>${field(k + 11, answers[k] ?? null)}</w:p>`)}</w:tr>`).join("")}</w:tbl>`,
    );
  expect(await findings(table(["Tern", "B04", "Marta Lind", null, null]), table(EMPTY))).toEqual([
    `- the form: 2 fields still print the form's own prompt "${ENTER}" ("Phone", "Home port"), where 3 others were filled in. Fill them in, or name in your reply what is still open.`,
  ]);
});

it("says nothing of a form not begun on, one mostly open, or a line for the signer", async () => {
  expect(await findings(form(EMPTY))).toEqual([]);
  expect(await findings(form(EMPTY), wordFile("Boarding.docx", para("Boarding form")))).toEqual([]);
  expect(await findings(form(["Tern", null, null, null, null]), form(EMPTY))).toEqual([]);
  const filled = ["Tern", "B04", "Marta Lind", "555 0101", "Vik"];
  const signed = line("Signed by the owner on", 21, null) + line("Second phone (optional)", 22, null);
  expect(await findings(form(filled, signed), form(EMPTY, signed))).toEqual([]);
  expect(await findings(form(filled, signed))).toEqual([]);
});
