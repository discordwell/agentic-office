// A save that writes some lines and refuses others says so on its first line: what it saved stays in the file, and
// only the lines it names below are to be fixed and saved again. A save that writes every line says nothing of it.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";
const REST =
  "Some lines were not written (below): what is saved stays in the file, so fix only those lines and run ao save again.";

async function saved(): Promise<string> {
  const file = written("Pantry.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const lines = ["Bring a flask.", "# Times", "Sign the book.", "Ask at the gate."];
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes(END))]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

describe("the first line of a save's receipt", () => {
  it("of a save that wrote part says the rest stands and names what to do", async () => {
    const file = await saved();
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("Sign the book."));
      const out = ls.map((l) => l.replace("Bring a flask.", "Bring a big flask."));
      return [...out.slice(0, at + 1), "⟦table⟧", ...out.slice(at + 1)];
    });
    const out = await runAo(["save", file], {});
    const [first] = out.text.split("\n");
    expect(first).toBe(`Saved Pantry.docx: 1 change, made directly as "Agent". ${REST}`);
    expect(out.text).toMatch(/^- body\.md line 4: ⟦table⟧ is a new table's line/mu);
    expect(mainXml(file).replace(/<[^>]+>/gu, "")).toContain("Bring a big flask.");
  });

  it("of a save that wrote every line says only what it saved", async () => {
    const file = await saved();
    editBody(file, (ls) => ls.map((l) => l.replace("Bring a flask.", "Bring a big flask.")));
    const out = await runAo(["save", file], {});
    expect(out.text.split("\n")[0]).toBe('Saved Pantry.docx: 1 change, made directly as "Agent".');
    expect(out.exit).toBe(0);
  });
});
