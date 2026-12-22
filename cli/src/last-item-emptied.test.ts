// A list's items under a table, taken out, leave the empty paragraph that ends the body: the receipt says that no
// bullet or number stands on it, since the folder's line for it still names the list's style.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { table } from "./testing/clauses.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { item, para, SAVES } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const KEPT = "as Word ends the body, a cell and a note with one";
/** ao's own new file's bulleted list and numbered one. */
const LISTS = [
  ["bulleted", 1],
  ["numbered", 2],
] as const;

it.each(SAVES.flatMap((s) => LISTS.map(([kind, num]) => ({ ...s, kind, num }))))(
  "a $kind list's last item, saved $how",
  async ({ flags, num }) => {
    const file = wordFile(
      "Boat hire.docx",
      [table([para("Boat"), para("Heron")]), item("Return the keys.", num), item("Ring the bell.", num)].join(""),
    );
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.filter((l) => !/keys|bell/u.test(l)));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(
      `deleted "Ring the bell.", its empty paragraph kept with no bullet or number, ${KEPT}`,
    );
    expect(bodyLines(file).join("\n")).not.toMatch(/⟨/u);
  },
);

it("a last line in no list is said as before", async () => {
  const file = wordFile("Boat hire.docx", [table([para("Boat"), para("Heron")]), para("Ring the bell.")].join(""));
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.filter((l) => !l.includes("bell")));
  const out = await runAo(["save", file], {});
  expect(out.text).toContain(`deleted "Ring the bell.", its empty paragraph kept, ${KEPT}`);
});
