// ao check on a sentence that says one figure leaves another, once a save changed the first alone.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", wordFile("Quay.docx", para(now)), "--against", wordFile("Quay.docx", para(old))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const wall = (deep: string, gap = "350 mm"): string => `The new wall is ${deep} thick, which leaves a ${gap} gap for the ropes. The key hangs in the porch.`;

it("names the figure that another one leaves by the sentence's own words", async () => {
  expect(await said(wall("600 mm"), wall("400 mm"))).toEqual([
    `- the text ("…mm thick, which leaves a 350 mm gap for the ropes. The key…"): it still says "leaves a 350 mm", and the figure that this hangs on went from 400 mm to 600 mm. Work it out anew, or say in your reply that it is open.`,
  ]);
  const purse = (paid: string): string => `The tar costs ${paid}, leaving £85 for the paint.`;
  expect(await said(purse("£140"), purse("£115"))).toEqual([expect.stringContaining('it still says "leaving £85", and the figure that this hangs on went from £115 to £140.')]);
});

it("says nothing where both went along, where another figure moved too, or where nothing is left", async () => {
  expect(await said(wall("600 mm", "150 mm"), wall("400 mm"))).toEqual([]);
  expect(await said("Of a purse of £225 the tar costs £140, leaving £85 for the paint.", "Of a purse of £200 the tar costs £115, leaving £85 for the paint.")).toEqual([]);
  expect(await said("The wall is 600 mm thick and the post stands 350 mm from it.", "The wall is 400 mm thick and the post stands 350 mm from it.")).toEqual([]);
  expect(await said("The boat for £140 leaves at 9:00, and lunch is £12.", "The boat for £115 leaves at 9:00, and lunch is £12.")).toEqual([]);
});
