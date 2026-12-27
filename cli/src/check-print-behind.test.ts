// The PDF of a document that stands beside it under its name: where a turn changes the document and leaves the PDF, the
// turn's end says that it still tells the old. The hooks are the plugin's own, with the built ao through a stand-in launcher.
import { spawnSync } from "node:child_process";
import { chmodSync, copyFileSync, cpSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { builtAo } from "./testing/built.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

/** Each hook starts ao. */
const SLOW = 240_000;
const [SMALL, LARGE] = ["claude-haiku-9", "claude-orchard-9"];
const QUIET = { exit: 0, text: "" };
const HELD = '"Refit.pdf" still says what "Refit.docx" said before this turn. Make it anew from the file as it is now, or say in your reply that it stands as it was.';

/** The lines of the plan, with what the refit costs and when it is done. */
const plan = (cost: string, day: string): string[] => ["The refit of the oar loft", `The new racks and the paint cost ${cost} in all.`, `The loft is shut until ${day}, and the boats stand on the quay.`, "Heron Rowers keep the key of the loft."];
const [WAS, NOW] = [plan("£1,900", "17 May"), plan("£2,100", "24 May")];

let root = "";
const at = (name: string): string => join(root, "work", name);
const writeWord = (lines: readonly string[]): void => copyFileSync(wordFile("Refit.docx", lines.map((l) => para(l)).join("")), at("Refit.docx"));
const writePdf = (lines: readonly string[], more = ""): void => writeFileSync(at("Refit.pdf"), Buffer.concat([textPdf([lines]), Buffer.from(more)]));

function hook(name: string, event: Readonly<Record<string, unknown>>): { exit: number | null; text: string } {
  const env = { PATH: process.env["PATH"] ?? "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), AO_LIMIT_S: "110", SOFFICE: "none", NODE_COMPILE_CACHE: process.env["NODE_COMPILE_CACHE"] ?? "" };
  const input = JSON.stringify({ session_id: "orchard", cwd: join(root, "work"), ...event });
  const r = spawnSync("sh", [join(root, "plugin/hooks", name)], { input, encoding: "utf8", env, cwd: join(root, "work") });
  return { exit: r.status, text: `${r.stdout}${r.stderr}`.trim() };
}
const request = (prompt = "The refit costs £2,100 and ends on 24 May now."): ReturnType<typeof hook> => hook("start.sh", { hook_event_name: "UserPromptSubmit", prompt });
function stop(model: string, reply = "Done."): ReturnType<typeof hook> {
  const record = join(root, "record.jsonl");
  writeFileSync(record, `${JSON.stringify({ type: "assistant", message: { model, content: [] } })}\n`);
  return hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, last_assistant_message: reply, transcript_path: record });
}

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-print-behind-")));
  for (const d of ["home", "t", "work", "plugin/skills/office/scripts"]) mkdirSync(join(root, d), { recursive: true });
  cpSync(join(import.meta.dirname, "../../plugin/hooks"), join(root, "plugin/hooks"), { recursive: true });
  const launcher = join(root, "plugin/skills/office/scripts/ao");
  writeFileSync(launcher, `#!/bin/sh\nexec "${process.execPath}" "${builtAo()}" "$@"\n`);
  chmodSync(launcher, 0o755);
  writeWord(WAS);
  writePdf(WAS);
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

it("is named as a smaller model's turn ends, and waits for the next request of a larger one", () => {
  request();
  writeWord(NOW);
  const held = stop(SMALL);
  expect(held.exit).toBe(2);
  expect(held.text).toContain(HELD);
  writeWord(WAS);
  request();
  writeWord(NOW);
  expect(stop(LARGE)).toEqual(QUIET);
  expect(request("Thanks.").text).toBe('"Refit.pdf" still says what "Refit.docx" said before your last turn changed it, and your reply did not say so. Tell the person, or make it anew if this request is about it.');
}, SLOW);

it("is named beside a deck", () => {
  const deck = (lines: readonly string[]): Uint8Array => smallDeck("Refit", [{ layout: "Title Only", pieces: [titleOf(lines[0] ?? ""), ...lines.slice(1).map((l, i) => boxOf(`Line ${i + 1}`, 2 + i, l))] }]);
  rmSync(at("Refit.docx"));
  writeFileSync(at("Refit.pptx"), deck(WAS));
  request();
  writeFileSync(at("Refit.pptx"), deck(NOW));
  expect(stop(SMALL).text).toContain(HELD.replace("Refit.docx", "Refit.pptx"));
}, SLOW);

it.each<{ readonly what: string; readonly reply?: string; readonly before?: () => void; readonly then?: () => void }>([
  { what: "that the reply speaks of", reply: "Done. The PDF beside it still has the old cost." },
  { what: "that was made anew", then: () => writePdf(NOW) },
  { what: "that somebody signed", before: () => writePdf(WAS, "\n% /ByteRange [0 10 20 30]\n") },
  { what: "that never said what the document said", before: () => writePdf(["Rules of the oar loft", "Hang each oar with its blade up.", "Sweep the floor on Sundays, and lock the door."]) },
])("is not named where it is one $what", ({ reply, before, then }) => {
  before?.();
  request();
  writeWord(NOW);
  then?.();
  expect(stop(SMALL, reply).text).not.toContain("Refit.pdf");
}, SLOW);
