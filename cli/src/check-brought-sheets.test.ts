// The look at the end of a turn on a workbook into which a script put a sheet of another one that lay there: a look is
// named by its number in its own workbook, so a copied number gives a share the look of a count here, and an hour the
// look of a price.
import { spawnSync } from "node:child_process";
import { chmodSync, copyFileSync, cpSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { isSure } from "./check/turn-end.ts";
import { bookFile } from "./testing/books.ts";
import { builtAo } from "./testing/built.ts";
import { removeCopies } from "./testing/files.ts";

/** Each stop starts ao twice. */
const SLOW = 240_000;
let root = "";
const at = (name: string): string => join(root, "work", name);
/** The lines of a hook of the plugin on figures that came from another workbook. */
function hook(name: string, event: Readonly<Record<string, unknown>>): string[] {
  const env = { PATH: process.env["PATH"] ?? "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), AO_LIMIT_S: "110", SOFFICE: "none", NODE_COMPILE_CACHE: process.env["NODE_COMPILE_CACHE"] ?? "" };
  const input = JSON.stringify({ session_id: "orchard", cwd: join(root, "work"), ...event });
  const r = spawnSync("sh", [join(root, "plugin/hooks", name)], { input, encoding: "utf8", env, cwd: join(root, "work") });
  return `${r.stdout}${r.stderr}`.split("\n").filter((l) => l.includes("came from"));
}
const request = (): string[] => hook("start.sh", { hook_event_name: "UserPromptSubmit", prompt: "Put the repairs into our workbook." });
const stop = (): string[] => hook("stop.sh", { hook_event_name: "Stop", stop_hook_active: false, last_assistant_message: "Done." });

beforeEach(() => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "ao-brought-")));
  for (const d of ["home", "t", "work", "plugin/skills/office/scripts"]) mkdirSync(join(root, d), { recursive: true });
  cpSync(join(import.meta.dirname, "../../plugin/hooks"), join(root, "plugin/hooks"), { recursive: true });
  const ao = join(root, "plugin/skills/office/scripts/ao");
  writeFileSync(ao, `#!/bin/sh\nexec "${process.execPath}" "${builtAo()}" "$@"\n`);
  chmodSync(ao, 0o755);
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

type Forms = readonly [day: string, hours: string, share: string];
const JOBS = ["Mend the jetty", "Tar the slip", "Hang the gate", "Clear the drain", "Paint the shed"];
/** The jobs with their day, their hours and their share of the money, each column in its format. */
function repairs([day, hours, share]: Forms): XSheet {
  const s = new XSheet("Repairs");
  const cell = (v: number, numFmt: string): XCell => (numFmt === "General" ? { v } : { v, s: { numFmt } });
  s.line(1, 1, ["Job", "Done on", "Hours", "Share"].map((v): XCell => ({ v })));
  for (const [k, job] of JOBS.entries()) s.line(k + 2, 1, [{ v: job }, cell(46_391 + 3 * k, day), cell(2.5 + k, hours), cell(0.125 + k / 20, share)]);
  return s;
}
function berths(): XSheet {
  const s = new XSheet("Berths");
  s.line(1, 1, ["Berth", "Boat", "Fee"].map((v): XCell => ({ v })));
  for (const [k, boat] of ["Tern", "Sandpiper", "Dunlin", "Plover"].entries()) s.line(k + 2, 1, [{ v: `A${k + 1}` }, { v: boat }, { v: 120 + k, s: { numFmt: "£#,##0.00" } }]);
  return s;
}
const THEIRS: Forms = ["yyyy-mm-dd", "0.0", "0.0%"];
/** What the hook says once the repairs stand in the workbook of the berths in these formats. */
function put(forms: Forms): string[] {
  copyFileSync(bookFile("Berths 2027.xlsx", [berths()]), at("Berths 2027.xlsx"));
  copyFileSync(bookFile("Works.xlsx", [repairs(THEIRS)]), at("Works.xlsx"));
  request();
  copyFileSync(bookFile("Berths 2027.xlsx", [berths(), repairs(forms)]), at("Berths 2027.xlsx"));
  return stop();
}

it("names the figures that show as something else there, and the format each had", () => {
  expect(put(["d mmm yyyy", "£#,##0.00", '"No" 0'])).toEqual([
    '- sheet "Repairs": figures that came from "Works.xlsx" show in other number formats than there: D2:D6 in `"No" 0` for `0.0%` and C2:C6 in `£#,##0.00` for `0.0`. Give each cell the format it has there (openpyxl: copy number_format, font, fill, border and alignment one by one, as a `_style` names a look by its number in its own workbook).',
  ]);
  // Its values alone: a share shows as 0.125.
  expect(put(["yyyy-mm-dd", "General", "General"])).toEqual([expect.stringContaining("D2:D6 in `General` for `0.0%`")]);
}, SLOW);

it("says nothing where they show as there, or take the days and prices of the workbook they came into", () => {
  for (const forms of [THEIRS, ["d mmm yyyy", "#,##0.00", "0%"], ["dd/mm/yyyy", "£#,##0.00", "0.0%"]] as const) expect(put(forms)).toEqual([]);
}, SLOW);

it("says nothing of an older version of the workbook, whose sheet was given other formats since", () => {
  const since: Forms = ["yyyy-mm-dd", "0.0", "0.000"];
  copyFileSync(bookFile("Works 1.xlsx", [repairs(THEIRS)]), at("Works 1.xlsx"));
  copyFileSync(bookFile("Works 2.xlsx", [repairs(since)]), at("Works 2.xlsx"));
  request();
  copyFileSync(bookFile("Works 2.xlsx", [repairs(since), berths()]), at("Works 2.xlsx"));
  expect(stop()).toEqual([]);
}, SLOW);

it("holds a stronger model's turn for a wrong look, not for a bare one", () => {
  expect([0, 1].map((rank) => isSure({ key: "borrowed looks Repairs", rank: rank as 0 | 1 }))).toEqual([true, false]);
});
