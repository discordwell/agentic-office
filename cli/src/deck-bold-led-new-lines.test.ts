// A new line in a free text box, or a new row in a table, beside lines whose words start bold or italic (`**Warden:**
// Ysolt Thane`) is written with the marks the line gives and no others: a bold lead-in then plain words, a line with no
// mark plain. The save's read-back agrees, so it is not refused.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2, on the layout `of` (theme.md's line), holds `lines` under its title, saved. */
async function deck(of: RegExp, lines: readonly string[]): Promise<string> {
  const file = written("Jetty rota.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const layout = of.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [`# slide · layout "${layout}"`, "title: Jetty rota", ...lines, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with `more` written after its last line that `after` matches. */
function added(file: string, after: RegExp, more: readonly string[]): void {
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findLastIndex((l) => after.test(l));
  writeFileSync(path, [...lines.slice(0, at + 1), ...more, ...lines.slice(at + 1)].join("\n"));
}

it("writes new lines beside bold- and italic-led lines of a text box with the marks they give", async () => {
  const file = await deck(/^- "([^"]+)": title · /mu, [
    "text box · x 1.00 y 2.00 w 6.00 h 2.00: **Warden:** Ysolt Thane",
    "  *Slack:* dusk",
  ]);
  added(file, /^ {2}\{[a-z0-9]+\} \*Slack:\* dusk$/u, ["  **Jetty:** west", "  Spare cleats"]);
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/Not written/u);
  const text = readFileSync(slidePath(file, 2), "utf8");
  expect(text).toMatch(/^ {2}\{[a-z0-9]+\} \*\*Jetty:\*\* west$/mu);
  expect(text).toMatch(/^ {2}\{[a-z0-9]+\} Spare cleats$/mu);
  expect(s.exit).toBe(0);
});

it("writes new rows beside bold- and italic-led cells of a table column with the marks they give", async () => {
  const file = await deck(/^- "([^"]+)": title, content · /mu, [
    "content:",
    "  | Duty | Hours |",
    "  | **Warden:** Ysolt Thane | 6 |",
    "  | *Slack:* dusk | 8 |",
  ]);
  added(file, /^ {2}\| \{[a-z0-9]+\} \*Slack:\* dusk \|/u, ["  | **Jetty:** west | 4 |", "  | Spare cleats | 2 |"]);
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/Not written/u);
  const text = readFileSync(slidePath(file, 2), "utf8");
  expect(text).toMatch(/^ {2}\| \{[a-z0-9]+\} \*\*Jetty:\*\* west \| \{[a-z0-9]+\} 4 \|$/mu);
  expect(text).toMatch(/^ {2}\| \{[a-z0-9]+\} Spare cleats \| \{[a-z0-9]+\} 2 \|$/mu);
  expect(s.exit).toBe(0);
});
