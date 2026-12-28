// A deck made from the starter draws its title slide's picture in accent1 on a field of dk2. A save that gives the theme
// one colour for both, or two that are nearly one, leaves the picture with holes: the receipt says so at theme.md's
// line, with the colour to write.
import { LOOK_KEY, onePair } from "@agentic-office/service/ao/deck";
import type { SlideSaid } from "@agentic-office/deck/bands";
import type { DeckBase, Layout } from "@agentic-office/deck/folder";

const slotOf = (line: string, slot: string): string => new RegExp(` ${slot} ([0-9A-F]{6})`, "u").exec(line)?.[1] ?? "";

export function onePairByTheme(base: DeckBase, disk: Layout): SlideSaid[] {
  const starter = new RegExp(`^${LOOK_KEY}: `, "mu").test(disk.files.get("deck.md")?.text ?? "");
  const lines = (disk.files.get("theme.md")?.text ?? "").split("\n");
  const at = lines.findIndex((l) => l.startsWith("colours: "));
  const [line = "", was = ""] = [lines[at], (base.files["theme.md"] ?? "").split("\n").find((l) => l.startsWith("colours: "))];
  const [dark, mid] = [slotOf(line, "dk2"), slotOf(line, "accent1")];
  if (!starter || line === was || dark === "" || mid === "") return [];
  const to = onePair(dark, mid);
  if (to === null) return [];
  const said = `⚑ dk2 and accent1 are nearly one colour, so what the title slide's picture draws in the one on the other is not seen: write \`${to.slot} ${to.hex}\` on this line, a ${to.slot === "dk2" ? "darker" : "lighter"} one of its hue`;
  return [{ anchor: "theme.md", line: `- theme.md line ${at + 1}: ${said}` }];
}
