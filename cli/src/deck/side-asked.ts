// The side a line of the save sets a piece's words to, `right-aligned`, was asked for: where the deck's others like the
// piece stand on another, its written line says so, and no ⚑ still to answer does. The folder keeps the ⚑ on the piece.
import { setOf } from "@agentic-office/deck/own-looks";
import type { SlideSaid } from "@agentic-office/deck/bands";
import type { Change } from "@agentic-office/deck/change";

const SIDES: Readonly<Record<string, string>> = { "left-aligned": "left", centred: "center", "right-aligned": "right", justified: "justify" };
const FLAG = new RegExp(`\\{([a-z0-9]+)\\}[^⚑]*⚑ (${Object.keys(SIDES).join("|")}) (where the deck's .+?)(?: \\(delete this line to put it back\\))?$`, "u");

/** The receipt's new ⚑ lines without those for a side `written` set, and `written` with what the deck has there. */
export function sidesAsked(
  flags: readonly SlideSaid[],
  written: readonly Change[],
): { readonly flags: readonly SlideSaid[]; readonly written: readonly Change[] } {
  const others = new Map<Change, string>();
  const left = flags.filter((f) => {
    const [, anchor = "", side = "", others_ = ""] = FLAG.exec(f.line) ?? [];
    const by = written.find((c) => c.anchors.includes(anchor) && setOf(c).align === SIDES[side]);
    if (anchor === "" || by === undefined) return true;
    others.set(by, others_);
    return false;
  });
  const said = (c: Change): string | undefined => others.get(c);
  return { flags: left, written: written.map((c) => (said(c) === undefined ? c : { ...c, what: `${c.what}, ${said(c) ?? ""}` })) };
}
