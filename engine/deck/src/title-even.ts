// A title of two lines whose second is one word, which a ↵ before a word further up would give two even lines: said on
// the title's line and in the receipt of the save that wrote the title, as an offer and no ⚑, since the title is right as
// it stands and its words are the person's to choose. Any other short last line is not named: text wraps where it does.
import { evenedAt } from "@agentic-office/service/core/pieces";
import { packMetrics } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import type { SlideSaid } from "./bands.ts";
import type { SlideFit } from "./drawn.ts";
import type { DeckBase, Layout } from "./folder.ts";

const offer = (word: string): string => `a ↵ before "${word}" would even its two lines`;
const OFFER = /^(\{[a-z0-9]+\} title) · .*?(a ↵ before "[^"]*" would even its two lines)(?:.*?: (.*))?$/u;

/** The fact each such title's line takes. */
export function titleEvens(deck: DeckModel, fits: readonly (SlideFit | null)[]): ReadonlyMap<PieceModel, string> {
  const out = new Map<PieceModel, string>();
  for (const sf of fits) {
    if (sf === null) continue;
    const bodies = new Map(sf.fit.bodies.flatMap((b) => (b.cell === undefined ? [[b.path.join(), b] as const] : [])));
    for (const [p, path] of sf.all) {
      const body = bodies.get(path.join());
      if (body === undefined) continue;
      const word = evenedAt({ deck, slide: sf.slide, path, fonts: packMetrics() }, p, body.box);
      if (word !== null) out.set(p, offer(word));
    }
  }
  return out;
}

/** The receipt's lines: each such title on a slide the save changed whose words its file before did not hold. */
export function titleOffers(base: DeckBase, disk: Layout, touched: ReadonlySet<string>): string[] {
  return disk.base.slides.flatMap((s) => {
    if (!touched.has(s.anchor)) return [];
    const was = base.slides.find((x) => x.anchor === s.anchor);
    const before = was === undefined ? "" : (base.files[was.file] ?? "");
    const lines = (disk.files.get(s.file)?.text ?? "").split("\n");
    return lines.flatMap((l, i) => {
      const [, head, said, own] = OFFER.exec(l) ?? [];
      const words = own ?? lines[i + 1]?.trim().replace(/^\{[a-z0-9]+\} /u, "") ?? "";
      const held = words !== "" && before.includes(words);
      return head === undefined || held ? [] : [`- ${s.file} line ${i + 1} ${head}: ${said ?? ""}: ${JSON.stringify(words)}`];
    });
  });
}
