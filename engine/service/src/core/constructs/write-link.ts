// The links of a batch written: each set_link's tags placed around its words, the tags of a link it takes words of
// taken off, and that link's own put again around every stretch left to it. The tags of a paragraph are placed once,
// after every link of the batch is known, so two that take words of one link share its rest.
import type { LinkTarget, PartName } from "@agentic-office/types";
import { reopenTags } from "../revisions/write/xml.ts";
import type { Named } from "../wml/index.ts";
import { tagName } from "../xml/index.ts";
import { rangeOf } from "./edges.ts";
import type { ConstructState } from "./host.ts";
import {
  restOf,
  retargetSplices,
  tagRanges,
  tagsAround,
  untagSplices,
  type LinkPiece,
  type LinkTag,
  type Span,
} from "./link-tags.ts";
import type { Words } from "./words.ts";
import { HYPERLINK_REL, markupAt } from "./xml.ts";

/** One tag of a link to place: `at` its match offset, `xml` the tag. */
interface Placed extends LinkTag {
  readonly at: number;
  readonly side: "open" | "close";
  readonly xml: string;
}
/** What a batch does to one paragraph's links. */
export interface LinkWork {
  readonly part: PartName;
  readonly words: Words;
  readonly tags: Placed[];
  /** Each link that loses words, with the words it loses. */
  readonly over: Map<number, { readonly link: LinkPiece; readonly spans: Span[] }>;
}

function workOn(s: ConstructState, part: PartName, words: Words): LinkWork {
  const key = `${part}|${words.para.at}`;
  const had = s.links.get(key);
  if (had !== undefined) return had;
  const made: LinkWork = { part, words, tags: [], over: new Map() };
  s.links.set(key, made);
  return made;
}

/** Puts a new link's tags around its words, or with `tags` null none, and takes the words from the links they are in. */
export function linkWords(
  s: ConstructState,
  words: Words,
  span: { readonly open: LinkTag; readonly close: LinkTag },
  over: readonly LinkPiece[],
  tags: { readonly open: string; readonly close: string } | null,
): void {
  const work = workOn(s, words.target.story.story.part, words);
  if (tags !== null)
    work.tags.push(
      { ...span.open, at: words.span.from, side: "open", xml: tags.open },
      { ...span.close, at: words.span.to, side: "close", xml: tags.close },
    );
  for (const link of over) {
    const had = work.over.get(link.at) ?? { link, spans: [] };
    had.spans.push(words.span);
    work.over.set(link.at, had);
  }
}

/** Leads a link elsewhere in place, by a relationship of its own; a field's address stands in its code. */
export function leadTo(
  s: ConstructState,
  part: PartName,
  link: LinkPiece,
  target: LinkTarget,
): void {
  const { n, splices } = s.host.part(part);
  const rel =
    "url" in target && link.field === undefined
      ? s.relate(part, { type: HYPERLINK_REL, url: target.url })
      : null;
  splices.push(...retargetSplices(n, markupAt(n, link.at), link, target, rel));
}

/** The tags of each link that lost words, off its first place and again around each stretch it keeps. */
function restTags(s: ConstructState, work: LinkWork): Placed[] {
  const { words, part } = work;
  const n = words.n;
  const over = [...work.over.values()];
  const links = over.map((o) => o.link);
  return over.flatMap(({ link, spans }) => {
    const r = tagRanges(n, link);
    const [open, close] = [r.open, r.close].map((x) => n.t.source.slice(x.from, x.to));
    const whole = rangeOf(words, link);
    const kept = whole === null ? [] : restOf(whole, spans);
    s.host.part(part).splices.push(...untagSplices(n, link, kept.length === 0));
    return kept.flatMap((rest): Placed[] => {
      const at = tagsAround(words, rest, links, () => true, "");
      if (!("open" in at)) return [];
      return [
        { ...at.open, at: rest.from, side: "open", xml: open ?? "" },
        { ...at.close, at: rest.to, side: "close", xml: close ?? "" },
      ];
    });
  });
}

/** The tag inside the pending insertions it splits: they end before it and go on after it, under new ids. */
function between(s: ConstructState, n: Named, split: readonly number[], xml: string): string {
  if (split.length === 0) return xml;
  const ends = split.map((a) => `</${tagName(n.t, a)}>`).join("");
  return `${ends}${xml}${reopenTags(n.t, split, () => s.host.ids.unrecorded())}`;
}

/** Places every link tag of the batch: where one link ends and the next starts in one insertion, both at once. */
export function finishLinks(s: ConstructState): void {
  for (const work of s.links.values()) {
    const { words, part } = work;
    s.laidOut(part, words.layout);
    const tags = [...work.tags, ...restTags(s, work)];
    const joined = new Set<Placed>();
    for (const t of tags) {
      if (joined.has(t)) continue;
      const next =
        t.side === "close" && t.split.length > 0
          ? tags.find(
              (x) => x.side === "open" && x.at === t.at && x.split.join() === t.split.join(),
            )
          : undefined;
      if (next !== undefined) joined.add(next);
    }
    for (const t of tags) {
      if (joined.has(t)) continue;
      const next =
        t.side === "close"
          ? tags.find((x) => joined.has(x) && x.at === t.at && x.split.join() === t.split.join())
          : undefined;
      const xml = between(s, words.n, t.split, `${t.xml}${next?.xml ?? ""}`);
      s.place(part, t.edge, xml, t.side === "open" ? t.at + 1 : -(t.at + 1));
    }
  }
}
