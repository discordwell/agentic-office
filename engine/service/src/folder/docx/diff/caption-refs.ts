// References typed to captions, "Figure 2-2" as a field's token or, where the document's own are live, as words. The
// save counts the captions on, so by then a number names another caption than the one it stood at when it was typed.
// Each is therefore led by its caption's place among those of its label in the text as typed, a new caption before an
// old one that shows the same number: that is the one the new words are about.
import { captionLead, refShown, TOKENS, tokensMatchText, wordPlaces } from "@agentic-office/contracts/marks";
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import type { SetRef } from "@agentic-office/types";
import { keptWith } from "../../../core/kept.ts";
import { blocksIn, isBody, readOfFile, type BaseView } from "./base.ts";
import { anotherBefore, ELSEWHERE, OF_ANOTHER } from "./pointer-words.ts";

export interface CaptionTyped {
  readonly label: string;
  /** Its place among the captions of its label, from 1, and how many there are. */
  readonly place: NonNullable<SetRef["caption"]>;
  /** It stands on a new line. */
  readonly fresh: boolean;
}

export interface CaptionFacts {
  /** By label and number as typed, "Figure 2-2", the one caption that shows them. */
  readonly named: ReadonlyMap<string, CaptionTyped>;
  /** The labels most of the document's own references to which are live. */
  readonly live: ReadonlySet<string>;
}

export const NO_CAPTIONS: CaptionFacts = { named: new Map(), live: new Set() };

const spaced = (s: string): string => s.replaceAll("\u00a0", " ").trim();

/** The labels whose captions the text refers to by fields, more often than by words. */
function liveLabels(view: BaseView, labels: readonly string[]): Set<string> {
  const each = blocksIn(view.base).map((blocks) => morelyLive(blocks, [labels.join("\n")], () => liveMore(blocks, labels)));
  return new Set(labels.filter((_, k) => each.reduce((n, own) => n + (own[k] ?? 0), 0) > 0));
}
const morelyLive = keptWith<readonly number[]>();

/** By label, how much oftener the texts of the blocks refer to its captions by fields than by words. */
function liveMore(blocks: readonly ProjectedBlock[], labels: readonly string[]): number[] {
  const texts = blocks.flatMap((b) => ("text" in b ? [b.text] : []));
  const live = texts.flatMap((t) => (t.match(/⟦[^⟦⟧]*⟧/gu) ?? []).flatMap((x) => refShown(x) ?? [])).map(spaced);
  const plain = texts.map((t) => spaced(t.replace(TOKENS, "\uFFFC")));
  const said = (label: string, all: readonly string[]): number =>
    all.reduce((n, t) => n + t.split(new RegExp(`(?<!\\p{L})${label} (?=\\d)`, "u")).length - 1, 0);
  return labels.map((l) => said(l, live) - said(l, plain));
}

/** A caption's label and the words it is known by, and whether its line is new. */
interface Lead {
  readonly label: string;
  readonly shown: string;
  readonly fresh: boolean;
}
const leadsBy = readOfFile<readonly Lead[]>();
const leadsIn = (lines: readonly FolderLine[]): Lead[] =>
  lines.flatMap((line) => {
    const lead = line.kind === "block" ? captionLead(tokensMatchText(line.text)) : null;
    return lead === null || line.kind !== "block" ? [] : [{ label: spaced(lead.label), shown: spaced(lead.shown), fresh: line.anchor === "new" }];
  });

export function captionFacts(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>): CaptionFacts {
  const byLabel = new Map<string, Lead[]>();
  const body = view.base.files.filter((f) => isBody(f.path));
  for (const lead of body.flatMap((f) => leadsBy(view, f.path, now.get(f.path) ?? [], [], () => leadsIn(now.get(f.path) ?? []))))
    byLabel.set(lead.label, [...(byLabel.get(lead.label) ?? []), lead]);
  const named = new Map<string, CaptionTyped>();
  for (const [label, all] of byLabel)
    for (const fresh of [false, true]) {
      const own = all.flatMap((c, k) => (c.fresh === fresh ? [{ shown: c.shown, fresh: c.fresh, label, place: { nth: k + 1, of: all.length } }] : []));
      for (const [shown, [one, ...more]] of Map.groupBy(own, (c) => c.shown))
        if (one !== undefined && more.length === 0) named.set(shown, one);
        else named.delete(shown);
    }
  if (named.size === 0) return NO_CAPTIONS;
  return { named, live: liveLabels(view, [...byLabel.keys()]) };
}

/** The caption that a reference's token on a new line, or among new words, is about; `copied`: it is one the text has. */
export function captionOf(facts: CaptionFacts, shown: string, copied: boolean): CaptionTyped["place"] | null {
  const c = facts.named.get(spaced(shown));
  return c === undefined || (copied && !c.fresh) ? null : c.place;
}

/** The words of `text` that name a caption as the document's fields do, those `had` holds already left out. */
export function captionWords(
  facts: CaptionFacts,
  text: string,
  had: string,
): { readonly at: number; readonly shown: string; readonly caption: CaptionTyped["place"] }[] {
  return [...facts.named].flatMap(([name, c]) =>
    !facts.live.has(c.label)
      ? []
      : [name, name.replace(" ", "\u00a0")].flatMap((shown) =>
          wordPlaces(had, shown).length > 0
            ? []
            : wordPlaces(text, shown).flatMap((at) => {
                const [before, after] = [text.slice(0, at), text.slice(at + shown.length)];
                const part = /\p{L}$/u.test(before) || /^(?:[\p{L}\d]|[-–—.:]\d)/u.test(after);
                const label = before.trim() === "" && !/^,? \p{Ll}/u.test(after);
                const another = ELSEWHERE.test(after) || OF_ANOTHER.test(after) || anotherBefore(before, shown) !== null;
                return part || label || another ? [] : [{ at, shown, caption: c.place }];
              }),
        ),
  );
}
