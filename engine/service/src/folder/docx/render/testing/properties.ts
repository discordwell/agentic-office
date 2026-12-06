// Each returns what failed, empty when the case passes, so a failure names its line.
import type { InlineToken } from "@agentic-office/contracts";
import { readContent } from "../../parse/line.ts";
import { blockContent, type LineContext } from "../lines.ts";
import type { Drawn } from "./arbitrary.ts";
import { charsOf } from "./chars.ts";
import { needlessEscapes } from "./index.ts";

/** Every marker's default style in these cases, so a line is tagged when its style is any other. */
const DEFAULT_STYLE = "Normal";
const DEFAULTS = new Map(["", "#", "##", "###", "-"].map((k) => [k, DEFAULT_STYLE]));

/** A drawn block's META: its style unless the default, "other formatting" for a word without a style mark. */
function metaWanted({ block, styleMarks }: Drawn): string[] {
  const missed = (tokens: readonly InlineToken[]): boolean =>
    tokens.some((t) =>
      t.t === "link"
        ? missed(t.children)
        : t.t === "text" && /\S/u.test(t.text) && styleMarks.some((m) => !t.marks.includes(m)),
    );
  return [
    ...(block.style === DEFAULT_STYLE ? [] : [block.style]),
    ...(missed(block.inline) ? ["other formatting"] : []),
  ];
}

/** A drawn block rendered as a line's content and read back: what differs, and each needless escape. */
export function blockProblems(drawn: Drawn): string[] {
  const { block, styleMarks } = drawn;
  const ctx: LineContext = {
    styleMarks: new Map([[block.anchor, styleMarks]]),
    defaults: DEFAULTS,
    byAnchor: new Map(),
  };
  const content = blockContent(block, ctx);
  const read = readContent(content, true);
  const out: string[] = [];
  if (read.slip !== null) out.push(`${read.slip.code}: ${read.slip.said}`);
  const got = read.content;
  if (got?.k !== "block") return [...out, `read as ${got?.k ?? "nothing"}: ${content}`];
  const marker =
    block.kind === "heading"
      ? { m: "heading", level: block.headingLevel }
      : block.kind === "list_item"
        ? { m: "item", level: (block.list?.level ?? 0) + 1 }
        : null;
  const label = block.list?.label ?? null;
  const want = {
    meta: metaWanted(drawn),
    marker,
    label: label === "" ? null : label,
    chars: charsOf(block.inline, styleMarks),
  };
  const have = { meta: got.meta, marker: got.marker, label: got.label, chars: charsOf(got.text) };
  if (JSON.stringify(have) !== JSON.stringify(want))
    out.push(`${content} read back as ${JSON.stringify(have)}, not ${JSON.stringify(want)}`);
  return [...out, ...needlessEscapes(content, (c) => JSON.stringify(readContent(c, true)))];
}
