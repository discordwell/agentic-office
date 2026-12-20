// A line made by hand to look like a heading: a short line a save wrote with its own bold or a larger size and its
// own spacing, in a document whose headings use a heading style, reads as a heading on the page but not to a reader
// that lists headings. A line that shares its look with the line before or after it is one of a run of like lines,
// and a line with no text line after it heads nothing: neither is said.

/** A paragraph's own spacing and alignment words, as styles.md writes them. */
const SPACING =
  /^(?:\d+(?:\.\d+)? pt (?:before|after)|line \d+(?:\.\d+)?|keep with next|page break before|centered|right-aligned)$/u;
/** A face word, an own indent or tab stops: words of a line's look that name no style. */
const LOOK =
  /(?:^| )\d+(?:\.\d+)? pt$|^colou?r |^highlight |^lang |^font |^indent |^right indent |^first line |^hanging |^tabs /u;
/** An indent or tab stops in points, which is no type size. */
const PLACE = /^(?:indent|right indent|first line|hanging|tabs) /u;
const SIZE = /(?:^| )(\d+(?:\.\d+)?) pt$/u;
const LINE = /^(?:\{[0-9a-z]{6}\} )?(?:\[([^\]]*)\] )?(.*)$/u;
const HEADING_ROW = /^(#{1,9})\s+([^·]+?)(?: · .*)? · (\d+) lines?$/u;
const NORMAL_ROW = /^no marker\s+[^·]+? · (?:[^·]*? )?(\d+(?:\.\d+)?)(?: bold| italic)*(?: ·|$)/u;
/** Longer than this, a line is text, not a heading. */
const SHORT = 80;

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** The heading styles styles.md lists with lines, most used first: each one's marker and name. */
function headingStyles(styles: string): { readonly marker: string; readonly style: string }[] {
  return styles
    .split("\n")
    .flatMap((l) => {
      const m = HEADING_ROW.exec(l.trimEnd());
      return m === null || Number(m[3]) === 0
        ? []
        : [{ marker: m[1] ?? "#", style: (m[2] ?? "").trim(), count: Number(m[3]) }];
    })
    .sort((a, b) => b.count - a.count);
}

/** A line's look words and its words. */
function partsOf(line: string): { readonly meta: string[]; readonly words: string } {
  const m = LINE.exec(line);
  return {
    meta: m?.[1]?.split(" · ").map((w) => w.trim()) ?? [],
    words: (m?.[2] ?? "").trim(),
  };
}

/** Whether a line's look and words make it look like a heading by hand: short, bold or larger, and spaced. */
function handMade(line: string, size: number | null): boolean {
  const { meta, words } = partsOf(line);
  if (/^(?:#|-|\||↳|⟦|\{)/u.test(words) || meta.some((w) => !SPACING.test(w) && !LOOK.test(w)))
    return false;
  const plain = words.replace(/\*\*|<\/?u>|\\/gu, "").trim();
  if (plain === "" || plain.length > SHORT) return false;
  const bold = /^\*\*[^*].*\*\*$/u.test(words);
  const larger =
    size !== null &&
    meta.some((w) => !PLACE.test(w) && !SPACING.test(w) && Number(SIZE.exec(w)?.[1] ?? "0") > size);
  return (bold || larger) && meta.some((w) => SPACING.test(w));
}

/** Whether the line at k of a file's lines heads text: no line beside it shares its look, and a text line follows. */
function heads(lines: readonly string[], k: number): boolean {
  const shown = (j: number): boolean => !/^\s*↳ /u.test(lines[j] ?? "");
  const near = (step: number): string | undefined => {
    let j = k + step;
    while (j >= 0 && j < lines.length && !shown(j)) j += step;
    return lines[j];
  };
  const look = partsOf(lines[k] ?? "").meta.join(" · ");
  const [before, after] = [near(-1), near(1)];
  const alike = (l: string | undefined): boolean =>
    l !== undefined && partsOf(l).meta.join(" · ") === look;
  const text = after === undefined ? "" : partsOf(after).words;
  return !alike(before) && !alike(after) && text !== "" && !/^(?:#|⟦)/u.test(text);
}

/**
 * The receipt's words for the lines this save wrote that look like headings only by their own look, once, with the
 * heading style the document uses; none when there are none or the document uses no heading style.
 */
export function handHeadings(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): string[] {
  const styles = now.get("styles.md") ?? base.get("styles.md") ?? "";
  const top = headingStyles(styles)[0];
  if (top === undefined) return [];
  const normal = NORMAL_ROW.exec(styles.split("\n").find((l) => l.startsWith("no marker")) ?? "");
  const size = normal === null ? null : Number(normal[1]);
  const had = new Set([...base].filter(([p]) => isBody(p)).flatMap(([, t]) => t.split("\n")));
  const hits = [...now]
    .filter(([path]) => isBody(path))
    .flatMap(([path, text]) => {
      const lines = text.split("\n");
      return lines.flatMap((l, k) =>
        had.has(l) || !handMade(l, size) || !heads(lines, k) ? [] : [`${path} line ${k + 1}`],
      );
    });
  if (hits.length === 0) return [];
  const one = hits.length === 1;
  return [
    `Made to look like ${one ? "a heading" : "headings"} by hand: ${hits.slice(0, 5).join(", ")}${hits.length > 5 ? ` and ${hits.length - 5} more` : ""}. Readers that list headings, such as a table of contents, a navigation pane or a screen reader, will not see ${one ? "it" : "them"}: this document's headings use ${top.style}, written as a ${top.marker} line.`,
  ];
}
