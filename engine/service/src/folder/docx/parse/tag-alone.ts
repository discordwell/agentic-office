// header-footer.md written with a header's or footer's [ ] alone on its line and its words on the new lines under it,
// as "[section 1 · header]" then "Ferry notes": each such line reads as that [ ]'s own line, "[section 1 · header]
// Ferry notes", one paragraph each, until a line with a [ ] of its own, an anchored line or a ↳ line. The [ ] alone
// then holds no line of its own. Line numbers stay as written, so a refusal names the line the agent wrote.

/** A placement's [ ] alone, as [section 1 · footer · right-aligned]. */
const ALONE = /^\[sections? \d+(?:, \d+)* · [^\]]+\]$/u;
/** A line that ends the lines under a [ ] alone: another placement, an anchored line, a ↳ line. */
const ENDS = /^(?:\[sections? \d|\{[0-9a-z]{6}\}|\s*↳)/u;

/** The text with each new line under a [ ] alone written as that [ ]'s line, and the [ ] alone left empty. */
export function tagsJoined(text: string): string {
  const lines = text.split("\n");
  let tag: string | null = null;
  let at = -1;
  const out = [...lines];
  lines.forEach((raw, k) => {
    const line = raw.trimEnd();
    if (ALONE.test(line)) [tag, at] = [line, k];
    else if (ENDS.test(line)) tag = null;
    else if (tag !== null && line.trim() !== "") {
      out[k] = `${tag} ${line.trimStart()}`;
      out[at] = "";
    }
  });
  return out.join("\n");
}
