// Words read as in the language a [lang es-ES] before them says: each takes it as its own [words]{lang es-ES} would
// give it, but words whose own braces say another.
import type { InlineToken } from "@agentic-office/contracts";
import { FACED } from "@agentic-office/contracts/marks";

export function inLanguage(tokens: readonly InlineToken[], lang: string | null): InlineToken[] {
  if (lang === null) return [...tokens];
  return tokens.map((t): InlineToken => {
    if (t.t === "link") return { ...t, children: inLanguage(t.children, lang) };
    if (t.t !== "text" && t.t !== "tab" && !(t.t === "atom" && FACED.has(t.atom))) return t;
    return { ...t, look: { lang, ...t.look } };
  });
}
