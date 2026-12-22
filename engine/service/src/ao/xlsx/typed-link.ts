// A link as it is typed in a cell's words, `[Tide tables](https://tides.example)`, by an address or a place after a #.
const TYPED = /\[([^\][]+)\]\(<?((?:https?|ftp|file|mailto|tel|sms):[^\s>]+?|www\.[^\s>]+?|#[^)>]+)>?\)(?!\))/giu;

/** The words of a text that types links and where the first goes, with how many it types; null where it types none. */
export function typedLink(text: string): { readonly words: string; readonly to: string; readonly links: number } | null {
  const all = [...text.matchAll(TYPED)];
  const [one] = all;
  if (one === undefined || /^['=]/u.test(text)) return null;
  return { words: text.replace(one[0], one[1] ?? ""), to: one[2] ?? "", links: all.length };
}
