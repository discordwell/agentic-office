// A line of a deck's folder as a person reads its words: without the marks that say how they look, a link's address, the
// names of pieces and the signs for tabs and breaks.
const MARKED = /\[([^\]\n]*)\](?:\{[^}\n]*\}|\([^)\s]*\))/gu;
const SIGNS = /\{\w+\}|[|•*]|~~|<\/?(?:u|sup|sub)>|⟦[^⟧]*⟧/gu;

export const plainLine = (line: string): string =>
  line.replace(MARKED, "$1").replace(SIGNS, "").replace(/[⇥↵⍽\s]+/gu, " ").trim();
