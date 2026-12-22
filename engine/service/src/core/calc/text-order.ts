// How Excel stands two texts: case passed over, an accented letter right after its plain one, a hyphen and an
// apostrophe passed over but where nothing else tells the two texts apart.
export const COLLATOR: Intl.Collator = new Intl.Collator("en", { sensitivity: "accent" });
export const bare = (s: string): string => s.replace(/[-'\u00ad\u2010\u2011\u2019]/gu, "");

/** Below 0 where `a` goes first, 0 where the two have one place; the one with more signs passed over goes last. */
export const compareTexts = (a: string, b: string): number =>
  COLLATOR.compare(bare(a), bare(b)) || (a.length - bare(a).length) - (b.length - bare(b).length);
