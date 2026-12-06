// What a note of ours names in its /NM after its own name (write.ts), which the read reports back: the field it is on,
// the black box it is about, the printed place it is written in, or that it marks the place after its words.

/** Between a note's own name and the full name of the field it is on, in its /NM. */
export const NOTE_ON = "-on-";
/** Between a note's own name and the place of the black box it is about among its page's boxes, in its /NM. */
export const NOTE_BOX = "-box-";
/** At the end of the /NM of a note that marks the place just after its words. */
export const NOTE_AFTER = "-after";

/** Between a note's own name and the order of the printed place it is written in among its page's places. */
export const NOTE_IN = "-in-";

const indexAfter = (nm: string | null, mark: string): number | null => {
  const m = nm === null ? null : new RegExp(`${mark}(\\d+)$`, "u").exec(nm);
  return m?.[1] === undefined ? null : Number(m[1]);
};

/** The black box a note of ours is about, by its place among its page's boxes; null when it names none. */
export const boxNamed = (nm: string | null): number | null => indexAfter(nm, NOTE_BOX);

/** The printed place a note of ours is written in, by its order among its page's places; null when it names none. */
export const placeNamed = (nm: string | null): number | null => indexAfter(nm, NOTE_IN);
