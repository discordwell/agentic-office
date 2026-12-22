// The papers a sheet names, by ECMA-376 Part 1 18.3.1.63's paperSize: the name Excel shows, and the size in points,
// portrait.
export interface Paper {
  readonly name: string;
  readonly w: number;
  readonly h: number;
}

const LETTER: Paper = { name: "Letter", w: 612, h: 792 };
const PAPERS: ReadonlyMap<number, Paper> = new Map([
  [1, LETTER],
  [3, { name: "Tabloid", w: 792, h: 1224 }],
  [5, { name: "Legal", w: 612, h: 1008 }],
  [7, { name: "Executive", w: 522, h: 756 }],
  [8, { name: "A3", w: 841.9, h: 1190.6 }],
  [9, { name: "A4", w: 595.3, h: 841.9 }],
  [11, { name: "A5", w: 419.5, h: 595.3 }],
]);

/** The paper a paperSize names; one not known here by its number, reckoned as Letter. */
export const paperNamed = (size: number): Paper =>
  PAPERS.get(size) ?? { ...LETTER, name: `paper size ${size}` };

/** The paperSize of a name, "A4" or "US Letter"; undefined for none. */
export function paperSizeOf(name: string): number | undefined {
  const plain = name.toLowerCase().replace(/^us /u, "");
  const known = [...PAPERS].find(([, p]) => p.name.toLowerCase() === plain)?.[0];
  const size = Number(/^paper size (\d{1,5})$/u.exec(plain)?.[1] ?? 0);
  return known ?? (size > 0 ? size : undefined);
}
