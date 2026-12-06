// The class of a face that pack 1 does not measure, for its fallback: the names of 40 fonts common in real files, and
// others of the Office and Windows sets by their design (inferred). A name not listed is sans.

export type FaceClass = "sans" | "serif" | "mono";

const SERIF = [
  "times new roman",
  "times",
  "georgia",
  "cambria",
  "cambria math",
  "liberation serif",
  "palatino linotype",
  "palatino",
  "book antiqua",
  "bookman old style",
  "century schoolbook",
  "garamond",
  "constantia",
  "baskerville old face",
  "bodoni mt",
  "bell mt",
  "calisto mt",
  "goudy old style",
  "perpetua",
  "rockwell",
  "sylfaen",
  "aggalleon-bold",
  "algerian",
  "informal roman",
  "caladea",
  "gelasio",
  "noto serif",
  "dejavu serif",
  "linux libertine g",
];

const MONO = [
  "courier new",
  "courier",
  "consolas",
  "lucida console",
  "lucida sans typewriter",
  "andale mono",
  "liberation mono",
  "dejavu sans mono",
  "menlo",
  "monaco",
  "cascadia code",
  "cascadia mono",
];

const CLASSES: ReadonlyMap<string, FaceClass> = new Map<string, FaceClass>([
  ...SERIF.map((n): [string, FaceClass] => [n, "serif"]),
  ...MONO.map((n): [string, FaceClass] => [n, "mono"]),
]);

/** The class a face name belongs to, from the font table's family when the file gave one. */
export function classOf(name: string, family: FaceClass | null): FaceClass {
  return family ?? CLASSES.get(name.trim().toLowerCase()) ?? "sans";
}
