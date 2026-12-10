// The seeded draws and the invented names the families use. People, places and programs are invented; surnames are
// built from syllables so that no name is drawn from a list of real people.

export interface Draw {
  /** In [0, 1). */
  next(): number;
  int(lo: number, hi: number): number;
  pick<T>(list: readonly T[]): T;
  /** A copy in a seeded order. */
  shuffle<T>(list: readonly T[]): T[];
}

/** mulberry32: small, fast and the same on every platform. */
export function draw(seed: number): Draw {
  let a = seed >>> 0;
  const next = (): number => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const int = (lo: number, hi: number): number => lo + Math.floor(next() * (hi - lo + 1));
  return {
    next,
    int,
    pick: <T>(list: readonly T[]): T => {
      const v = list[Math.floor(next() * list.length)];
      if (v === undefined) throw new Error("pick from an empty list");
      return v;
    },
    shuffle: <T>(list: readonly T[]): T[] => {
      const out = [...list];
      for (let i = out.length - 1; i > 0; i--) {
        const j = Math.floor(next() * (i + 1));
        [out[i], out[j]] = [out[j] as T, out[i] as T];
      }
      return out;
    },
  };
}

/** FNV-1a, 32 bits: a matrix file's seed comes from its id, so adding a file never moves another's bytes. */
export function seedOf(id: string): number {
  let h = 0x811c9dc5;
  for (const ch of new TextEncoder().encode(id)) h = Math.imul(h ^ ch, 0x01000193) >>> 0;
  return h;
}

export const FUNDS: readonly string[] = ["General", "Water", "Sewer", "Storm"];

const WORKS = [
  "Street sweeping",
  "Hydrant flushing",
  "Main breaks",
  "Lift station power",
  "Inlet cleaning",
  "Pipe televising",
  "Root cutting",
  "Basin dredging",
  "Force main repair",
  "Meter reading",
  "Grit removal",
  "Pothole patching",
  "Ditch mowing",
  "Valve exercising",
  "Crosswalk repainting",
  "Sludge hauling",
  "Sidewalk grinding",
  "Fleet fuel",
  "Main relining",
  "Lateral repair",
  "Fleet tires",
  "Backflow testing",
  "Pond clearing",
  "Signal timing",
  "Streetlight relamping",
  "Trash rack cleaning",
  "Manhole lining",
  "Odor control",
  "Flow monitoring",
  "Culvert survey",
  "Outfall repair",
  "Grease outreach",
];
const AREAS = ["north", "south", "east", "west", "central", "harbor", "ridge", "mill"];

/** `n` distinct line names: works, then works in an area, in a seeded order. */
export function lineNames(d: Draw, n: number): string[] {
  const all = WORKS.flatMap((w) => [w, ...AREAS.map((a) => `${w}, ${a}`)]);
  const shuffled = d.shuffle(all);
  const out = shuffled.slice(0, n);
  for (let i = out.length; i < n; i++) out.push(`${shuffled[i % shuffled.length] ?? "Line"} ${i}`);
  return out;
}

const FIRST = [
  "Avery",
  "Blake",
  "Casey",
  "Dana",
  "Emery",
  "Finley",
  "Gray",
  "Harper",
  "Indra",
  "Jules",
  "Kendall",
  "Logan",
  "Morgan",
  "Nico",
  "Oakley",
  "Parker",
  "Quinn",
  "Reese",
  "Sasha",
  "Taylor",
];
const SYLLABLES = [
  "var",
  "nel",
  "os",
  "ter",
  "by",
  "quil",
  "lan",
  "dro",
  "mest",
  "ain",
  "cor",
  "vik",
  "pel",
  "ru",
  "sard",
];

/** An invented person's name: a common first name and a surname of three syllables. */
export function personName(d: Draw): string {
  const s = `${d.pick(SYLLABLES)}${d.pick(SYLLABLES)}${d.pick(SYLLABLES)}`;
  return `${d.pick(FIRST)} ${s.charAt(0).toUpperCase()}${s.slice(1)}`;
}

export const UNITS: readonly string[] = [
  "Operations",
  "Engineering",
  "Customer service",
  "Fleet",
  "Planning",
  "Finance",
];
export const REGIONS: readonly string[] = ["North", "South", "East", "West"];
export const PRODUCTS: readonly string[] = ["Valve", "Meter", "Pipe", "Hydrant", "Pump", "Sensor"];

/** A date serial in the 1900 system for days after 2026-01-01. Serial 46023 is 2026-01-01. */
export const serial2026 = (days: number): number => 46023 + days;
