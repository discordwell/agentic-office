// A rule on each of its cases in one test: every case that breaks it is told, not the first alone.
type Of<T extends readonly unknown[]> = readonly (readonly [...T])[];
type Holds<T extends readonly unknown[]> = (...c: T) => unknown;

/** One rule on each of its cases, a case's first item its name: every case that breaks it is told by name. */
export async function each<A>(cases: Of<[A]>, holds: Holds<[A]>): Promise<void>;
export async function each<A, B>(cases: Of<[A, B]>, holds: Holds<[A, B]>): Promise<void>;
export async function each<A, B, C>(cases: Of<[A, B, C]>, holds: Holds<[A, B, C]>): Promise<void>;
export async function each<A, B, C, D>(cases: Of<[A, B, C, D]>, holds: Holds<[A, B, C, D]>): Promise<void>;
export async function each<A, B, C, D, E>(cases: Of<[A, B, C, D, E]>, holds: Holds<[A, B, C, D, E]>): Promise<void>;
export async function each<C extends readonly unknown[]>(cases: readonly C[], holds: (...c: C) => unknown): Promise<void> {
  const broken: string[] = [];
  for (const c of cases)
    try {
      await holds(...c);
    } catch (error) {
      broken.push(`${String(c[0])}: ${error instanceof Error ? error.message : String(error)}`);
    }
  if (broken.length > 0) throw new Error(broken.join("\n\n"));
}
