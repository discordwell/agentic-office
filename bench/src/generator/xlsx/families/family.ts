// A family turns a spec into a book and what it declares about it, except the counts, which counts.ts takes from the
// book.
import type { XBook } from "../book.ts";
import type { SheetFixture, SheetSpec } from "../fixture.ts";

export type FamilyDecl = Omit<SheetFixture, "spec" | "counts">;
export type Family = (spec: SheetSpec) => FamilyDecl & { readonly book: XBook };
