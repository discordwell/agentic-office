// xl/metadata.xml (ECMA-376 Part 1, [MS-XLSX] 2.6.80 dynamicArrayProperties): which cm values mark a dynamic
// array. A cell's cm is a 1-based index into <cellMetadata>; its <rc t v> names a metadata type (1-based) and an
// entry of that type's futureMetadata (0-based). Only an XLDAPR entry with fDynamic="1" is a dynamic array.
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { attr, bool, descendants, int, kid, kids } from "./xml.ts";

const XDA = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

export type DynamicTest = (cm: number) => boolean;

/** Without a metadata part, a cm on an array formula is read as a dynamic array: only Excel 365 writes either. */
export const CM_IS_DYNAMIC: DynamicTest = () => true;

function dynamicEntries(t: XmlTokens, root: number, name: string): boolean[] {
  const future = kids(t, root, "futureMetadata").find((f) => attr(t, f, "name") === name);
  if (future === undefined) return [];
  return kids(t, future, "bk").map((bk) =>
    descendants(t, bk, "dynamicArrayProperties", XDA).some((p) =>
      bool(attr(t, p, "fDynamic"), false),
    ),
  );
}

export function dynamicTest(t: XmlTokens): DynamicTest {
  const root = t.root;
  const types = kid(t, root, "metadataTypes");
  const names =
    types === undefined ? [] : kids(t, types, "metadataType").map((m) => attr(t, m, "name") ?? "");
  const cell = kid(t, root, "cellMetadata");
  const blocks = cell === undefined ? [] : kids(t, cell, "bk");
  const futures = new Map<string, boolean[]>();
  return (cm) => {
    const bk = blocks[cm - 1];
    if (bk === undefined) return false;
    return childElements(t, bk).some((rc) => {
      if (localName(tagName(t, rc)) !== "rc") return false;
      const name = names[(int(attr(t, rc, "t")) ?? 0) - 1] ?? "";
      if (name !== "XLDAPR") return false;
      if (!futures.has(name)) futures.set(name, dynamicEntries(t, root, name));
      return futures.get(name)?.[int(attr(t, rc, "v")) ?? -1] === true;
    });
  };
}
