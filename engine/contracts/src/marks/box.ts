// A check box as a line shows it: ⟦check box ☒⟧ ticked, ⟦check box ☐⟧ not. The token shows the box's state,
// which Word reads, for a content control's box and a form field's alike; a tick is the one character.

export const BOX_ON = "☒";
export const BOX_OFF = "☐";

/** The token's words for a box in this state. */
export const boxLabel = (checked: boolean): string => `check box ${checked ? BOX_ON : BOX_OFF}`;

const BOX = /^⟦check box ([☐☒])⟧$/u;

/** The state a token shows, or null when it is not a check box's. */
export function boxState(token: string): boolean | null {
  const m = BOX.exec(token);
  return m === null ? null : m[1] === BOX_ON;
}
