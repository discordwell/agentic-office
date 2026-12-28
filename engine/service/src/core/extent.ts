// The least and the most of numbers there may be as many of as a sheet has rows: handed to Math.max one by one they
// overflow the stack from some hundred thousand on.

export function least(of: Iterable<number>, or: number = Infinity): number {
  let out = or;
  for (const n of of) if (n < out) out = n;
  return out;
}

export function most(of: Iterable<number>, or: number = -Infinity): number {
  let out = or;
  for (const n of of) if (n > out) out = n;
  return out;
}
