// Counted work. Every loop whose length grows with its input adds what it visits, so growth per doubling is read
// from counts and never from a clock.
export interface WorkMeter {
  units: number;
}

export function workMeter(): WorkMeter {
  return { units: 0 };
}
