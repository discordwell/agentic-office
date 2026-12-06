// Animations, builds and transitions: a body built one bullet at a time, a picture and a chart that enter whole, the
// chart with its body's last bullet in one click group (PowerPoint's "With Previous"), the title slide's subtitle
// animated as a text shape, and fade and push transitions. The bench's reader reads each effect's target, each
// paragraph range and each build back from p:timing.
import { draw } from "../../xlsx/random.ts";
import type { GAnim, GDeck } from "../model.ts";
import { briefing } from "./briefing.ts";
import { slidesWith, withSlide } from "./edit.ts";

export function motion(o: { readonly seed: number }): { readonly deck: GDeck } {
  const d = draw(o.seed ^ 0x40);
  let deck = briefing({ seed: o.seed, slides: 7, sectionHeaders: false });
  const animate = (i: number, anims: readonly GAnim[], transition?: "fade" | "push"): void => {
    deck = withSlide(deck, i, (s) => ({
      ...s,
      animate: [...(s.animate ?? []), ...anims],
      ...(transition === undefined ? {} : { transition }),
    }));
  };
  const built = d.pick(slidesWith(deck, ["Title and Content"], "Content Placeholder 2"));
  animate(built, [{ piece: "Content Placeholder 2", by: "paragraph" }], "fade");
  for (const i of slidesWith(deck, ["Two Content"], "Picture 3"))
    animate(i, [{ piece: "Picture 3", by: "piece" }]);
  for (const i of slidesWith(deck, ["Two Content"], "Chart 3"))
    animate(
      i,
      [
        { piece: "Content Placeholder 2", by: "paragraph" },
        { piece: "Chart 3", by: "piece", withPrevious: true },
      ],
      "push",
    );
  animate(0, [{ piece: "Subtitle 2", by: "piece" }], "fade");
  return { deck };
}
