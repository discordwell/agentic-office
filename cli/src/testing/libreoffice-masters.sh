#!/bin/sh
# Makes libreoffice-masters.pptx, a deck as LibreOffice 24.2 saves one: a master of its own for each layout, every
# theme of one name, prompts of its own ("<footer>", "Footer") in the footer places that hold no words, and a footer
# and a number on slides 2 and 3 with their boxes written on the slides. Slide 1 is a cover and slide 4 a slide of the
# layout with no footer place. Run: sh libreoffice-masters.sh <ao> <out.pptx>
set -e
dir=$(mktemp -d)
deck="$dir/deck.pptx"
"$1" new "$deck" > "$dir/said"
md="$deck.ao"
sed 's/^footer:.*/footer: Orvane slipway, spring/' "$md/deck.md" > "$dir/deck.md"
cp "$dir/deck.md" "$md/deck.md"
printf '# slide · layout "Title and Content"\ntitle: Skelder at dusk\ncontent:\n  • Skelder dries at low water\n  • Zorbel holds until noon\n' > "$md/slides/02.md"
printf '# slide · layout "Two Content"\ntitle: Two ways round\nleft:\n  • By Brannoch\nright:\n  • By Tarnhollow\n' > "$md/slides/03.md"
printf '# slide · layout "Blank"\ntext box · x 0.60 y 1.00 w 8.00 h 0.60 · text 18 pt: Zorbel from the bank\n' > "$md/slides/04.md"
"$1" save "$deck" >> "$dir/said"
"$1" close "$deck" >> "$dir/said"
mkdir "$dir/lo"
soffice --headless --convert-to pptx --outdir "$dir/lo" "$deck" >> "$dir/said"
cp "$dir/lo/deck.pptx" "$2"
rm -r "$dir"
