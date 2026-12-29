# Arcanula ロゴとヘッダー

[README](../../README.md) では、通常は白背景のヘッダーを使い、ダークモードでは濃紺のヘッダーに切り替えます。

![Arcanula のロゴと製品名。白地の両端に薄い罫線、右側に緑のセル選択枠](arcanula-header-light.png)

[ヘッダーの PNG を開く](arcanula-header-light.png)（2172 × 724 px、3∶1）

## ロゴ

<img src="arcanula-logo.png" alt="表計算のマス目をページに見立てた魔導書と、星を抱く頭文字の A" width="180">

[透過 PNG を開く](arcanula-logo.png)（1254 × 1254 px）

<details>
<summary>ダークモードのヘッダーを見る</summary>

![Arcanula — Where Formulas Become Spells.](arcanula-header.png)

3 つの参照セルから結果セルに光を集め、`SUM` が発動する瞬間を描いています。

[横長 PNG を開く](arcanula-header.png)（2172 × 724 px、3∶1）

</details>

## 生成プロンプト

内蔵の画像生成ツールでロゴを作成し、その画像をヘッダーの参照画像に使いました。以下は再利用しやすいように、画風の説明を一部整えたプロンプトです。

<details>
<summary>ロゴ（背景透過）</summary>

```text
Use case: logo-brand
Create one original, polished, square, standalone transparent emblem for Arcanula, an open-source project where spreadsheet formulas cast spells. Give it the precision of a modern Japanese publisher’s emblem with a subtle fantasy motif, recognizable even at tiny sizes.
A bold capital A rises from an open spellbook whose two splayed pages are made from a small geometric grid of spreadsheet cells. The two pointed, folded teal strokes forming the legs of the A flow seamlessly into the angular book wings at the bottom. One brilliant warm-gold four-point magic star in the negative space of the A. A restrained thin broken gold circle with a few diamond compass points frames it from behind like an astrolabe. Make the A and book ONE distinctive integrated silhouette, precise symmetry, generous clean negative space. Geometric hard-edged vector-like shapes, confident thick-to-thin strokes, limited flat facets of luminous jade, turquoise, dark ink blue and warm champagne gold. Dark ink contour under bright strokes for excellent contrast on light and dark surfaces. Understated detail. A flat, perfectly front-facing digital graphic.
Transparent empty canvas and transparent cutouts, crisp alpha edges. Center the entire complete emblem with even small safety margins, fill about 86% of frame. Only the monogram A in the artwork. No wordmark or additional text, no numbers, no UI, no square tile behind the symbol, no backdrop, no glow haze, shadows, gradient background, mockup, textures or watermark.
```

</details>

<details>
<summary>白背景のヘッダー（参照画像 arcanula-logo.png）</summary>

```text
Use case: logo-brand
Output a single ultra-wide 3:1 horizontal GitHub README header for Arcanula. This is a new minimalist software product banner. Quiet, clean, contemporary Japanese graphic design for an open source developer tool.
Image 1 is the final approved brand mark. Place it as provided, preserving the precise original shape and colors including its golden ring, dark outlines, bright teal facets, gridded book, central gold star and four diamonds. Keep the logo intact. Do not redesign or add anything to the emblem.
Composition: a single compact horizontal lockup, centered vertically and horizontally as one unit, spanning about 56% of the canvas width, with lots of generous clean space. The emblem is on the left, sized to about 42% of the banner's height. Beside it to the right, with a considered small gap, the single word "Arcanula" (A r c a n u l a, title case, exact spelling). Bold clean contemporary neo-grotesk sans-serif, e.g. Inter Tight semibold, a carefully kerned software wordmark in solid very dark ink navy. No serifs or ornamental letterforms. Keep the word and emblem balanced with the visual center of the lettering aligned to the middle of the symbol.
Background: flat crisp white. A beautifully understated hint of spreadsheet geometry ONLY at the far left and far right edges, very light hairline neutral grey rules forming a handful of wide horizontal rectangular cells aligned straight to the canvas, fading to pure white towards the center. One discrete cell outlined in thin emerald with a tiny square fill handle in its bottom right corner, positioned in the faint right edge grid, aligned to the grid. Each outer edge is very low contrast and airy. Blank white behind and around the entire brand lockup.
Only text is "Arcanula". No tagline, no badges, no UI chrome, no other text, no numbers, no illustration, no 3D, no deep background, no light or shadow effects, no particles, no streams, no extra stars or magical motifs outside the emblem. Professional, crisp flat 2D design.
```

</details>

<details>
<summary>初案のヘッダー（参照画像 arcanula-logo.png）</summary>

```text
Use case: ads-marketing
Asset type: ultra-wide, full-bleed GitHub README header artwork. Create a single finished panoramic image in a 3:1 landscape aspect ratio, as wide as possible. No surrounding mockup, no borders, no letterboxing.
Input image 1: the approved transparent Arcanula brand symbol to place unchanged at the left. Maintain the emerald faceted capital A, open cream book with its gridded pages, gold four-point star in the A, and the broken gold compass ring. Show it once.
Make an elegant, beautifully typeset fantasy software title banner with the restrained craftsmanship of a finely bound fantasy novel. Brand lockup occupies the left 60% on quiet deep ink-blue space. Center it vertically, generously spaced from the edges. Place the supplied flat emblem at far left at about 49% of the canvas height. Immediately to its right set the word "Arcanula" (capital A then r c a n u l a, exact mixed case, one word) in very large, exquisitely kerned, luminous warm ivory lettering. Use a sophisticated bookish high-contrast serif with subtly chiseled, calligraphic terminals and beautiful capital A. Immediately below the title center the exact line "Where Formulas Become Spells." in smaller, highly legible, well-spaced champagne gold lettering. No quotes. Make these two lines the only text, perfectly spelled, high contrast and readable at README preview scale.
The right 40% is a cinematic, finely illustrated visual metaphor: a dark translucent spreadsheet stretching in perspective across the lower right in fine ruled rectangular rows and columns, lit from within. Three distinct glowing jade cell outlines each release a ribbon of turquoise and gold magic, gracefully converging at a single radiant warm gold four-point star above a result cell. Delicate concentric astrolabe rings in foreshortened perspective hover horizontally above that result cell, tiny precise gold ticks and diamonds on their rims, suspended motes of emerald starlight, painterly atmospheric depth. Keep the spreadsheet clean with no writing in it. Render sumptuous, luminous, airy curved light trails against a deep midnight teal to inky navy backdrop. Gentle texture, subtle light falloff. The eye should feel the three cells combining into one spell. Keep the magic away from the words; uncluttered generous negative space. No characters, no second book, no app UI, no additional text, no Microsoft branding, no watermark.
```

</details>
