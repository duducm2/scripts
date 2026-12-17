# Gemini Web Grocery Icon Sprite-Sheet Kit

## How to Generate & Slice

1. Open **Google Gemini** on the web (`gemini.google.com`).
2. Attach **`style_reference.png`** (in this folder) to your chat.
3. Copy and send **`prompts/sheet_01.txt`** through **`prompts/sheet_10.txt`** (one sheet per message; start a fresh chat or keep `style_reference.png` attached if style drifts).
4. Save each generated image into **`incoming/`** named **`sheet_01.png` .. `sheet_10.png`** (`.png`, `.webp`, or `.jpg` all work).
5. Run preview slicing (checks alignment & transparency without touching live icons):
   ```powershell
   py -3 C:\Users\fie7ca\Documents\scripts\tasks\python\slice_grocery_sheets.py
   ```
6. Inspect `_gemini_sheets/preview/sheet_XX_preview.png`. If any cell clipped or missed an item, regenerate just that sheet.
7. Apply the sliced 256×256 RGBA icons live (old web photos are backed up to `backup_photos/`):
   ```powershell
   py -3 C:\Users\fie7ca\Documents\scripts\tasks\python\slice_grocery_sheets.py --apply
   ```

---

## sheet_01 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_01.txt` → save image as `incoming/sheet_01.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_01):
- Row 1, Left: Peanut butter (chocolate) — Glass jar of rich dark-chocolate peanut butter with melted chocolate swirl and whole peanuts at the base
- Row 1, Center: Peanut butter (hazelnut & cocoa) — Glass jar of creamy hazelnut-cocoa nut butter with two whole hazelnuts and cacao nibs beside it
- Row 1, Right: Ground coffee — Kraft coffee pouch beside a small ceramic scoop overflowing with finely ground dark-roast coffee
- Row 2, Left: Rolled oats (thick flakes) — Rustic ceramic bowl heaped with large, thick whole rolled oat flakes and a wooden spoon
- Row 2, Center: Oat flour — Small linen sack and wooden scoop filled with fine pale-cream stone-ground oat flour
- Row 2, Right: Granulated cashew nuts (Xerém) — Small wooden bowl heaped with crunchy golden crushed and granulated roasted cashew bits (xerem)
- Row 3, Left: Brazil nuts — Cluster of 4 large peeled creamy-white crescent Brazil nuts with dark brown papery skin patches
- Row 3, Center: Sliced almonds (raw) — Small stoneware dish filled with thin papery-white raw sliced almond flakes with tan edges
- Row 3, Right: Oatcakes (super seeds) — Stack of 4 golden-baked round crispy oatcakes visibly studded with flax, pumpkin, and sesame seeds
```

## sheet_02 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_02.txt` → save image as `incoming/sheet_02.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_02):
- Row 1, Left: Oatcakes (vegan cheese) — Stack of 4 golden cheddar-tinted savory round oatcake biscuits with a wedge of vegan cheese beside them
- Row 1, Center: Rice crackers (cheese) — Small pile of round puffed white-rice crackers dusted in warm golden cheddar cheese seasoning
- Row 1, Right: Rice crackers (onion) — Small pile of round puffed whole-grain rice crackers flecked with dried green scallion and herb bits
- Row 2, Left: Light toast — Neat stack of 4 crisp rectangular golden-toasted light melba toast slices
- Row 2, Center: Nuts bar (banana & walnuts) — Half-unwrapped chewy whole-nut granola bar showing walnuts, almonds, and dried banana chunks
- Row 2, Right: Cashew & oat barista milk — Tall matte-cream barista carton and steamed glass cup topped with silky cashew-oat milk microfoam
- Row 3, Left: Almond milk — Tall sleek carton of almond milk beside a clear glass of white almond milk and two whole almonds
- Row 3, Center: Concentrated cashew milk — Stout apothecary-style glass bottle of thick velvety concentrated cashew milk with two cashew nuts
- Row 3, Right: Dog pee pads — Neatly folded square light-blue and white quilted puppy training pee pad beside a tidy folded stack
```

## sheet_03 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_03.txt` → save image as `incoming/sheet_03.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_03):
- Row 1, Left: Vitamin D3 + K2 — Amber glass supplement bottle with gold cap labeled subtly by two golden oil softgels and sun emblem
- Row 1, Center: Vitamin D3 (standalone) — Small amber glass dropper/softgel vitamin bottle with golden translucent oil softgel capsules beside it
- Row 1, Right: Date syrup — Ribbed glass squeeze bottle pouring dark caramel-amber date syrup beside two shiny brown dates
- Row 2, Left: Wasabi roasted peas — Small ceramic bowl filled with bright matte wasabi-green crunchy roasted green peas
- Row 2, Center: Unsweetened coconut flakes — Wooden bowl piled with large ribbons of crisp toasted snowy-white unsweetened coconut flakes
- Row 2, Right: Roasted corn (Mustard & honey) — Small ceramic dish heaped with golden-yellow crunchy roasted corn kernels glazed in warm honey-mustard tone
- Row 3, Left: Canned peas — Classic tin can with open ring-pull lid revealing bright green sweet peas in clear brine
- Row 3, Center: Whole Gordal olives (with pit) — Glass brine jar packed with plump whole bright-green Gordal olives
- Row 3, Right: Deodorant roll-on (scented) — Sleek matte-silver and navy roll-on deodorant bottle with smooth spherical roller applicator at top
```

## sheet_04 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_04.txt` → save image as `incoming/sheet_04.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_04):
- Row 1, Left: Paper towels — Pair of fluffy embossed white kitchen paper towel rolls standing upright with a soft fluttering sheet
- Row 1, Center: Facial tissues (pocket packs) — Two neat compact folded travel-size pocket packs of soft white facial tissues
- Row 1, Right: Facial tissues (boxes) — Clean minimalist teal-and-white rectangular facial tissue dispenser box with one soft white tissue pulled up
- Row 2, Left: Facial cleanser — Clean white-and-blue dermatological pump bottle of gentle gel facial cleanser with a clear soap droplet
- Row 2, Center: Body sunscreen — Tall sunny-yellow and white flip-top lotion bottle of body sunscreen
- Row 2, Right: Leave-in styling cream — Curvy pearl-white pump bottle of glossy leave-in hair styling cream
- Row 3, Left: Hair mask — Wide round matte terracotta-and-cream screw-top tub of rich nourishing hair mask
- Row 3, Center: Chia seeds — Small white porcelain dish mounded with glossy black and grey speckled whole chia seeds and a wooden scoop
- Row 3, Right: Pumpkin seeds — Small bowl heaped with flat oval emerald-green hulled raw pepita pumpkin seeds
```

## sheet_05 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_05.txt` → save image as `incoming/sheet_05.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_05):
- Row 1, Left: Psyllium husk — Wooden bowl and brass scoop filled with fluffy pale-beige fibrous psyllium husk flakes
- Row 1, Center: Soy sauce (Shoyu) — Iconic tabletop glass dispenser bottle of deep dark-amber soy sauce (shoyu) with a small ceramic dipping dish
- Row 1, Right: White miso (Shiro) — Traditional ceramic pot filled with smooth pale golden-beige fermented white shiro miso paste and wooden paddle
- Row 2, Left: Red miso (Aka) — Traditional stoneware crock filled with rich dark terracotta-brown fermented red aka miso paste
- Row 2, Center: Chamomile tea — Clear glass mug of golden herbal chamomile tea beside dried white-and-yellow chamomile flower blossoms
- Row 2, Right: Fennel tea — Glass teacup of pale straw-gold herbal tea beside feathery green fennel seeds
- Row 3, Left: Mint tea — Glass cup of emerald-tinted herbal infusion with fresh crinkled green peppermint leaves beside it
- Row 3, Center: Oregano — Small glass spice jar with cork/metal lid filled with fragrant dried green Mediterranean oregano leaves
- Row 3, Right: Himalayan pink salt — Clear crystal-glass shaker and chunky rose-coral mineral salt crystals on a wooden spoon
```

## sheet_06 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_06.txt` → save image as `incoming/sheet_06.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_06):
- Row 1, Left: Synthetic dish sponges — Neat stack of 3 classic rectangular two-tone yellow foam and dark-green scouring kitchen dish sponges
- Row 1, Center: Natural loofah sponges (Bucha vegetal) — Two fibrous cream-tan cylindrical natural dried loofah sponges (bucha vegetal) cut to hand size
- Row 1, Right: Produce plastic bags — Crisp perforated roll of translucent pale frosted-white plastic produce grocery bags
- Row 2, Left: Lint roller refills — Stack of 3 white sticky spiral-wound adhesive lint roller replacement refills next to one roller handle
- Row 2, Center: Fridge air filter — Rectangular dark-charcoal pleated HEPA and activated-carbon refrigerator air filter cartridge
- Row 2, Right: Mach3 razor blades — Sleek blue-and-silver pack holding four triple-blade Mach-style razor cartridge heads
- Row 3, Left: Dog dewormer — Clean crisp white-and-teal veterinary chewable tablet box with a subtle paw silhouette emblem and two bone-shaped tablets
- Row 3, Center: Laundry detergent (5L–7L) — Large ergonomic sky-blue 5-liter laundry detergent jug with handle and translucent measuring cap
- Row 3, Right: Dishwasher rinse aid — Curved translucent-blue bottle of crystal-clear dishwasher rinse aid
```

## sheet_07 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_07.txt` → save image as `incoming/sheet_07.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_07):
- Row 1, Left: Baking soda — Cozy matte box and open ceramic ramekin heaped with pure fine snow-white baking soda powder
- Row 1, Center: Alcohol 70% (5L–6L) — Large sturdy milky-white 5-liter jerrycan jug with teal handle and clean medical cross emblem
- Row 1, Right: AA batteries — Tidy pack of 4 copper-top metallic black AA alkaline cylindrical batteries standing upright
- Row 2, Left: Black duct tape — Heavy glossy black cloth-backed duct tape roll seated flat beside a peeled tape tab
- Row 2, Center: Double-sided heavy-duty tape — Roll of crystal-clear acrylic heavy-duty double-sided mounting tape with signature red peel liner
- Row 2, Right: Nylon cable ties (zip ties) — Fan bundle of sleek matte-black self-locking nylon zip cable ties neatly gathered
- Row 3, Left: Adhesive bandages — Clean first-aid tin box alongside 3 neat tan fabric adhesive Band-Aid strips
- Row 3, Center: Avocado — One whole dark pebbly Haas avocado alongside a ripe halved avocado showing creamy pale-green flesh and glossy brown pit
- Row 3, Right: Papaya — One halved elongated Brazilian Formoso/Papaia papaya revealing bright coral-orange flesh and glossy black seeds
```

## sheet_08 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_08.txt` → save image as `incoming/sheet_08.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_08):
- Row 1, Left: Arugula — Fresh crisp tied bunch of deeply lobed dark-green wild arugula (roquette) leaves
- Row 1, Center: Spinach — Lush fresh bunched bouquet of glossy oval dark-green baby and mature spinach leaves
- Row 1, Right: Broccoli — Two crisp vibrant emerald-green tree-shaped broccoli crowns with sturdy pale-green stalks
- Row 2, Left: Carrots — Bunch of 3 vibrant orange tapered fresh carrots topped with feathery green leafy stems
- Row 2, Center: Zucchini — Pair of glossy dark-green cylindrical courgette zucchinis, one sliced in crisp rounds
- Row 2, Right: Onions — Three golden papery-skinned yellow onions, one sliced in half showing crisp white concentric rings
- Row 3, Left: Garlic — Two plump ivory-white papery garlic bulbs surrounded by 3 peeled cream cloves
- Row 3, Center: Whole-wheat tortillas — Tidy stacked pile of soft warm speckled-brown whole-wheat flour tortillas
- Row 3, Right: Classic tortillas — Tidy stacked pile of soft pale-golden classic white-flour tortillas with subtle toasted blister spots
```

## sheet_09 (3×3 · 9 icons)
- Prompt file: `prompts/sheet_09.txt` → save image as `incoming/sheet_09.png`

```text
Generate a square 1:1 sprite sheet containing a clean 3x3 grid of 9 distinct stylized 3D game inventory icons arranged evenly in a 3-row by 3-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 9 pedestals in an even 3x3 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_09):
- Row 1, Left: Frozen strawberries — Small frosted ceramic bowl of bright red frozen whole strawberries lightly dusted with icy frost crystals
- Row 1, Center: Frozen açaí — Small frosted bowl heaped with rich deep dark-indigo-berry acai sorbet chunks with icy sheen
- Row 1, Right: Frozen cauliflower — Small frosted ceramic bowl of crisp ivory-white frozen cauliflower florets covered in light frost
- Row 2, Left: Frozen vegetable medley (Seleta) — Small frosted bowl of colorful diced carrots, golden corn kernels, and green peas coated in light frost
- Row 2, Center: Orange & apple juice — Clear glass bottle and poured tumbler of bright sunny-gold orange-and-apple juice with orange slice and apple wedge
- Row 2, Right: Grape juice — Clear glass bottle and tumbler of deep ruby-burgundy whole grape juice with a cluster of dark wine grapes
- Row 3, Left: Sweet potatoes — Three elongated purplish-rose-skinned sweet potatoes, one halved showing creamy golden flesh
- Row 3, Center: Fresh button mushrooms (Paris) — Cluster of 5 plump fresh white Paris button mushrooms with smooth caps and earthy stems
- Row 3, Right: Brown rice (Integral) — Woven small sack and ceramic bowl overflowing with nutty light-tan unpolished whole brown rice grains
```

## sheet_10 (2×2 · 4 icons)
- Prompt file: `prompts/sheet_10.txt` → save image as `incoming/sheet_10.png`

```text
Generate a square 1:1 sprite sheet containing a clean 2x2 grid of 4 distinct stylized 3D game inventory icons arranged evenly in a 2-row by 2-column grid, matching the exact art style of the 4 reference icons in the attached image.

CRITICAL STYLE & LAYOUT RULES (follow strictly):
- Match the attached reference style identically: warm painterly PBR 3D isometric rendering (~35-degree view), soft key lighting, crisp details.
- Each item MUST sit centered on its own ornate beveled dark-navy stone pedestal with antique gold trim (hexagonal/square stone base matching the reference).
- Arrange the 4 pedestals in an even 2x2 grid with generous empty space between every icon. Never touch, overlap, or crop at cell edges.
- Background MUST be a 100% flat solid neon magenta (#FF00FF) everywhere with NO gradients, NO drop shadows onto the background, NO ground haze, NO grid lines, NO borders, and NO text, labels, numbers, or brand logos.

EXACT ITEMS BY POSITION (sheet_10):
- Row 1, Left: Black beans (Feijão preto) — Linen scoop bag and bowl heaped with glossy jet-black dried turtle black beans (feijao preto)
- Row 1, Right: Chickpeas — Burlap-lined bowl overflowing with plump round creamy-beige dried chickpeas (garbanzo beans)
- Row 2, Left: Lentils — Small ceramic dish heaped with flat disc-shaped earthy green-brown dried lentils
- Row 2, Right: Tomato passata — Tall clear glass pantry bottle filled with velvety bright crimson Italian tomato passata puree and basil leaf
```
