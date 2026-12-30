# Other related video: How much water your soil holds (`x5_soil`) – content plan

Status: content agreed (12/30/2026); narration not drafted yet. Built by the project lead (Lomi voice), one video for all four crop groups,
shared dark-blue title and end cards like `x1_one_inch`. (`x3` is kept for the ETo video, which waits for MAGSA; `x4` is Kc.)

## Decisions

1. **One video for all crops.** The soil part is the same for everyone; the crops differ only in root depth, shown in one scene.
2. **Root depths for irrigation management (UC sources)** – now used in the checkbooks and the crop table (crop-data 1.4.0):

   | Crop | Root zone | UC source |
   |---|---|---|
   | Almond | 4 ft | UC examples 4–5 ft for mature orchards (UCCE Fresno; UC Drought Management uses 5 ft) |
   | Processing tomato | 2.5 ft | Hartz (UC Davis): roots can pass 3 ft, but most are in the top 18 in; drip concentrates them near the tape |
   | Corn silage | 3 ft | UCCE: most of the water used by corn comes from the top 2–3 ft |
   | Alfalfa | 4 ft | UC ANR Pub. 8293 examples use 4 ft (sandy clay) and 5 ft (silt loam near Fresno); roots can reach 6–10 ft |

3. **Water moving through the soil is the core** (two animations, below).
4. **Two dimensions of the "bank account":** a glass whose width is the soil (inches held per foot) and whose height is the root depth.
   Use **sand vs loam** (not clay: clay holds much of its water too tightly for roots; MAGSA soils are mostly sandy to loamy).
5. **MAGSA soil map** (https://magsa-et-map.vercel.app/): show a real field with more than one soil, recorded so it cannot be identified
   (zoomed in; no roads, place names, coordinates or field ID on screen). Pick a field whose soils differ clearly
   (for example a hardpan soil, a deep sandy loam and a loamy sand).
6. **Fields with more than one soil.** Variable-rate delivery and separate zones within one block are not common in the MAGSA area.
   The video must make farmers notice the problem, then give the choices for one schedule:
   - schedule for the **main soil** (★ on the map): right for most of the field; the soil that holds less gets stressed;
   - schedule for the **soil that holds the least water**: no stress anywhere; the rest of the field gets more water than it needs;
   - **in between**, checked with a soil moisture sensor placed in the weaker soil;
   - long term: separate irrigation zones (encouraged, not required).
7. **In/ft varies.** Say that the values differ a little between publications, and depend on the percentages of sand, silt, clay and
   organic matter, and on soil structure. The checkbook's values (Lookups tab, blue cells) can be replaced with your own.
8. **Restrictive layers.** Briefly explain hardpan (cemented by minerals), claypan (dense clay layer) and plowpan (packed by tillage and
   traffic). They stop roots and water. Ripping can break some of them; the map lets you mark a field as ripped. No remedies beyond that.

## Scenes (about 4 minutes)

1. **Title card** (shared, dark blue).
2. **Water moving in after an irrigation** – animation 1: sand and loam side by side; the water front moves down faster and deeper in
   sand and spreads more in loam; within a day or two the extra water drains and the soil is at field capacity; water that goes below
   the roots is lost (over-irrigation); on a hardpan the water stops and spreads sideways.
3. **The crop uses the water** – animation 2: roots pull water out and the soil dries toward the wilting point; the band between
   field capacity and the wilting point is the available water, the bank account; do not empty it all → next video, MAD and crop stress.
4. **Soil type × root depth** – the glasses (sand narrow, loam wide; height = root depth); the four crops on the same soil
   (tomato 2.5 ft, corn 3 ft, almond 4 ft, alfalfa 4 ft). Note that in/ft varies (decision 7).
5. **Restrictive layers** – hardpan, claypan, plowpan; ripping; the map's ripped option (decision 8).
6. **On the MAGSA map** – live screen recording: soil layer on, pick the field, read the soils table (share of the field, root zone,
   water held, main soil ★).
7. **One field, more than one soil** – why it matters and the choices (decision 6).
8. **In the checkbook** – Questions tab "What is your soil like?"; Lookups tab soil table; Summary "Total available water";
   "At planting, is the soil full of water?".
9. **End card** (shared).

## Still to do

- Pick and record the field on the map (unidentifiable).
- Draft the narration (Lomi, plain words) for review.
- Build the two water-movement animations, the glasses scene and the restrictive-layer scene (`tools/video/`, silent MP4s in `animations/`).
