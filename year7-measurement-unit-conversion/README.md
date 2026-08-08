# Year 7 Measurement: Converting Units

Slide deck for an 8–10 minute Year 7 Mathematics video lesson on converting metric units, aligned to the Australian Curriculum v9.

**File:** `Year7_Measurement_Unit_Conversion.pptx` (18 slides, includes full narration in the speaker notes of every slide)

## Curriculum links
- **AC9M6M01** – converting common metric units (quick revision, foundation for this lesson)
- **AC9M7M01** – area of rectangles, triangles & parallelograms (needs matching units)
- **AC9M7M02** – volume of right prisms (needs matching cubic units)

## What's covered
1. Why unit conversion matters (real-world hook)
2. The metric system as base-10
3. Length: km ↔ m ↔ cm ↔ mm
4. Mass: kg ↔ g ↔ mg
5. Capacity: kL ↔ L ↔ mL
6. Common mistakes to avoid
7. Area units: cm² ↔ m² (factor squared)
8. Volume units: cm³ ↔ m³, and the cm³ = mL link (factor cubed)
9. Cheat-sheet recap
10. Pause-and-practice questions + answers
11. 5-question formative quiz + answer key

## Recording the video
Each slide's speaker notes (View → Notes in PowerPoint/Impress/Google Slides) contain the full narration script, timed for a natural pace. To record:
1. Open the `.pptx` in PowerPoint, Google Slides, or LibreOffice Impress.
2. Use **Slide Show → Record** (PowerPoint) or a screen recorder + the notes as your script.
3. Pause on slides 14 and 16 as instructed on-screen so students can attempt the questions before you reveal the answers.

## Regenerating / editing the deck
The deck is generated from source rather than hand-built, so structural changes (new slides, re-theming, new examples) are easiest by editing the generator:

```
cd source
npm install pptxgenjs react-icons react react-dom sharp
node make_icons.js   # regenerates icon PNGs into source/assets
node build.js         # writes ../Year7_Measurement_Unit_Conversion.pptx
```
