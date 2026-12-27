---
name: heritage-legacy-architecture
description: Builds a durable 100-year multi-generational family operating system: Co-Steward Mode for spouses/partners, Age-Tiered Rites of Passage & Age-Indexed Pace Checks, Annual 3rd-Gen Drift Audit, Collapse Ledger (oscillating narrative), Emory "Do You Know?" 20-Question Audit, Annual House Book, and 3-Layer Portable Archive export.
---

# Heritage Legacy Architecture (100-Year Operating System)

Use this skill when a user wants their family culture to **survive Generation 2 and Generation 3**—moving beyond a one-time starter pack into a repeatable, co-stewarded, platform-independent legacy system.

## Why Families Fracture vs. What Endures
Empirical research on multi-generational families (Williams & Preisser's *Preparing Heirs*; James E. Hughes Jr.'s *Five Capitals*; Marshall Duke & Robyn Fivush's Emory Family Narratives Project) shows that intergenerational failure is rarely a tax or legal mistake:
- **60%** fail from a **breakdown of trust and communication**.
- **25%** fail from **unprepared heirs** (character, competence, and stewardship never trained).
- **15%** fail from **lack of a shared mission**.

Durable 100-year families counter these failure modes with five concrete mechanisms:

## 1. Native Co-Steward Mode (Equal Partner Authorship)
- Capture **both partners' voices and strengths** in `co_stewards` (`[{ name, role, voice_focus }]`) and place the shared covenant (`charter_anchor`) at the top of Page 1 of the Family Charter.
- **Align in Private, Speak as One:** Work through standards, pruning, and new traditions together first before bringing them to the children.
- **Annual 2–3 Night Co-Steward Retreat (70/30 Split):** 70% unhurried rest and reconnection in one grounded place; 30% (one morning) to review the Charter, run the Drift Audit, compile the Annual House Book, lock the **5 Non-Negotiable Annual Dates**, and write **Annual Sealed Letters** (one to each other, one to each child).
- **Guilt-Free Monthly Capture (15 Minutes):** Lock 1 tradition/service action, log 1 real story or gratitude entry, note 1 win/lesson—skip cleanly with zero guilt if a month is slammed.

## 2. Age-Indexed Rites of Passage & Pace Checks
Add children (`children: [{ name, birth_year, stage, notes }]`) to generate the live-formula **`Rites & Pace Tracker`** workbook tab and personalized milestone playbook:
- **Age 7 (First Responsibility):** Personal Scripture/canon starter, first household duty, one-on-one parent date.
- **Age 12–13 (Threshold of Young Adulthood):** Dedicated parent-child challenge trip, written letter of blessing & charge, lasting keepsake, first **Age-Indexed Pace Check**.
- **Age 16 (Stewardship & Public Voice):** Real ownership over a budget, project, or trip segment, paired with a formal dinner and a **2-minute Family Toast** (one concrete story, one blessing/charge, zero clichés).
- **Age 18 / 21 (Adult Council & Archive Handoff):** Seat and voice in annual family giving and Charter review, Collapse Ledger briefing, and handoff of the full 3-Layer Portable Archive + sealed annual letters.
- **Ages 25 & 30 (Adulthood Pace Checks):** Self-directed historical comparison against a documented settled life (failures included): *one strength to adopt, one blind spot to avoid*.

## 3. Annual 3rd-Gen Drift Audit & The Collapse Ledger
- **Annual Drift Audit (`drift_audit`):** Score Hughes's Five Capitals (Human, Intellectual, Social, Spiritual/Legacy, Financial), then make two mandatory annual decisions:
  1. Name **one hollow ritual to cut** so the calendar stays real.
  2. Name **one current comfort softening the family's edge**.
- **The Collapse Ledger (`collapse_ledger`):** Record real setbacks, hard decisions, and reasoning *before* outcomes were known. This builds Duke & Fivush's **oscillating family narrative**—honest grit instead of fragile hagiography.

## 4. "Do You Know?" 20-Question Family Narrative Audit
Use the generated `rituals/do_you_know_20_questions.md` guide at the dinner table or on road trips. Never treat it as a pop quiz—the **ongoing process of telling real stories** is what drives resilience.

## 5. Exporting the 3-Layer 100-Year Portable Archive & Annual House Book
Run the engine with `--export-archive` and `--chronicle-year`:
```bash
python3 /workspace/family-culture-steward/engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  [--gedcom "<path/to/tree.ged>"] \
  --outdir "<output_dir>" \
  --export-archive \
  --chronicle-year 2026
```
This writes a platform-independent folder (`README-FOR-THE-NEXT-STEWARD.md`, `charter/`, `rituals/`, `chronicle/YYYY/house_book_YYYY.docx`, and `lineage/`) built for the **3-2-1 backup standard** (3 copies, 2 media, 1 printed & bound physical copy per year).
