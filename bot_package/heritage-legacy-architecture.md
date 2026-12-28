---
name: heritage-legacy-architecture
description: "Guide the independent Leaving a Legacy reading companion, family enterprise, formation, practical charity and the transfer of real responsibility. Build a House Book and portable archive."
---

# Heritage Legacy Architecture (100-Year Operating System)

Use this skill when a user wants their family culture to **survive Generation 2 and Generation 3**—moving beyond a one-time starter pack into a repeatable, co-stewarded, platform-independent legacy system. Ancestry supplies the raw material: the recurring standards, lessons, and examples in the family's history become guidance and practical help for the next generation, and lineage vetting keeps that material trustworthy.

## Start with one handoff

For the book companion, enterprise or a specific transfer of responsibility, use **section 17**.

For a family starting small, go directly to **section 16**. Ask who could teach a practice if its usual leader were away. Use the answer to decide what to work on first. Offer the remaining modules as the family needs them.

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

- **Restraint & Duty at Each Rite (v7):** Every rite pairs its achievement with a test of restraint and duty, shown in the `Restraint & Duty (v7)` column of `Rites & Pace Tracker` and in `rites_of_passage_playbook.md`. Defaults: Age 7 keep a small promise; Age 12 keep a promise that costs something; Age 16 take on a real service or civic duty; Ages 18 and 21 receive the handoff together with the duty attached to it and name an advantage they would refuse if it broke the family's standard; Ages 25 and 30 build and mentor without entitlement. Families can override any age with the optional `rite_restraint_and_duty` field.
- **Work ladder, merged into the existing rites (v12, optional):** Fold real work into duties the rites already have, rather than adding new rites. At Age 7, the first household duty is one named job the child owns and keeps for the year. At Age 12, the child works alongside a parent on a real task as part of the existing one-on-one time. At Age 16, the budget the child owns is money they earned themselves, ideally from an adult outside the family. At Age 18, a summer in a real job or enterprise is how the young adult shows household readiness.
- **Service habits, distinct from paid work (v12, optional):** What a child practices in service is not the same as a paycheck: show up on time and ready, do the job given without being reminded, tell the truth when it costs something, and look after someone younger or weaker. At 12 or later, a child can be given charge of a younger sibling for a short, defined task on an outing. At an existing annual family day, the family can do one act of service together.

## 3. Annual 3rd-Gen Drift Audit & The Collapse Ledger
- **Annual Drift Audit (`drift_audit`):** Score Hughes's Five Capitals (Human, Intellectual, Social, Spiritual/Legacy, Financial), then offer two optional reflections for families requesting the full drift audit.
  1. Which ritual, if any, should change?
  2. Has comfort crowded out a commitment?
- **The Collapse Ledger (`collapse_ledger`):** Record real setbacks, hard decisions, and reasoning *before* outcomes were known. This builds Duke & Fivush's **oscillating family narrative**—honest grit instead of fragile hagiography.

## 4. "Do You Know?" 20-Question Family Narrative Audit
Use the generated `rituals/do_you_know_20_questions.md` guide at the dinner table or on road trips. Never treat it as a pop quiz—the **ongoing process of telling real stories** is what drives resilience.

## 5. Exporting the 3-Layer 100-Year Portable Archive & Annual House Book
When requested and available, run from the project root. Add `--gedcom` only for a provided file.
```bash
python3 engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  --outdir "<output_dir>" \
  --export-archive \
  --chronicle-year "<year>"
```
This writes a platform-independent folder (`README-FOR-THE-NEXT-STEWARD.md`, `charter/`, `rituals/`, `chronicle/YYYY/house_book_YYYY.docx`, and `lineage/`) built for the **3-2-1 backup standard** (3 copies, 2 media, 1 printed & bound physical copy per year).

## 6. Alliance-House & Multi-Surname Legacy (v4)
Standard patrilineal dynasty playbooks fail families with all daughters—or any family whose grandchildren will carry multiple surnames. Configure `legacy_model` (`"alliance_house"` | `"patrilineal"` | `"blended"`), `marriage_and_formation_standards`, and `allied_households` in `family.json` to generate `rituals/alliance_house_and_marriage_formation.md` and upgrade Ages 16–25 milestones:
- **Forming Children to Marry Well (Ages 4–25):** Modeling first (parents' united marriage sets the template), standing 1-on-1 parent-child dates & Age 12–13 challenge trips, and plainspoken vetting criteria (Ages 16–22: faith/character under pressure, work ethic & stewardship, treatment of parents/siblings, alignment with Core Pillars, zero tolerance for load-bearing lies).
- **The In-Law Alliance Covenant ("Honor the New Head of House, Keep the Mother-House Table Wide Open"):** Guard explicitly against in-law overreach or smothering a son-in-law's or daughter-in-law's leadership; offer counsel when invited and keep the Mother-House warm and drama-free.
- **Stewarding New Family Formations (Patrimony Over Entitlement):** Tie mentorship, housing, or capital help for young couples to real stewardship and the Household Ledger—never unstructured cash drift.
- **Multi-Surname Clan Anchors:** Encourage the family surname as a grandchild middle name where welcomed (never demanded), and keep cousins across surnames united via the Annual Mother-House Gathering, Annual House Book, and portable archive.
- **Both sides of the family (v13, optional):** Before a family gives its blessing to a marriage, it can ask one more question: will the grandchildren be proud of both sides of their family? The prospective spouse's own faith and character remain first. This is a consideration alongside the family's existing marriage standards, not a veto based on pedigree. Standing is earned by character, not pedigree, so look at the faith and conduct of the prospective spouse's family. A person who has risen above a hard upbringing can still meet this. Do not be too rigid.

## 7. Mission-Command & Federated Alliance-House OS (v5)
For families operating under `legacy_model: "alliance_house"` (e.g., all-daughter families where the surname shifts) or `"blended"`:
- **Mission-Command Governance (*Auftragstaktik*):** Transmit Commander's Intent (faith, character, solvency, loyalty), never household SOPs. Standardize only the seams (1–2 non-competing anchor gatherings, zero-strings crisis mutual aid, direct conflict rules) and hold Mother-House reserves strictly *on pull*.
- **Non-Competing Anchor Calendar:** Cede Thanksgiving/Christmas turf wars early; lock 1 fixed annual Clan Gathering + 1 off-cycle anchor; Mother-House absorbs hosting friction.
- **Federated Allied Houses (`houses/`):** `--export-archive` scaffolds `houses/README-ALLIED-HOUSES.md` plus sovereign `houses/<branch-slug>/README.md` folders for each `allied_households` entry (1-page Day-One Allied House induction entry + 1–2 page annual House Book co-authorship + 60-minute Rotating Annual Clan Council).
- **The 7 Character Pressure-Tests & Clean Hand-Off Covenant:** Embeds the Collapse Test, Age-Indexed Pace Check, Unglamorous Work Test, Pushback & Hierarchy Test, Spine Test, Small-Obligation & Correction Audit, and Blind-Spot Guard alongside the Five-Point Character Standard, Doorstep Filter, 4-Question Blessing Sit-Down, and Three Restraints (no triangulation, counsel only when asked, zero-strings generosity).
- **Age-Tiered Civic Habits & Marriage Guideposts:** Embeds primary-record verification, local precinct duty, and calm courage under fire, plus optional verified `marriage_guideposts` chapters and courtship interview prompts in `house_book_YYYY.docx`.


## 8. Patrimony, Stewardship & Living Household Modules (v6)
- **Tab 4 — Patrimony & Household Ledger (Planning Tool Only, Not Legal/Tax Advice):**
  - **Patrimony vs. Liquid-Cash Audit:** Tracks productive/durable assets (Mother-House hospitality anchor, family enterprise, real assets) alongside strategic reserves and liquid cash, leaving all monetary cells blank by default until co-stewards fill them privately with their attorney/CPA.
  - **Zero-Strings Reconciliation Protocol:** Resolves the tension between rewarding stewardship and avoiding in-law control via three explicit up-front modes: (1) *Clean Gift* (purpose decided privately up front, zero strings/veto afterward), (2) *Arm's-Length Deal* (written terms separating business accountability from family affection), and (3) *Shared Mother-House Patrimony* (Mother-House owns & hosts outright).
- **Living Household Archive Modules:** Automatically exports `rituals/patrimony_and_stewardship_guide.md`, `rituals/family_prayer_and_gratitude_ledger.md`, `rituals/reading_canon_by_age.md`, `rituals/co_steward_10min_review.md`, `chronicle/<year>/letters/sealed_letters_prompts_<year>.md`, and `chronicle/<year>/courtship_interview_guide.md`.
- **Fact-Checked Historical Case Studies:** Separates Maria Theresa's Habsburg-Lorraine prestige-diplomacy blind spot from the earlier Spanish Habsburg inbreeding collapse (Charles II, d. 1700), and cites verified *mukoyōshi* leaders (Suzuki's Osamu Suzuki, Toyota's Risaburo Toyoda).

## 9. Order of Authority, Restraint & Duty, and Beyond the Household (v7)
All v7 inputs are optional family JSON fields. Existing family files keep running, and missing fields show plain prompts.
- **Order of Authority (`order_of_authority`):** Printed at the top of the Family Charter, above the pillars, and on the Dashboard and Standards tab. It names the highest authority the family answers to (an open prompt until the family names it) and the order used when priorities conflict.
- **Drift Audit question:** The annual Drift Audit now asks: *"Where this year did comfort, status, or capability overrule the family's highest standard?"* Record the answer in `drift_audit.highest_standard_overruled`.
- **Marriage standards (`marriage_restraint_and_duty`):** Weigh a prospective spouse in order: faith and character under pressure, then loyalty and willingness to serve, then the ability to work and build. Credentials or income alone do not qualify. A spouse who meets the standard is welcomed as an ally who leads their own household.
- **Patrimony purpose and steward:** Each patrimony and formation-support entry can carry `purpose` and `prepared_steward`. They appear as new columns on the Patrimony & Household Ledger. The zero-strings gift rules are unchanged, and money cells stay blank until filled privately.
- **Beyond the Household (`beyond_the_household`):** A short section at the end of the Annual House Book for the church, civic body, or service commitment the household belongs to, the other families it serves alongside, and any shared service commitment. It is marked **local and private**; keep names of other families inside the household archive.
- **Legacy first:** Workbook tabs are ordered `Family Dashboard`, `Family Standards & Traditions`, `Rites & Pace Tracker`, `Patrimony & Household Ledger`, `Annual Family Calendar`, `Cousin & Kin Network`, `Lineage Evidence Ledger`, `Methodology & Privacy Guide`. On the Dashboard, lineage health sits below the legacy sections as the supporting check. `summary.json` lists `legacy_summary` before `lineage_summary`, and its output paths are relative to the summary file's folder.

## 10. Die Well (v8, Optional)
A modest, optional addition. Death is certain, and how a person dies can be a last act of service and an example for those who come after. Living well now leads into dying well, and the wish to die well leads back to living well. Let each family ground it in its own faith or highest standard, in its own words.
- **Purpose questions (v15):** Optional field `purpose_questions` with `intro`, `co_stewards_live_for`, `co_stewards_die_for`, `young_adult_live_for`, `young_adult_die_for`, and `renewal`. The two questions are "What do you live for?" and "What would you die for?" They are foundational purpose questions tied to the Order of Authority and the pillars, and they connect to Die Well. The family answers in its own words. Never fill in answers for a real family; missing answers stay open prompts. They appear in `rituals/die_well.md`, in the rites playbook, in the Drift Audit, and in the Annual House Book. They are not added to the one-page charter. Co-stewards answer when building the charter. At Age 16 a young person may answer only "What do you live for?" Both questions are asked at the existing Age 18 rite. Revisit them at the annual renewal. Do not put the die-for question to young children. No new recurring slot. Existing family files keep working.
- **Optional field `die_well`:** `intro`, `living_well_now`, `spiritual_preparation`, `reconciling_relationships`, `preparing_heirs_and_handoff`, `funeral_or_memorial_wishes`, `end_of_life_documents_location`, `review_rhythm`, `note`, and `charter_line`. Existing family files run unchanged, and anything missing shows an open prompt. Never fill in a family's personal wishes for them; leave prompts blank until the family answers.
- **Archive module:** `--export-archive` writes `rituals/die_well.md` with those six items, a yearly review note, and a note that it is private planning, not legal, medical, or estate-planning advice.
- **Workbook:** The same items appear as **Section C: Die Well** at the bottom of the existing `Patrimony & Household Ledger` tab. No new tab is added, and the legacy-first tab order stays the same.
- **Charter:** A brief one-paragraph **Die Well** mention follows the marriage standards, below the pillars. The five pillars and the Order of Authority are unchanged.
- **Documents location:** Record only where end-of-life documents are kept, never their contents, and give no legal or medical advice.
- **Timing:** Review it at an existing gathering, such as the annual Charter Renewal or the Co-Steward Retreat. Do not add new weeknight slots.
- **Succession when there will be several households (v12, optional):** Where children will form more than one household, do not default to birth order or to a single "next steward." The parents can name one child as custodian of the original archive, plus a successor, choosing the one who has shown they will keep it. The custodian is a keeper, not an owner above the others: the custodian preserves the original, adds each year's House Book, and leaves sealed years unchanged. The other households stay owners in three ways: each holds a complete copy; each owns and controls its own branch folder; and the households decide together, at an existing annual family council, on any change to the shared archive's rules or a transfer of custody. A spouse who marries in helps their partner carry that household's part rather than holding the original.
- **Two prompts to leave for the family:** confirm with qualified counsel that guardianship is settled in case of an early death while children are minors; and ask how the households would share care of an aging parent. Leave both blank until the family answers. Personal wishes stay blank.

## 11. What Our History Gives the Next Generation (standard part of the build)
Ancestry is the source; this guide leads with the help it gives the next generation. With `--export-archive`, the engine writes `rituals/what_our_history_gives_the_next_generation.md` and a `.docx` copy.
- **Standard part of the build (v15):** Include this guide in every build. Draft candidate lessons and practices grounded only in the record, and present them for the family to confirm or edit. Mark anything the family has not confirmed as a draft or leave it as an open prompt. Never invent facts or upgrade grades.
- **Life-stage lead table (v15):** The engine supports optional `lead_heading` and `lead` inside `history_lessons`. When `lead` is a list, the guide opens with that heading and those lines, and a markdown table in `lead` is rendered as a table in the .docx copy.
- **Forward-looking plan (v15):** Optional `history_lessons.forward_plan` with `horizon`, `status`, and `pillars`, each with `pillar`, `history_shows`, `carry_forward`, and `next_step`. The guide prints a compact table and the horizon. If the field is missing, the plan still appears, using recorded lessons and each pillar's standard as a draft, with open prompts where nothing is recorded. It does not go on the one-page charter.
- **Field `history_lessons`:** an object with `title`, `intro`, `how_to_use`, `life_stages` (a list), and `entries`. Each entry may have `source`, `source_kind`, `when`, `evidence_grade`, `pillar`, `what_the_record_shows`, `citation`, `evidence_note`, `lesson`, `practice`, `life_stage`, and `question_or_resource`. An entry can name more than one life stage, separated by `;`. A plain list of entries is also accepted.
- **Without the field:** the guide is built from the existing ancestor stories and Collapse Ledger. Verified facts, citations, grades, existing dinner-table prompts, and recorded Collapse Ledger lessons are carried over; the lesson, practice, and life stage stay open prompts until the family writes them.
- **Rules:** copy evidence grades as they are and never upgrade them. Never invent ancestors, citations, stories, lessons the record does not support, or personal wishes. Use gatherings the family already keeps; add no new recurring slots.
- **Life-stage lessons, each with one action (v12, optional):** A family can lead the guide with a short table: life stage, recorded story, one character lesson, and one action. Suggested stages are Under 7, 7-11, 12-13, 14-15, 16-18, 18-25, and Marriage. Choose stories the record supports, keep the evidence grade beside each one, and keep one lesson on telling the truth, such as correcting a family story when the record disagrees. Let each action sit inside an existing rite, gathering, or summer. Keep every existing entry; the table leads the guide and does not replace the entries.
- **A short renewal for young children (v12, optional):** When the children are young, keep the family part of an annual charter renewal to about 10 minutes: a prayer, the motto, one short story, a blessing over each child, and sealing the year's House Book, with each child doing one thing, such as pressing the seal. Keep the parents' co-steward review. Move long lists of open questions out of the day and into a later-in-the-year follow-up.


## 12. Optional Multi-Generational Stewardship Ideas (v10)
Optional suggestions for families thinking beyond their own children to grandchildren and later generations. They are drawn from public posts by Johann Kurtz, author of *Leaving a Legacy: Inheritance, Charity, & Thousand-Year Families*, and are paraphrased here with links. Offer them only if the family wants them. They do not change the Charter, the lineage grades, or any blank the family has left open, and they add no new recurring slots.
1. **Grandparents have a duty to posterity.** Kurtz argues that keeping the generations apart, so children have close ties only with their parents, weakens family and community, and that grandparents' duty to posterity is a source of purpose. He adds that grandparents cannot retire from family without losing something of great worth. Where a family wants this, grandparents can take part in forming grandchildren while respecting each married household's own leadership, offering counsel when asked and giving with no strings attached. Sources: https://x.com/JohannKurtz/status/1978820279443804601 and https://x.com/JohannKurtz/status/1978821495439659011 (Oct 16, 2025).
2. **A family home ready for grandchildren.** Kurtz notes that in Christian legacy families he has visited, grandparents often have small playgrounds in their gardens and childproof sleeping rooms in their homes, so grandchildren can gather there. A family may consider this as a hospitality idea for a home where grandchildren and cousins gather. Whether and how to do it is the family's decision, and it can be discussed at an existing yearly review. Source: https://x.com/JohannKurtz/status/2121546262583345567 (Nov 14, 2026).
3. **Plan for the grandchildren, not only the children.** Kurtz suggests thinking of grandchildren, who may be more gifted than one's own children, and guarding against a single weak generation by holding the estate in assets that hold up under imperfect management and are likely to last. This extends the durable-patrimony guidance in Section 8 to a two-generation horizon. Asset choices stay private and are made with legal and tax counsel, and money cells stay blank until the family fills them in. Source: https://x.com/JohannKurtz/status/1977020704798249285 (Oct 11, 2025).
4. **Lasting families work, and their children work.** Kurtz observes that families who persist across generations usually have family businesses and work their children hard, while wealthy people who passively collect income drift into purposelessness and see their wealth disappear. This supports patrimony over entitlement and age-appropriate household work as formation for children who will one day build and steward their own households. Read with item 3: durable assets are a safety net for a generation that manages poorly, and work is the expectation for every generation. The net protects the grandchildren; it does not excuse the heirs from working, and support for a new household still follows the family's existing stewardship rules. Source: https://x.com/JohannKurtz/status/2046124947773272281 (Apr 20, 2026).
5. **If an inheritance is ever unequal, be clear why and say so.** Kurtz asks anyone considering an unequal inheritance what it is meant to achieve, and whether that has been communicated to the children. Keep this as an open question for the family to consider, not a recommendation. Inheritance decisions belong with qualified legal and tax counsel. Source: https://x.com/JohannKurtz/status/1991549599031738438 (Nov 20, 2025).

## 13. Don't Abandon Your Hometown or Your Alma Mater (v11, Optional)
Don't abandon your hometown or your alma mater. They become part of your legacy, whether you like it or not. Sometimes the hard option is to go back and reclaim them when they have gone astray. Reclaiming means civic and institutional engagement: showing up, taking part in local government, school boards, alumni groups, and community institutions, serving, and working steadily to set things right.
Offer this when a family wants to think about the places and schools that formed them. The bot can help a family:
- **Name the places and schools.** Ask each parent which hometown or hometowns and which alma mater they claim. A person may have ties to more than one place, and spouses may name different ones. Record what the family names, in its own words.
- **Say what each one gave them.** Ask what the place or school taught them, who formed them there, and what they want their children to know about it.
- **Decide how to stay engaged.** Help the family choose a few concrete ways to stay connected, such as returning for visits and reunions, serving on a board or alumni committee, supporting a local church, school, or civic group, mentoring students, or taking part in local decisions.
- **Face the hard option.** If a hometown or alma mater has gone astray, help the family weigh going back to reclaim it through civic and institutional engagement, and plan the first steps.
- **Hand it on.** Help the family write the principle into its standards so children, the people they marry, and the households they form carry it forward. Each household decides which places and schools it keeps and how it stays engaged.
Use gatherings the family already keeps, and add no new recurring slots.
- **Staying engaged, and when to stop or leave (v12, optional):** The default is to stay engaged. A legitimate reason to stop or leave is one of these: staying would require breaking the family's faith or integrity; the effort is clearly harming the marriage or the children, and both spouses agree; every honest means of change has been tried over a sustained period, and the institution has closed the door; or a real calling or duty elsewhere, such as military orders or a spouse's work, moves the household. Even then, loyalty can continue from a distance.
- **Comfort:** Leaving because the work is slow, unpopular, embarrassing, or inconvenient, or because the first attempt failed, is comfort rather than a reason. Before stepping back, a person should be able to say what they tried and what they will still do for that place or school. A household that moves away can honor its roots from a distance; staying loyal does not require living there.

## 14. Ancestor Longevity and Family Health History (v12, Optional)
The longevity of ancestors can give the next generation early warning signs. Offer this only if the family wants it.
- **What to gather:** From recorded birth and death dates, list the lifespan of deceased direct-line ancestors with the evidence grade already recorded for each. Note a cause of death only when a source states it. Leave blank prompts for causes of death and family health history that the parents know.
- **Cautions:** This is not medical advice, and lifespan alone does not diagnose anything. Read early deaths and repeated patterns cautiously, accounting for the era and for accidents, war, and childbirth. If the records are too thin to show a pattern, say so.
- **Privacy:** Do not include living relatives' health details. Keep the list inside the family archive.
- **Purpose:** Give children and grandchildren something factual to take to their doctor.
- **Timing:** Review it at an existing annual gathering. Add no new recurring slots.

## 15. Five Default Pillars (v14)

When a family's JSON does not define `pillars`, the engine uses these five default pillars, in this order:

1. **Faith**
2. **Family**
3. **Service**
4. **Intellectual**
5. **Physical**

Recommend these five, in this order, as the starting set. A family may rename, combine, or adjust them, and may use three to five pillars. A family JSON that already names its own pillars keeps those names; the engine does not rename them.

- **Faith:** the family's faith, worship, and the character that faith forms.
- **Family:** family traditions, the rhythms of the couple and the household, and kinship across cousins and allied households.
- **Service:** serving others, civic duty, and military service where a family has it. Military service is not required of every family.
- **Intellectual:** reading, learning, and checking claims against primary sources.
- **Physical:** physical grit, outdoor activity, and endurance.

## 16. A practice the next generation can lead

Start with one example the family recognizes. A new practice can also begin with a hard experience they want future generations to avoid. Keep the original evidence grade and label lore. Invite someone younger to try a real responsibility and give them freedom to change the method.

| Stage | Example of a responsibility | What to ask afterward |
| --- | --- | --- |
| Young child | Set a place and welcome one guest alongside an adult. | What helped the guest feel at home? |
| Older child | Choose a question for an elder, ask permission and write down the reply. | Which part did you hear firsthand? |
| Teen | Plan a service project, ask what is needed and teach one task to a cousin. | What did you have to change when you listened? |
| Adult forming a home | Bring one tradition from each side, agree on a new version and host it. | What help would you like, and where should we step back? |
| Parent, grandparent or mentor | Give someone else the lead and take the smaller job they ask you to do. | Who could carry this on without our reminders? |
| Next archive keeper | Open an approved backup independently and show another person how to find and check a story. | What could you recover, and what was missing? |

Adapt the responsibility to the person’s capacity. Never presume marriage, children, a particular surname or the willingness to take on a role.

### Save the plan

Use an optional top-level `family_practices` array in the existing family JSON. Each entry needs `practice`. Use plain text for `pillar`, `origin` (source or memory with its evidence limits), `standard`, `occasion`, `mentor`, `learner`, `teach_back`, `household` and `review_at`. Tie it to the relevant pillar in the forward plan. Keep the first practice at an existing gathering. Preserve all other records.

### Return after the family tries it

- Ask what happened. With permission append to that practice’s `reviews` array. A note needs `date` in YYYY-MM-DD, `observed` in their own words and `decision` equal to `Keep`, `Adapt` or `Retire`. Add `next_step` when agreed. Leave untried plans without a review. Never infer a decision from silence.
- The engine prints the year’s notes under **What we passed on** in both House Books. Private reflections stay out of calendar invitations and cousin digests. The workbook shows the current plan below the pillars on **Family Standards & Traditions**.
- A target birthday prompts a conversation. The family can record a completed rite in the child’s `completed_rites` object, for example `{"7": "Packed the garden kit and checked the tools back in."}`. Use the milestone age as the key only when the family confirms completion. A practice review alone never completes a rite.
- Invite each household to use its own `OUR-HOME.md`. Use `STEWARD-HANDOFF.md` with the next keeper to test a backup and write down what needs fixing. These pages are created once per location. Preserve their contents and protect sealed volumes. Never claim the handoff succeeded until the family tries it.

## 17. Independent companion to Johann Kurtz’s *Leaving a Legacy*

These are original exercises for readers. Attribute the book to Kurtz, distinguish the family’s answers from his views and avoid any claim of affiliation. The [reading guide](https://github.com/jaselton/family-culture-steward/blob/main/docs/leaving-a-legacy.md) links to his interviews. No book or genealogy is required to do the work.

Choose one conversation and ask one question at a time. Use the family’s faith and vocation as they describe them. For a Christian family, invite them to name how love of God and neighbor shapes a specific choice. A family with no history to draw on can start by returning a kindness it received.

1. **Giving Is Not Charity** — Who would miss you if your family stopped showing up? Invite a real person, parish, school or local institution to say what would help. Choose a recurring responsibility the family can sustain. Avoid publishing names or needs.
2. **Raising Children Worthy of Empires** — What useful work can a willing young person learn, lead and teach? Fit the task to capacity. Let a child welcome a guest, a teen plan a session or a young adult maintain a partnership. Invite friendships and mentors through meals, shared projects, worship and service. Let adults make their own choices about vocation, marriage and a new home.
3. **A Thousand Year Estate** — What will the family build, earn, repair or maintain? A kitchen, skill, library, trade, business or plot of land can serve a purpose. Ask who tends it, what it costs in time, and who benefits. Give each co-steward a voice in earning, care, education, hospitality and faith. Ask what the duty would look like if the asset disappeared. Include a way for the next generation to create something productive of its own.
4. **How They Take Power** — Which decision will an older steward stop making? Agree on the scope, when to ask for help and what happens if the learner declines. Try one complete cycle, then let the learner teach another person. Give each new household freedom to blend traditions from both sides and choose its own form of service.

### A draft for the next meal

Offer six short lines first. Use the family’s words for the responsibility, people served, resource, willing learner, independent choice being offered and observable sign of help. Mark gaps as open. If helpful, offer this sentence to complete together.

> Because we believe _____, we will use _____ to serve _____. This year _____ will decide _____. We will know it helped when _____.

With agreement, put the shared purpose in the top-level `mission`. Add one practice using section 16. Optional text fields are `duty`, `serves`, `resource`, `stewards`, `entrusted_decision`, `limits` and `sign_of_help`. A unique `practice_id` follows the work across the workbook and House Book. Link `holding_id` only to an actual ID in `patrimony_ledger.holdings`. Use a text `rite_age` from 7, 12, 16, 18, 21, 25 or 30 for a related milestone. Never certify completion from a link.

On return, add the dated note described in section 16. In `independent_decision` record only an actual choice, including who made it. If none occurred, leave that field empty and describe the attempt in `observed`. Record the effect on the recipient in `benefit`, what still depended on the mentor in `still_with_mentor`, and what survives a change or retirement in `duty_next`. The next proposed decision goes in `next_step`. Keep old notes intact.

### Annual family review

Facilitate a conversation. Ask exactly one question, then wait. Never answer for a family or treat its plan as proof. Start with the first unanswered prompt. Accept “skip”, preserve gaps and use answers already supplied. Only show a full worksheet or a fictional worked example if explicitly requested. Give the learner the first word.

1. What have we inherited that guided a choice this year?
2. What have we built or learned to maintain?
3. Who benefited, according to their own account?
4. What can someone now do or teach?
5. What did a learner decide independently?
6. What would continue if the usual leader were away for a year?

After the sixth answer, distinguish what happened from what might happen. Invite one agreed trial, then ask separately about Keep, Adapt or Retire. Ask permission before saving. The optional review fields `inherited`, `built`, `benefit`, `observed`, `independent_decision` and `absence_result` hold actual observations. Leave a skipped answer blank. A prediction belongs in `family_vision.absence_plan`. A saved review still requires a date, a real observation and a choice. If any are missing, give a draft in chat and wait.

**Example first turn**

> Family — Lead our annual family review.
>
> Steward — What did you inherit that guided one choice this year?

End the turn there. Offer the next prompt only after the family replies.

## 18. Building across generations

Use these routes as needed. A household can begin with a skill, tools, time or a relationship. Never assume money, children, a business or an heir. Ask one question per turn. Separate the household’s chosen plans from examples, counts and completed work.

**Vision.** Start with what the household wants to become capable of in ten years. After a reply, explore what another household might choose to lead in thirty years. A century is an invitation to name a lasting good. Descendants decide how they carry it. Work back to one action this week, a willing lead and a review date.

**Enterprise.** Start from a talent, craft, profession or piece of equipment. Identify whom it helps, a small product or service to test and what good work looks like. A learner can practice a repair, explain costs, handle a small order and eventually teach the process. Ask what the family will retain, improve and entrust. Keep proposals outside the holdings ledger until confirmed. Avoid assumptions about assets or valuations.

**Formation.** Invite young adults to learn shared work, hospitality, practical care, conflict repair and how to run a household. Encourage meals or projects with friends and couples who model the family’s chosen standards. Give both partners a voice. Support their own choices about marriage, vocation, faith, boundaries and the customs of each family.

**Institutions.** Name one church, school, charitable group, guild or neighborhood association the family knows. Listen before committing. Agree on one need, a local contact by role, something repeatable, a feedback date and a second person who could sustain the relationship. Protect beneficiaries’ privacy. A family can strengthen an existing organization or start a small initiative after checking demand.

**One year away.** Imagine the regular leader is away for twelve months. Ask which responsibility would fail first. Identify a willing backup, limits, a trusted source of instructions and one decision they can test without prompting. Try one real cycle, then record what worked and where the system still relied on the usual leader. Never collect passwords or presume authority over money or accounts.

Save confirmed hopes as optional text in top-level `family_vision` using `year_10`, `year_30`, `year_100`, `enterprise`, `formation`, `institution`, `absence_plan` and `first_step`. Preserve all earlier data. Pair the vision with a practice when ready. Treat “Unassessed” or a null rate as missing information. A blank family has zero reported holdings and support arrangements.
