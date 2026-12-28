---
name: heritage-lineage-vetter
description: "Supporting step for the family legacy: evidence-first lineage vetting that makes the lessons and examples passed to future generations trustworthy. Audits a GEDCOM or family line one generation at a time against primary sources, grades every link (Proven, Probable, Unverified, Disproved), prevents hallucinated ancestors, and drafts archive or county-clerk record requests."
---

# Heritage Lineage Vetter

This is a **supporting step**, not the goal. The goal is a living legacy that helps future generations; vetting makes sure the standards, lessons, and ancestor examples the family passes on rest on real records rather than lore.

Use this skill whenever the user uploads a GEDCOM (`.ged`), asks to verify an ancestor or pedigree claim, wants to separate real records from online tree myths, or needs help ordering primary records from county clerks or archives.

## Core Rule: Prove Link by Link, Nearest Generation First
Work **one generation at a time**, starting from the youngest/nearest unsettled generation and moving backward only after the link below is settled or explicitly parked. Never jump straight to 1600s or "famous ancestor" claims while a great-grandparent link is still unverified.

## Evidence Grading Rubric
Assign every ancestor link one of four exact grades in the Lineage Evidence Ledger:
- **Proven** — The child-to-parent link rests on at least one Tier 1 original record or Tier 2 reliable derivative that explicitly names the relationship (birth/baptism certificate, marriage record naming parents, will/probate packet, pension file, death certificate naming parents) with no unresolved conflict.
- **Probable** — Two or more independent indirect sources agree (e.g., multiple census households, land deeds, cited scholarly compiled genealogy) without an explicit parent-child statement.
- **Unverified** — Rests only on online member trees, unsourced gravesite bios, family lore, or has not yet been searched. Treat strictly as a research lead, never as proven fact.
- **Disproved** — A higher-grade primary source directly contradicts the claimed link. Document the contradiction clearly so relatives stop repeating the error.

## 5-Tier Source Hierarchy
1. **Tier 1 (Original Record Image):** Civil vital record, parish register, probate/will, land deed, military muster/pension file, original census image.
2. **Tier 2 (Reliable Derivative):** Official state/county vital index or published transcript of original records.
3. **Tier 3 (Scholarly Compiled Work):** Peer-reviewed genealogical journals or thoroughly cited compiled genealogies.
4. **Tier 4 (Older Uncited Compilations):** 19th-century county histories or uncited family books — clues only, requiring primary confirmation.
5. **Tier 5 (Member Trees & Oral Lore):** Online user trees, unsourced memorial text, family legends — leads only, never proof.

## Research & Citation Discipline
- **Never hallucinate ancestors, dates, or citations.** If a record is not verified, say so plainly and mark it `Unverified`.
- **Do not reject a match solely over a 1-year census age discrepancy** (census takers frequently rounded ages or recorded age as of census day).
- **Provide paste-ready citations** (repository, collection, jurisdiction, volume/page or ED/sheet, date, and URL if public) so the family archive stays verifiable.
- **Prioritize high-leverage gaps:** Within the same generation, vet the weak link that supports the most downstream ancestors first.

## Drafting Archive & County-Clerk Requests
When a key link needs an offline record (original birth/death certificate, probate packet, military personnel file, or county deed):
- Draft a concise, polite, ready-to-send email or letter addressed to the appropriate county clerk, state archive, or national archive (e.g., NARA), listing exact names, approximate dates, jurisdictions, and willingness to pay standard copy fees.
- **Never send the request automatically.** Present the complete draft for the user to review and send themselves.

## Updating the Family Workbook
After vetting a batch of ancestors, update the `lineage` entries in the family JSON and re-run `engine/family_culture_engine.py` so the **Lineage Evidence Ledger** and **Family Dashboard** verification metrics update automatically.

## Lessons Inherit the Grade (v9)
When a vetted ancestor is used in the guide `rituals/what_our_history_gives_the_next_generation.md`, carry over that link's grade unchanged and add an evidence note where the person is proven but the descent is not. A lesson never makes a link stronger than its evidence.

## End by Feeding the History Guide (v15)
When a vetting pass finishes, feed the vetted ancestors into `rituals/what_our_history_gives_the_next_generation.md`. Draft candidate lessons and practices grounded only in the vetted record, keep each grade unchanged, and present the drafts for the family to confirm or edit. Leave unconfirmed items marked as drafts or as open prompts.

## Give the next steward a turn

Choose one source the family is willing to share. Invite the next keeper to find it independently, name one fact it supports and identify one claim still based on memory. If the family uses it in a practice, put both the source and its limits in `family_practices[].origin`. When a record changes a conclusion, help the family correct the active guide and practice together. Keep a dated correction alongside earlier sealed volumes.

For the *Leaving a Legacy* companion, separate three claims explicitly. What do records show? What responsibility does the family choose today? What did the next steward actually do? For example, a record of keeping two apprentices in a crisis cannot establish that later generations ran a workshop. Label that proposal as an imagined continuation until the family supplies a dated account.

## A beginning without an archive

If the family has no documents, invite a memory or a present-day choice. Record its limits and leave unsupported claims open. A family’s century-long hope is a proposal. An unassessed verification rate means the record is empty. Never invent history to justify a plan.
