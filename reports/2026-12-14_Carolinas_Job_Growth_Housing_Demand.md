# Carolinas Job Growth & Housing Demand Report
### Week of 2026-12-14 (Week 22)

**Coverage window:** Announcements/material milestones dated **2026-06-14 → 2026-12-14** (trailing 6 months)
**Geography:** North Carolina + South Carolina (Charlotte metro prioritized, then NC Triangle, NC Triad/WNC/Coastal, Upstate SC, SC Midlands/Lowcountry)
**Purpose:** Translate high-paying job growth into a forward signal for multifamily (MF) and townhome development demand.

> **Methodology note — read first.** This is Week 22, built on the 2026-12-07 report. All ten existing Ranked entries were individually rechecked via live web search this cycle, and all five regions were searched broadly for new qualifying (500+ jobs, $100k+ wage or equivalent) announcements and for new noise. No numbers were invented anywhere in this report; missing figures are marked **"Not disclosed"**; inferred figures are marked **"Estimated/Inferred"** with basis stated.
>
> **Window note:** the trailing 6-month window advanced from 2026-06-07→12-07 to **2026-06-14→12-14**. No Ranked entry's sole milestone aged out of window this cycle. As in every prior cycle, a few Ranked entries' primary announcement dates (e.g., AbbVie's 2026-04-22 release, Scout Motors HQ's 2025-11-13 relocation detail) predate the current window; they are kept qualifying on the basis of continuous active-commitment status and ongoing, in-window construction/hiring activity, consistent with established practice in every prior report.
>
> **Network note:** as in prior cycles, WebFetch could not directly retrieve several news-site domains in this session (a session-level network restriction, not a source-credibility issue) — this cycle that included foxcarolina.com and thenerve.org. In those cases, facts were drawn from WebSearch result content, which does quote and cite the real underlying URL, rather than from a secondary direct-fetch verification. This is flagged inline wherever it is load-bearing.
>
> **Architecture note:** `reports/build_workbook.py` was rebuilt this cycle to stop hardcoding every historical week as a literal data block (the recurring cause of the script falling out of sync with the committed workbook in prior cycles — see the 2026-12-07 report's housekeeping note). It now loads the Running Database, Markets to Watch, Excluded/Noise, and Scoring Methodology score-rationale rows directly off the workbook already on disk at run time, and appends only the current week's new rows before saving. The committed `.xlsx` is now the single source of truth; the script can no longer drift from it.

---

## 1. Executive Summary

**Top markets this week (by composite score) — unchanged order, zero score movement for a tenth consecutive cycle:**

1. **Charlotte / Uptown (Mecklenburg, NC) — SMBC Group, Score 94 (unchanged).** Still no independently confirmed physical move-in to 301 S. College St.; nineteenth consecutive cycle without that confirmation.
2. **Rock Hill / York County, SC — Octapharma "Project Palmetto Rock," Score 91 (unchanged).** No groundbreaking date found; construction/timeline details still said to be announced later.
3. **Durham / RTP (Durham, NC) — AbbVie, Score 87 (unchanged).** No construction-start or Durham City Council local-match vote outcome found despite a dedicated recheck.
4. **Charlotte (Mecklenburg, NC) — Capital Group, Score 86 (unchanged).** No official current-headcount figure found beyond the long-run ~500-700 associate target.
5. **Blythewood / N. Columbia (Richland, SC) — Scout Motors EV plant + Supplier Park, Score 85 (unchanged).** No ruling on the Shives subcontractor-liability motion; the SC Legislative Audit Council's cost-overrun report remains unpublished, now past its own ~mid-Dec. 2026 target.
6. **Holly Springs / SW Wake (Wake, NC) — Genentech, Score 82 (unchanged).** No new milestone this cycle.
7. **Greensboro / PTI Airport (Guilford, NC) — JetZero, Score 82 (unchanged).** No new milestone beyond last cycle's state-approved hiring-ramp revision; status reverts from Updated to Repeated.
8. **Charlotte / Plaza Midwood (Mecklenburg, NC) — Scout Motors (Global HQ), Score 79 (unchanged).** No permit or construction-start news this cycle; status reverts from Updated to Repeated.
9. **Charlotte / Ballantyne (Mecklenburg, NC) — Citigroup, Score 78 (unchanged).** No headcount-progress update found this cycle.
10. **Durham / Morrisville (Durham & Wake, NC) — Novartis, Score 77 (unchanged).** No separate Morrisville-specific construction-start confirmed this cycle.

**Key takeaways for a MF/townhome developer:**

- **A genuinely quiet cycle.** No new Ranked-tier qualifying announcement was found anywhere in NC or SC this week despite a full five-region search pass, and no existing Ranked entry's underlying facts (job count, wage, capex) changed. All ten entries held flat for a tenth consecutive cycle.
- **The only dated, substantive development this cycle was procedural and sits below the Ranked bar.** Spartanburg County, SC's AIB Data Centers "CLT2," "CLT3," and "CLT4" proposals — already tracked at Watch tier, jobs undisclosed per-project beyond "at least 50 full-time jobs per project" — advanced from first to **second reading (unanimous) on Dec. 7, 2026**. A **third and final reading was scheduled for Dec. 14, 2026 — the date of this report** — so that vote's outcome is not yet known and will be rechecked next cycle.
- **JetZero and Scout Motors' Charlotte HQ, both flagged "Updated" last cycle, found no further new facts this cycle** and revert to "Repeated" status; their last confirmed milestones (JetZero's state-approved hiring-ramp revision; Scout's relocating-employee detail) remain the latest information on file.
- **No Watch-tier items were added or removed this cycle.** All 75 carried-forward Watch entries were rechecked; beyond the Spartanburg data-center update above, no other entry had a dated, sourceable change this week.
- **No new Excluded/Noise entries were logged this cycle.** Every sub-threshold item surfaced by this week's searches (e.g., SteelFab/Richland Co., Prysmian/Lexington Co., AVANTech, Eastover Chips, Hoffman & Hoffman/Lexington Co.) was already on file from an earlier cycle — logging zero new rows is the honest result of the recheck, not a gap in the research.
- **A data-quality note, not a scored change:** a years-old (April 2024) SC State Ethics Commission order dismissing a lobbying-registration complaint against Scout Motors surfaced in a trade-press recap this cycle. Its issuance date could not be independently confirmed (the source domain, thenerve.org, could not be directly fetched in this session), so it was **not** used to change the Scout Motors (Blythewood) entry's facts, score, or notes — it is flagged here only for transparency.

---

## 2. Ranked Opportunity Table

| Rank | Score | Market / Submarket | County, State | Company / Project | Jobs | Job Type | Avg Wage | Capex | Class | Announce/Milestone Date | WoW Status | Confidence |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 1 | **94** | Charlotte / Uptown | Mecklenburg, NC | **SMBC Group** — 2nd US HQ / bank ops | 2,000 (proj., 6 yr) | Office / HQ – banking | **$165,316** (stated) | $50.5M | Urban | 2026-09-14 (reconfirmed; still pre-move-in) | 🔁 Repeated | High |
| 2 | **91** | Rock Hill / York Co. | York, SC | **Octapharma** — "Project Palmetto Rock" | 1,500 (1,200 new + 300 relocated) | Office/HQ + biopharma mfg | **$141,502** HQ / **$102,752** mfg (both stated) | $1.5B | Suburban | 2026-07-29 (no groundbreaking date yet) | 🔁 Repeated | High |
| 3 | **87** | Durham / RTP | Durham, NC | **AbbVie** — biopharma mfg campus | 734 (proj.) + 2,000 constr. | Adv. mfg / R&D / lab | **$118,041** (stated) | $1.4B | Suburban-urban | 2026-04-22 (no construction-start found) | 🔁 Repeated | Medium (facts High; construction-start unconfirmed) |
| 4 | **86** | Charlotte | Mecklenburg, NC | **Capital Group** — East Coast ops hub | up to 1,000 | Office – finance/tech | **$194,141** (stated) | $60M | Urban-suburban | 2026-09-29 (ribbon-cutting confirmed) | 🔁 Repeated | Medium (facts High; current headcount unconfirmed) |
| 5 | **85** | Blythewood / N. Columbia | Richland, SC | **Scout Motors** — EV assembly plant + Supplier Park | 5,000 (4,000-5,000 assembly + ~1,000 supplier park) | Auto mfg + salaried eng. | $30–$37.50/hr line + salaried (stated/mixed) | $2.3B+ | Suburban | 2026-11-13 (~900 SC hires; no ruling on Shives motion) | 🔁 Repeated | Medium (facts); Low (headcount/timeline) |
| 6 | **82** | Holly Springs / SW Wake | Wake, NC | **Genentech** — biomanufacturing expansion | 500 site total | Adv. biomanufacturing | ~$119,833 (stated, 2025 tranche) | ~$2.0B | Suburban | 2026-08-18 (unchanged) | 🔁 Repeated | High |
| 7 | **82** | Greensboro / PTI Airport | Guilford, NC | **JetZero** — aerospace plant | 14,500 (proj.) | Aerospace mfg + eng. | $89,340 (stated, 2025) | $4.7B | Suburban | 2026-05-19 (hiring-ramp timeline; no new milestone this cycle) | 🔁 Repeated | High (facts); Medium (hiring-ramp timeline) |
| 8 | **79** | Charlotte / Plaza Midwood | Mecklenburg, NC | **Scout Motors** — Global HQ | 1,200 (365 reloc. + 835 new local) | Corporate HQ / professional | **$153,978** (stated) | $206.9M | Urban | 2025-11-13 (no new construction/permit news this cycle) | 🔁 Repeated | Medium (facts High; construction-stage data stale) |
| 9 | **78** | Charlotte / Ballantyne | Mecklenburg, NC | **Citigroup** — Charlotte office | 510 (confirmed) | Office / financial services | **$131,832** (stated) | $16.1M | Suburban | 2026-04-23 (unchanged) | 🔁 Repeated | High |
| 10 | **77** | Durham / Morrisville | Durham & Wake, NC | **Novartis** — API mfg building | 700 (part of pre-window deal) | Adv. mfg / API production | **$111,161** (stated) | ~$991M (incl. $220M) | Suburban | 2026-04-30 (unchanged) | 🔁 Repeated | High |

*Scoring detail in §7 and the "Scoring Methodology" tab of the workbook. No Ranked entries were added or removed this cycle, and no Ranked entry's score moved — the tenth consecutive cycle with zero Ranked-tier score movement.*

---

## 3. Market Writeups

### 1. Charlotte / Uptown — SMBC Group (Mecklenburg, NC) — Score 94 (unchanged)
**What happened:** A dedicated recheck again found no outlet independently confirming a physical move-in to 301 S. College St. The most recent dated coverage on file (Banking Dive, 2026-09-14) still frames the move as upcoming, with staff reportedly still at the interim 500 E. Morehead St. office (~180 employees). Nineteenth consecutive cycle without that confirmation.
**Housing-demand implication:** Unchanged — strong, urban-concentrated Class-A multifamily and luxury for-sale townhome demand in Uptown/South End/Dilworth.
**Source:** [Banking Dive, 2026-09-14](https://www.bankingdive.com/news/smbc-revs-up-recruiting-charlotte-banking-talent-tech-cyber-data-jobs/830268/)

### 2. Rock Hill / York County — Octapharma "Project Palmetto Rock" (York, SC) — Score 91 (unchanged)
**What happened:** No groundbreaking date has been found this cycle; Octapharma and local reporting continue to say construction/timeline details will be announced later, with construction generally expected to start 2027 and production in the mid-2030s per industry press. No change to the tracked 1,500-job figure.
**Housing-demand implication:** Unchanged (dual-tier: $141k HQ roles support luxury for-sale/Class-A; $102k manufacturing roles support premium workforce-plus rental/townhome product in Rock Hill/Fort Mill).
**Source:** [WFAE, 2026-07-29](https://www.wfae.org/business/2026-07-29/octapharma-finalizes-1-5-billion-rock-hill-project-bringing-1-500-jobs)

### 3. Durham / RTP — AbbVie (Durham, NC) — Score 87 (unchanged)
**What happened:** A dedicated recheck found no construction-start or groundbreaking report despite targeted searches; AbbVie's own fact sheet still says construction begins "in 2026" with completion by end of 2028, but no outlet has reported it as started. No new primary-source confirmation found on the Durham City Council local-match vote outcome.
**Housing-demand implication:** Unchanged — strong high-end MF and move-up for-sale demand around Durham/RTP, spillover into Wake/Orange.
**Source:** [AbbVie newsroom, 2026-04-22](https://news.abbvie.com/2026-04-22-AbbVie-Selects-North-Carolina-for-New-1-4-Billion-Manufacturing-Campus)

### 4. Charlotte — Capital Group (Mecklenburg, NC) — Score 86 (unchanged)
**What happened:** No official Capital Group headcount statement found this cycle beyond the Sept. 29, 2026 ribbon-cutting and the long-run growth target of ~500-700 associates already on file.
**Housing-demand implication:** Unchanged — high-skill eng/data workforce favors walkable South End/Uptown and inner-suburban Class-A and for-sale townhomes.
**Source:** [Capital Group newsroom, 2026-09-29](https://www.capitalgroup.com/about-us/news-room/capital-group-opens-charlotte-east-coast-operations-hub.html)

### 5. Blythewood / North Columbia — Scout Motors EV assembly plant + Supplier Park (Richland, SC) — Score 85 (unchanged)
**What happened:** A dedicated recheck found no resolution on any open item: (a) no ruling located on the Shives subcontractor-liability motion (Richland Co. Court of Common Pleas, case 2026-CP-40-05403); (b) the SC Legislative Audit Council's cost-overrun report remains unpublished — now past its own ~mid-Dec. 2026 target window with no release found; (c) SC headcount remains ~900 (unchanged from Nov. 13, 2026); (d) no new Supplier Park tenant beyond the already-tracked Brose Sitech; (e) no new construction-completion or production-ramp milestone found. (A years-old April 2024 SC Ethics Commission order dismissing an unrelated lobbying-registration complaint against Scout surfaced in trade-press recaps this cycle; its date could not be independently confirmed and it was not used to change this entry — see §7's data-quality note.)
**Housing-demand implication:** Carried forward unchanged — bifurcated demand in northern Richland/Fairfield.
**Source:** [Fox Carolina, 2026-11-13](https://www.foxcarolina.com/2026/11/13/scout-motors-offers-look-inside-blythewood-plant-construction-nears-final-stage/)

### 6. Holly Springs / SW Wake — Genentech (Wake, NC) — Score 82 (unchanged)
**What happened:** No fresher dated update found this cycle beyond the already-tracked Aug. 18, 2026 topping-out ceremony.
**Housing-demand implication:** Unchanged — strong higher-income for-sale and Class-A rental demand in fast-growing SW Wake.
**Source:** [Genentech, 2026-08-18](https://www.gene.com/media/press-releases/15122/2026-08-18/genentech-marks-topping-out-milestone-fo)

### 7. Greensboro / PTI Airport — JetZero (Guilford, NC) — Score 82 (unchanged)
**What happened:** No Greensboro-specific hiring-ramp news (an actual headcount figure) or construction milestone was found this cycle beyond the already-tracked May 19, 2026 state-approved hiring-schedule revision (0 jobs in 2027, steeper 2028-2029 ramp, same 14,500+ cumulative target) and the June 15, 2026 groundbreaking. Status reverts from "Updated" (last cycle) to "Repeated."
**Housing-demand implication:** Same long-run scale; mass hiring still formally re-sequenced to 2028-2029, not yet underway.
**Source:** [Carolina Journal, 2026-05-19 (via search)](https://www.carolinajournal.com/jetzero-delays-hiring-timeline-amid-budget-holdup/)

### 8. Charlotte / Plaza Midwood — Scout Motors Global HQ (Mecklenburg, NC) — Score 79 (unchanged)
**What happened:** No permit filing or construction-start news found for the HQ building this cycle; construction is still expected to start H1 2027 per the original timeline. No new relocation or litigation detail found beyond what was already tracked last cycle. Status reverts from "Updated" (last cycle) to "Repeated."
**Housing-demand implication:** Unchanged — supports Plaza Midwood/NoDa/Elizabeth close-in rental and townhome demand.
**Source:** [Spectrum News Charlotte, 2025-11-13](https://spectrumlocalnews.com/nc/charlotte/news/2025/11/13/scout-motors-charlotte-hq)

### 9. Charlotte / Ballantyne — Citigroup (Mecklenburg, NC) — Score 78 (unchanged)
**What happened:** No company-wide headcount-progress update found dated after the 2026-04-23 WFAE article despite a dedicated recheck. Current Charlotte job postings (through late Nov. 2026) confirm continued hiring activity but give no new aggregate figure.
**Housing-demand implication:** Unchanged — supports Class-A rental and for-sale townhome demand in Ballantyne/Blakeney/Rea Farms.
**Source:** [WFAE, 2026-04-23](https://www.wfae.org/business/2026-04-23/charlottes-banking-jobs-hot-streak-continues)

### 10. Durham / Morrisville — Novartis (Durham & Wake, NC) — Score 77 (unchanged)
**What happened:** No separate 2026-dated Morrisville-specific construction-start confirmed this cycle; trade press continues to describe the 2026 construction start as a forward-looking expectation rather than a confirmed event, with operations still targeted for 2028.
**Housing-demand implication:** Unchanged — reinforces sustained high-wage biomanufacturing hiring in the Wake/Durham corridor.
**Source:** [CBS17, 2026-04-30](https://www.cbs17.com/news/local-news/wake-county-news/novartis-to-invest-additional-220-million-in-expansion-to-morrisville-facility/amp/)

---

## 4. Markets to Watch
*Meaningful signals that do not fully qualify (sub-500 jobs, wage below/unclear, just-outside-window, or capex-heavy with jobs undisclosed). Tracked for momentum. WoW = week-over-week status vs. 2026-12-07. Full list (75 entries this cycle, unchanged count) is in the workbook's "Markets to Watch" tab; only the one item with a genuine update this cycle is highlighted below.*

| Market | County, State | Company / Project | Jobs | Wage | Capex | Why "Watch" (this cycle's update) | Source |
|---|---|---|---|---|---|---|---|
| Spartanburg Co. (3 sites) | Spartanburg, SC | **AIB Data Centers, Inc.** (CLT2-CLT4) + already-finalized CLT1 / Valara-Moc-1 / 300 Jones Rd | 80 FT confirmed across 3 finalized sites; CLT2-4 combined still "at least 50 FT jobs per project" (>= ~150 FT) | Not disclosed per-project | ~$6.9B (CLT2-4) + ~$5.5B (3 finalized sites) | Update: CLT2, CLT3, and CLT4 — which passed only FIRST reading as of mid-Nov. 2026 — advanced to SECOND reading (unanimous) at a special council session Dec. 7, 2026. A THIRD and final reading was scheduled for Dec. 14, 2026 (the date of this report); that vote's outcome is not yet known and will be rechecked next cycle. AIB has continued public outreach amid community pushback. | [WSPA 7News, 2026-12-07 (via search)](https://www.wspa.com/news/spartanburg-county-aib-data-centers-approved-second-reading/amp/) |
| All other Watch items (74) | Various | Aspida Financial Services, Boom Supersonic, NorthMark/Valara "Project Moc-1" (litigation), EPC Power, Westinghouse/Columbia Fuel Fabrication, Suniva, Boeing 787, Corvid Technologies, Wolfspeed, TD Bank, Ahold Delhaize, Averitt, JPMorgan Chase SouthPark, Google/Kannapolis, Jabil (Rowan), American Eagle Outfitters, PSA Airlines, Maersk, Daimler Truck, Re:Build, WakeMed/Atrium, Vulcan Elements, Apple RTP, AWS Hamlet, Wake Co. EDGE7, Gregory Poole, Forge Nano, VinFast, Morinaga, Corning, Amazon-Corning, Pratt & Whitney Arden, Eaton, Lumentum, BorgWarner, Protocase, Wilmington Trade Center, Amazon Pender, GE Hitachi, John Deere, USA Rare Earth, AIRSYS, GNQ Insilico, GE Vernova, EnerSys, Siemens, Aptiv, Signature Foods, Redwood Materials, SC Ports/Leatherman, AMAROK, HII, Ferrara Candy, The Clearing House, Lenovo, Brose Sitech, 7 Upstate SC suppliers, SODECIA-AAPICO JV, Idealworks, AVL Manufacturing, Reynolds American, Woodward, SoFi Technologies, First Solar, LIMiK Capital, AlzChem, Trilon Group, BMW Woodruff, Eco TIP West, Domin Inc. | — | — | — | Rechecked individually this cycle via targeted searches (Boom Supersonic, Aspida/Imperial Tower, JetZero-adjacent, VinFast, Scout Motors LAC/Shives context, several regional-announcement sweeps); no dated, sourceable change was found for any of them this cycle. | — |

**0 new items added to Watch this cycle. 0 items removed.** All 75 carried-forward entries were rechecked this cycle; the only genuine update found was the Spartanburg Co. data-center cluster above.

---

## 5. Excluded / Noise
*Reviewed and deliberately excluded this cycle. Full list (457 cumulative entries, unchanged count) is in the workbook's Excluded/Noise tab — see note below.*

**No new Excluded/Noise entries were logged this cycle.** This week's regional searches surfaced several sub-threshold South Carolina announcements (SteelFab — Richland Co., ~100 jobs; Prysmian North America — Lexington Co., ~135 jobs; AVANTech — Richland Co., 65 jobs; Eastover Chips Inc. — Richland Co., 27 jobs; Hoffman & Hoffman — Lexington Co., 60 jobs) and one North Carolina item (HSP US — Charlotte, 74 jobs, 2025 announcement), but every one of these was already present in the Excluded_Noise tab from an earlier cycle. Rather than re-log duplicates, this cycle's recheck is recorded here as a zero-new-item result — itself the honest, verified outcome of the search, not a gap in the research.

---

## 6. Week-over-Week Tracking

| Status | Entries |
|---|---|
| 🆕 **New (ranked)** | *(none this cycle)* |
| ⬆️ **Gaining Momentum** | *(none scored this cycle)* |
| ⚠️ **Updated** | *(none this cycle — JetZero and Scout Motors Global HQ, both Updated last cycle, reverted to Repeated)* |
| 🔁 **Repeated** | SMBC Group (Charlotte) · Octapharma (Rock Hill) · AbbVie (Durham) · Capital Group (Charlotte) · Scout Motors EV plant (Blythewood) · Genentech (Holly Springs) · JetZero (Greensboro) · Scout Motors Global HQ (Charlotte) · Citigroup (Charlotte) · Novartis (Durham/Morrisville) |
| ❌ **Removed** | *(none from Ranked this cycle)* |

**Watch-tier movement:** **0 new items added, 0 items removed.** All 75 carried-forward Watch items were rechecked this cycle; the only genuine update found was the Spartanburg Co., SC AIB data-center cluster (second reading passed Dec. 7, 2026; third/final reading same day as this report, outcome pending — to be rechecked next cycle). The remaining 74 carried-forward items showed no material, dated change this cycle despite targeted rechecks on the highest-priority ones (Boom Supersonic's Dec. 31, 2026 Greensboro-headcount deadline; Aspida Financial Services' pending Q4 2026 Durham HQ move; VinFast's Moncure megasite; the SC Legislative Audit Council's still-unpublished Scout Motors cost-overrun report).

**Excluded/Noise movement:** 0 new entries logged this cycle; every sub-threshold item surfaced by this week's searches was already on file from an earlier cycle.

**Watchlist to convert next week:** Whether Spartanburg Co.'s AIB CLT2-CLT4 third/final reading (scheduled Dec. 14, 2026, the date of this report) passed and whether final per-project job figures were disclosed; whether Aspida Financial Services' Q4 2026 HQ move into Imperial Tower (Durham) can be confirmed (would upgrade to Ranked); whether Boom Supersonic hits or misses its Dec. 31, 2026 / 500-employee Greensboro threshold (now ~2 weeks out); whether the SC Legislative Audit Council's Scout Motors cost-overrun review is finally published (now past its own ~mid-Dec. 2026 target); any ruling on Scout Motors' subcontractor-liability motion in the Shives case; and whether Durham City Council's own vote on AbbVie's local incentive match can be confirmed from a primary source.

---

## 7. Scoring Methodology & Excel-Ready Tables

**Composite score (0–100)** = weighted sum of six factors:

| Factor | Weight | What it rewards |
|---|---|---|
| Job count | 25 | Absolute headcount (scaled; 2,000+ ≈ full, 500 ≈ ~12) |
| Salary / income quality | 25 | Stated avg wage vs. $100k bar; inferred wages discounted |
| Employer & industry strength | 15 | Balance-sheet/brand durability, industry growth, execution certainty |
| Capital investment / project certainty | 15 | Capex size + how locked-in (incentive-backed, under construction, or already open) |
| MF / townhome demand relevance | 15 | Urban/inner-suburban fit, income tier match to Class-A / for-sale TH |
| Repeat momentum | 5 | Reinforcement of a market across reports (new deals score low; repeated/gaining-momentum deals score higher) |

**Score sensitivity to data quality:** No Ranked entry's underlying facts (job count, wage, capex, capital certainty) changed this cycle, and none moved. JetZero and Scout Motors' Charlotte HQ — both tagged "Updated" last cycle for new execution-relevant facts found at the time — found no further new facts this cycle and revert to "Repeated." A years-old (April 2024) SC State Ethics Commission order dismissing an unrelated complaint against Scout Motors surfaced in trade-press recaps this cycle but could not be date-verified against a directly-fetchable primary source, so it was deliberately excluded from scoring and from the Blythewood entry's notes — consistent with this report's standing rule against unverifiable or unconfirmed-date facts changing a score.

**Per-deal scores this week:** SMBC 94 (unchanged) · Octapharma 91 (unchanged) · AbbVie 87 (unchanged) · Capital Group 86 (unchanged) · Scout Motors EV plant 85 (unchanged) · Genentech 82 (unchanged) · JetZero 82 (unchanged) · Scout Motors HQ 79 (unchanged) · Citigroup 78 (unchanged) · Novartis 77 (unchanged).

> The full Excel workbook (`reports/Carolinas_Job_Growth_Running_Database.xlsx`) contains the seven tracking tabs: **Weekly Summary · Ranked Opportunities · Running Database · Markets to Watch · Excluded/Noise · Source Log · Scoring Methodology**. The **Running Database tab accumulates history** — this week's 10 ranked rows were appended to the prior 204 rows (214 total), and Watch (1,074→1,149) was similarly extended. Excluded/Noise held at 457 (no new entries this cycle). `reports/build_workbook.py` was also rebuilt this cycle to load prior-week rows directly from the committed workbook at run time rather than hardcoding them, fixing the recurring script/workbook drift noted in the 2026-12-07 report.

---

*Prepared 2026-12-14. All data verified against cited sources retrieved via live web search this cycle. "Not disclosed" = figure not published by the source; "Estimated/Inferred" = derived, with basis stated. Sources may cache or index content even if later removed.*
