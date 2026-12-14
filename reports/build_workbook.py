"""Build the Carolinas Job Growth & Housing Demand running database (.xlsx).

One row per company/project announcement. Tabs:
Weekly Summary · Ranked Opportunities · Running Database · Markets to Watch ·
Excluded/Noise · Source Log · Scoring Methodology

ARCHITECTURE (changed 2026-12-14): earlier versions of this script hardcoded
every historical week's rows as WEEK_N_RUNNING / WEEK_N_WATCH / WEEK_N_EXCLUDED
/ WEEK_N_SCORE_DETAIL literals and concatenated them all. That drifted out of
sync with the committed workbook more than once (weeks were added to the
workbook by hand, or a commit of the script's new WEEK_N blocks was lost,
leaving the script unable to regenerate the file it was supposed to own).

This version instead loads the CURRENT committed workbook's accumulating tabs
(Running Database, Markets to Watch, Excluded_Noise, and the per-deal
score-rationale table inside Scoring Methodology) at run time via openpyxl —
whatever is on disk IS prior history, by construction — and appends only
THIS WEEK's new rows before re-writing the whole file. A run can never again
"forget" history that's already in the committed .xlsx, and there is nothing
left to keep manually in sync. For a new week: bump REPORT_DATE/WINDOW/
PRIOR_REPORT_DATE/PRIOR_WINDOW below, edit the THIS_WEEK_* literals in the
"THIS WEEK'S DATA" section, and run the script again.

Re-runnable, with one caveat: re-running it twice for the SAME report date
would double-append that week's rows (the loader has no way to know a row
"already" came from this script vs. a prior run). Run it once per report date.
"""
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

REPORT_DATE = "2026-12-14"
WINDOW = "2026-06-14 to 2026-12-14"  # trailing 6 months

PRIOR_REPORT_DATE = "2026-12-07"
PRIOR_WINDOW = "2026-06-07 to 2026-12-07"

OUT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Carolinas_Job_Growth_Running_Database.xlsx")

HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
SUB_FONT = Font(italic=True, size=9, color="595959")
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ============================================================================
# Loader: pull prior-weeks' history straight off the committed workbook
# ============================================================================
def _load_prior_rows(sheet_name):
    """Return all data rows (list-of-lists, header excluded) from `sheet_name`
    in the workbook currently on disk at OUT_PATH. Returns [] if the file or
    the sheet doesn't exist yet (e.g. a from-scratch rebuild)."""
    if not os.path.exists(OUT_PATH):
        return []
    wb = load_workbook(OUT_PATH, data_only=True)
    if sheet_name not in wb.sheetnames:
        return []
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) <= 1:
        return []
    return [list(r) for r in rows[1:]]


def _load_prior_score_detail():
    """The per-deal score-rationale table lives inside the 'Scoring
    Methodology' sheet, below the fixed SCORING factor table. Find it by
    locating the header row that matches SCORE_DETAIL_HEADERS."""
    if not os.path.exists(OUT_PATH):
        return []
    wb = load_workbook(OUT_PATH, data_only=True)
    if "Scoring Methodology" not in wb.sheetnames:
        return []
    ws = wb["Scoring Methodology"]
    rows = list(ws.iter_rows(values_only=True))
    header_idx = None
    for i, r in enumerate(rows):
        if list(r[:4]) == list(SCORE_DETAIL_HEADERS):
            header_idx = i
            break
    if header_idx is None:
        return []
    out = []
    for r in rows[header_idx + 1:]:
        if r[0] is None and r[1] is None:
            continue
        out.append(list(r[:4]))
    return out


# ============================================================================
# Running Database: one row per announcement (full schema)
# ============================================================================
RUNNING_HEADERS = [
    "report_date", "status_wow", "rank", "score", "market_submarket", "county", "state",
    "company_project", "industry", "announcement_type", "job_count", "job_count_type",
    "salary_wage_stated", "salary_inferred", "capital_investment", "incentives", "timeline",
    "source_date", "source_url", "confidence", "job_type", "urban_suburban_rural",
    "housing_demand_implication", "notes",
]

WATCH_HEADERS = [
    "report_date", "market_submarket", "county", "state", "company_project", "job_count",
    "capital_investment", "salary_note", "why_watch", "source_date", "source_url", "confidence",
]

EXCLUDED_HEADERS = ["report_date", "company_project", "market", "state", "jobs", "announce_date", "reason_excluded", "source_url"]

SOURCE_HEADERS = ["source_name", "tier", "url", "coverage", "used_for"]

SCORING_HEADERS = ["factor", "weight", "what_it_rewards"]
SCORING = [
    ["Job count", 25, "Absolute headcount (scaled; 2,000+ ~ full, 500 ~ ~12)"],
    ["Salary / income quality", 25, "Stated avg wage vs $100k bar; inferred wages discounted"],
    ["Employer & industry strength", 15, "Balance-sheet/brand durability, industry growth, execution certainty"],
    ["Capital investment / project certainty", 15, "Capex size + lock-in (incentive-backed, under construction)"],
    ["MF / townhome demand relevance", 15, "Urban/inner-suburban fit; income tier match to Class-A / for-sale TH"],
    ["Repeat momentum", 5, "Reinforcement of a market across reports (new = low; gaining-momentum = higher)"],
    ["TOTAL", 100, ""],
]

SCORE_DETAIL_HEADERS = ["report_date", "company_project", "score", "score_rationale"]

# ============================================================================
# PRIOR HISTORY — loaded from the committed workbook (all weeks through
# PRIOR_REPORT_DATE). Do not hand-edit; this is what makes the tabs accumulate.
# ============================================================================
PRIOR_RUNNING = _load_prior_rows("Running Database")
PRIOR_WATCH = _load_prior_rows("Markets to Watch")
PRIOR_EXCLUDED = _load_prior_rows("Excluded_Noise")
PRIOR_SCORE_DETAIL = _load_prior_score_detail()

# ============================================================================
# THIS WEEK'S DATA — Week of 2026-12-14
# ============================================================================

# ---- Ranked Opportunities / Running Database additions ----
THIS_WEEK_RUNNING = [
    ["2026-12-14", "Repeated", 1, 94, "Charlotte / Uptown", "Mecklenburg", "NC",
     "SMBC Group — 2nd US HQ / bank operations", "Banking / financial services",
     "No confirmed move-in milestone this cycle", 2000, "Projected (6 yr)",
     "$165,316 avg (stated; vs county $90,706)", "N/A — stated", "$50.5M",
     "JDIG up to $70.0M / 12 yr; $23.3M IDF-Utility Account", "Jobs phased over 6 yr",
     "2026-09-14", "https://www.bankingdive.com/news/smbc-revs-up-recruiting-charlotte-banking-talent-tech-cyber-data-jobs/830268/",
     "High", "Office / HQ banking", "Urban",
     "Premier high-income signal; Class-A urban MF + high-end for-sale TH in Uptown/South End/Dilworth.",
     "A dedicated recheck again found no outlet independently confirming a physical move-in to 301 S. College St. "
     "this cycle; the most recent dated coverage on file (Banking Dive, 2026-09-14) still frames the move as "
     "upcoming, with staff reportedly still at the interim 500 E. Morehead St. office. Nineteenth consecutive "
     "cycle without that confirmation. Score held flat at 94."],

    ["2026-12-14", "Repeated", 2, 91, "Rock Hill / York Co.", "York", "SC",
     "Octapharma — \"Project Palmetto Rock\" HQ + manufacturing campus", "Biopharmaceutical (plasma fractionation)",
     "No groundbreaking date found this cycle", 1500, "Projected (1,200 new + 300 relocated)",
     "$141,502 avg HQ / $102,752 avg mfg (both stated)", "N/A — stated", "$1.5B",
     "Fee-in-lieu-of-tax; $65M SC Coordinating Council Closing Fund grant to York Co.",
     "No groundbreaking date found this cycle; company and local reporting continue to say construction/timeline "
     "details will be announced later, with construction generally expected to start 2027 and production in the "
     "mid-2030s per industry press. No change to the tracked 1,500-job figure.",
     "2026-07-29", "https://www.wfae.org/business/2026-07-29/octapharma-finalizes-1-5-billion-rock-hill-project-bringing-1-500-jobs",
     "High", "Office/HQ + biopharma mfg", "Suburban",
     "Dual-tier: $141k HQ roles -> luxury for-sale/Class-A in Rock Hill/Fort Mill; $102k mfg roles -> premium "
     "workforce-plus rental/TH.",
     "No groundbreaking date found this cycle despite a dedicated recheck; Octapharma continues to say "
     "construction/timeline details will be announced at a later date. No change to any tracked fact. Score "
     "held flat at 91."],

    ["2026-12-14", "Repeated", 3, 87, "Durham / RTP", "Durham", "NC",
     "AbbVie — biopharma manufacturing campus", "Biopharma / life sciences mfg",
     "No new groundbreaking/hiring milestone this cycle", 734, "Projected (+2,000 construction)",
     "$118,041 avg (stated; vs county $102,817)", "N/A — stated", "$1.4B",
     "JDIG up to $19.3M / 12 yr; $6.4M IDF-Utility; Durham Co. $15.45M performance-based award",
     "A dedicated recheck found no construction-start or groundbreaking report despite targeted searches; "
     "AbbVie's own fact sheet still says construction begins \"in 2026\" with completion by end of 2028, but no "
     "outlet has reported it as started. No new primary-source confirmation found on the Durham City Council "
     "local-match vote outcome.",
     "2026-04-22", "https://governor.nc.gov/news/press-releases/2026/04/22/governor-stein-announces-abbvie-build-new-14-billion-manufacturing-campus-durham",
     "High", "Adv. mfg / R&D / lab", "Suburban-urban",
     "High-end MF + move-up for-sale around Durham/RTP; spillover Wake/Orange.",
     "No construction-start or Durham City Council local-match vote outcome found this cycle despite a dedicated "
     "recheck; Durham County's $15.45M performance-based incentive remains the latest confirmed fact. Score held "
     "flat at 87."],

    ["2026-12-14", "Repeated", 4, 86, "Charlotte", "Mecklenburg", "NC",
     "Capital Group — East Coast ops hub (opened; target 500-700 associates)", "Investment mgmt / finance + tech",
     "No official current-headcount update this cycle", 1000,
     "Projected (raised from 600; no official current-headcount figure)",
     "$194,141 avg (stated; NC Commerce JDIG figure)", "N/A — stated", "$60M",
     "JDIG up to $17.2M / 12 yr; $5.7M IDF-Utility; $19.4M state grant/12yr + $2.2M training funds + $1M local",
     "No official Capital Group headcount statement found this cycle beyond the Sept. 29, 2026 ribbon-cutting and "
     "the long-run growth target of ~500-700 associates already on file.",
     "2026-09-29", "https://www.capitalgroup.com/about-us/news-room/capital-group-opens-charlotte-east-coast-operations-hub.html",
     "Medium (facts High; current headcount unconfirmed)", "Office — finance/tech", "Urban-suburban",
     "High-skill eng/data workforce -> walkable South End/Uptown & inner-suburban Class-A and for-sale TH.",
     "No official current-headcount figure found this cycle despite a dedicated recheck; only the long-run "
     "~500-700 associate target and the already-tracked Hampton Roads closure detail remain on file. Score held "
     "flat at 86."],

    ["2026-12-14", "Repeated", 5, 85, "Blythewood / N. Columbia", "Richland", "SC",
     "Scout Motors — EV assembly plant + Supplier Park", "Automotive / EV manufacturing",
     "No ruling on Shives motion; LAC cost-overrun report still unpublished", 5000,
     "Projected (4,000-5,000 assembly + ~1,000 supplier-park; SC headcount ~900, unchanged from Nov. 13)",
     "$30-$37.50/hr line (stated); salaried higher", "Estimated/Inferred mix supports above-median HH income",
     "$2.3B+ (site $2.0B + $25M training center + $300M Supplier Park)",
     "State/local package (2023); $25M readySC; SC Legislative Audit Council/Inspector General joint review due "
     "~mid-Dec 2026, not yet published",
     "A dedicated recheck found no ruling on the Shives subcontractor-liability motion (Richland Co. Court of "
     "Common Pleas, case 2026-CP-40-05403) and no published SC Legislative Audit Council cost-overrun report — "
     "now past its own ~mid-Dec. 2026 target window with no release found. SC headcount remains ~900 (unchanged "
     "from Nov. 13, 2026); no new Supplier Park tenant beyond the already-tracked Brose Sitech; no new "
     "construction-completion or production-ramp milestone found.",
     "2026-11-13", "https://www.foxcarolina.com/2026/11/13/scout-motors-offers-look-inside-blythewood-plant-construction-nears-final-stage/",
     "Medium (facts); Low (headcount/timeline)", "Auto mfg + salaried eng.", "Suburban",
     "Bifurcated: salaried/professional -> higher-income for-sale & Class-A; hourly base + supplier-park jobs -> "
     "workforce/missing-middle rental in N. Richland/Fairfield.",
     "No ruling on the Shives motion, no published LAC report, no new Supplier Park tenant, and no headcount or "
     "construction milestone beyond what was already tracked last cycle — all open items carry forward "
     "unresolved. No change to jobs/wage/capex fundamentals. Score held flat at 85."],

    ["2026-12-14", "Repeated", 6, 82, "Holly Springs / SW Wake", "Wake", "NC",
     "Genentech — biomanufacturing expansion", "Adv. biomanufacturing",
     "No new milestone this cycle", 500, "Projected (site total)",
     "~$119,833 avg (stated, 2025 tranche)", "N/A — stated", "~$2.0B",
     "JDIG up to $9.85M / 12 yr (original 420-job award)",
     "No fresher dated update found this cycle beyond the already-tracked Aug. 18, 2026 topping-out ceremony.",
     "2026-08-18", "https://www.gene.com/media/press-releases/15122/2026-08-18/genentech-marks-topping-out-milestone-fo",
     "High", "Adv. biomanufacturing", "Suburban",
     "Strong higher-income for-sale + Class-A rental demand in fast-growing SW Wake.",
     "No fresher dated update found this cycle beyond the already-tracked Aug. 18, 2026 topping-out ceremony; the "
     "unresolved 2029-vs-2031 operational-date discrepancy remains unresolved. Score held flat at 82."],

    ["2026-12-14", "Repeated", 7, 82, "Greensboro / PTI Airport", "Guilford", "NC",
     "JetZero — aerospace plant (hiring-ramp timeline formally revised)", "Aerospace / advanced manufacturing",
     "No new milestone this cycle; construction proceeding", 14500,
     "Projected (cumulative target unchanged; annual ramp re-sequenced)", "$89,340 avg (stated, 2025)",
     "N/A — stated (2025)", "$4.7B",
     "Transformative JDIG up to $1.018B / 37 yr; Guilford grant $75.9M / 20 yr; $100M lender loan (Sept. 2026)",
     "No Greensboro-specific hiring-ramp news (an actual headcount figure) or construction milestone found this "
     "cycle beyond the already-tracked May 19, 2026 state-approved hiring-schedule revision (0 jobs in 2027, "
     "steeper 2028-2029 ramp, same 14,500+ cumulative target) and the June 15, 2026 groundbreaking.",
     "2026-05-19", "https://www.carolinajournal.com/jetzero-delays-hiring-timeline-amid-budget-holdup/",
     "High (facts); Medium (hiring-ramp timeline)", "Aerospace mfg + eng.", "Suburban",
     "Same long-run scale; mass hiring now formally re-sequenced to 2028-2029, not yet underway.",
     "No new fact found this cycle; last cycle's state-approved hiring-ramp revision (same 14,500+ cumulative "
     "target, re-sequenced annual pacing) remains the latest milestone. Status moves from Updated back to "
     "Repeated. Score held flat at 82."],

    ["2026-12-14", "Repeated", 8, 79, "Charlotte / Plaza Midwood", "Mecklenburg", "NC",
     "Scout Motors — Global HQ", "Automotive (EV) — corporate HQ",
     "No permit/construction progress found this cycle", 1200,
     "Projected (365 relocating + 835 new local hires)", "$153,978 avg (stated)", "N/A — stated", "$206.9M",
     "Original 2025-11-12 HQ incentive/relocation commitment",
     "No permit filing or construction-start news found for the HQ building this cycle; construction is still "
     "expected to start H1 2027 per the original timeline. No new relocation or litigation detail found beyond "
     "what was already tracked last cycle (350+ relocating Virginia employees already in temporary Charlotte "
     "offices; unresolved lease-vs-construction discrepancy in CoStar's March 2026 coverage).",
     "2025-11-13", "https://spectrumlocalnews.com/nc/charlotte/news/2025/11/13/scout-motors-charlotte-hq",
     "Medium (facts High; construction-stage data stale)", "Corporate HQ / professional", "Urban",
     "Supports Plaza Midwood/NoDa/Elizabeth close-in rental and townhome demand from a young, high-wage corporate "
     "workforce.",
     "No new fact found this cycle beyond what was already tracked last cycle. Status moves from Updated back to "
     "Repeated. Score held flat at 79."],

    ["2026-12-14", "Repeated", 9, 78, "Charlotte / Ballantyne", "Mecklenburg", "NC",
     "Citigroup — Charlotte office (hiring ramp proceeding)", "Banking / financial services",
     "No new milestone this cycle", 510,
     "Confirmed (stated); facility ultimately to house 785 employees incl. ~275 relocated",
     "$131,832 avg (stated)", "N/A — stated", "$16.1M", "JDIG up to $8.9M / 10 yr",
     "No company-wide headcount-progress update found dated after the 2026-04-23 WFAE article despite a dedicated "
     "recheck this cycle; current Charlotte job postings (through late Nov. 2026) confirm continued hiring "
     "activity but give no new aggregate figure. The unresolved discrepancy between two secondary growth-target "
     "figures (Axios ~800 over 3 yrs vs. a real-estate-data source's ~860 by 2027) remains unresolved.",
     "2026-04-23", "https://www.wfae.org/business/2026-04-23/charlottes-banking-jobs-hot-streak-continues",
     "High", "Office / financial services", "Suburban",
     "Supports Class-A rental and for-sale townhome demand in south Mecklenburg's Ballantyne/Blakeney/Rea Farms "
     "corridor.",
     "No headcount-progress update found dated after the 2026-04-23 WFAE article despite a dedicated recheck. "
     "Score held flat at 78."],

    ["2026-12-14", "Repeated", 10, 77, "Durham / Morrisville", "Durham & Wake", "NC",
     "Novartis — API mfg building", "Adv. mfg / API production",
     "No new in-window milestone this cycle", 700, "Projected (part of pre-window deal)",
     "$111,161 avg (stated)", "N/A — stated", "~$991M (incl. $220M)",
     "Part of original $771M package; $7.6M NC cash-incentive component",
     "No separate 2026-dated Morrisville-specific construction-start confirmed this cycle; trade press continues "
     "to describe the 2026 construction start as a forward-looking expectation rather than a confirmed event, "
     "with operations still targeted for 2028. Novartis's broader NC manufacturing hub groundbreaking (Dec. 11, "
     "2025, pre-window) remains the project's sole confirmed construction-start event found to date.",
     "2026-04-30", "https://www.cbs17.com/news/local-news/wake-county-news/novartis-to-invest-additional-220-million-in-expansion-to-morrisville-facility/amp/",
     "High", "Adv. mfg / API production", "Suburban",
     "Reinforces sustained high-wage biomanufacturing hiring in Wake/Durham corridor.",
     "No separate 2026-dated Morrisville-specific construction-start confirmed this cycle; sources still describe "
     "2026 construction as a forward expectation rather than a confirmed event. Score held flat at 77."],
]

# ---- Markets to Watch additions ----
# Carry forward every entry from the prior cycle's roster with this week's
# report_date; update the text for any entry with a genuine finding this
# cycle (only the Spartanburg Co. data-center cluster this week).
_PRIOR_WATCH_LAST_CYCLE = [r for r in PRIOR_WATCH if r[0] == PRIOR_REPORT_DATE]

THIS_WEEK_WATCH = []
for r in _PRIOR_WATCH_LAST_CYCLE:
    row = list(r)
    row[0] = REPORT_DATE
    if "AIB Data Centers" in str(row[4]) and "Spartanburg" in str(row[2]):
        row[4] = ("AIB Data Centers, Inc. (CLT1-CLT4) + Valara/Numara \"Project Moc-1\" + 300 Jones Road "
                  "Associates LLC -- Spartanburg Co. data-center agreements: 3 given FINAL APPROVAL Nov. 16, "
                  "2026 (AIB CLT1, Valara/Moc-1, 300/430 Jones Rd); AIB CLT2-CLT4 passed SECOND reading Dec. 7, "
                  "2026; THIRD/final reading scheduled Dec. 14, 2026 (outcome not yet known as of this report)")
        row[8] = ("UPDATE: AIB CLT2, CLT3 and CLT4 — which passed only first reading as of mid-Nov. 2026 — "
                   "advanced to SECOND reading (unanimous) at a special council session on Dec. 7, 2026; a "
                   "THIRD and final reading was scheduled for Dec. 14, 2026 (the date of this report), so the "
                   "outcome of that vote is not yet known and will be rechecked next cycle. Combined CLT2-CLT4 "
                   "investment remains reported at ~$6.9B (CLT2 = 65MW; CLT3 & CLT4 = 50MW each), with jobs "
                   "disclosed only as \"at least 50 full-time jobs per project\" (>= ~150 FT aggregate) plus "
                   "~300 temporary construction jobs per project. The county's 1-year data-center moratorium "
                   "remains in effect; AIB has continued public outreach, describing itself as \"working to be "
                   "a good neighbor\" amid continued community pushback (Fox Carolina, Dec. 9, 2026).")
        row[9] = "2026-12-07"
        row[10] = "https://www.wspa.com/news/spartanburg-county-aib-data-centers-approved-second-reading/amp/"
        row[11] = "High (vote outcomes); Medium (precise aggregate investment figure, which varies by outlet)"
    THIS_WEEK_WATCH.append(row)

# ---- Excluded / Noise additions ----
# No new qualifying OR clearly-new sub-threshold items were identified this
# cycle beyond what prior cycles already logged; every candidate surfaced by
# this cycle's searches (SteelFab/Richland, Prysmian/Lexington, AVANTech,
# Eastover Chips, Hoffman & Hoffman/Lexington, HSP US/Charlotte, etc.) was
# already present in the Excluded_Noise tab from an earlier cycle. Logging
# zero new rows this week is itself the honest result of the recheck.
THIS_WEEK_EXCLUDED = []

# ---- Source Log additions (new sources actually used this cycle) ----
THIS_WEEK_SOURCES = [
    ["WSPA 7News", "journal", "https://www.wspa.com/", "Spartanburg Co. SC",
     "AIB Data Centers CLT2-CLT4 second-reading approval (Dec. 7, 2026) and third-reading scheduling (Dec. 14, 2026)"],
]

# ---- Score-rationale additions (mirrors THIS_WEEK_RUNNING) ----
THIS_WEEK_SCORE_DETAIL = [
    ["2026-12-14", "SMBC Group (Charlotte)", 94, "No independently confirmed move-in this cycle; all underlying facts (jobs, wage, capex) unchanged. Held flat."],
    ["2026-12-14", "Octapharma (Rock Hill)", 91, "No groundbreaking date found this cycle; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "AbbVie (Durham)", 87, "No construction-start or incentive-vote outcome found this cycle; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "Capital Group (Charlotte)", 86, "No official current-headcount figure found this cycle; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "Scout Motors EV plant (Blythewood)", 85, "No ruling on Shives motion, no published LAC report, no new Supplier Park tenant or construction milestone this cycle; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "Genentech (Holly Springs)", 82, "No fresher update found this cycle beyond the already-tracked topping-out ceremony; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "JetZero (Greensboro)", 82, "No new milestone this cycle beyond last cycle's state-approved hiring-ramp revision; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "Scout Motors HQ (Charlotte)", 79, "No permit or construction-start news this cycle; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "Citigroup (Charlotte)", 78, "No headcount-progress update found this cycle; no change to jobs/wage/capex. Held flat."],
    ["2026-12-14", "Novartis (Durham/Morrisville)", 77, "No separate Morrisville construction-start confirmed this cycle; no change to jobs/wage/capex. Held flat."],
]

# ============================================================================
# Assemble accumulated tabs: prior history (loaded from disk) + this week
# ============================================================================
RUNNING = PRIOR_RUNNING + THIS_WEEK_RUNNING
WATCH = PRIOR_WATCH + THIS_WEEK_WATCH
EXCLUDED = PRIOR_EXCLUDED + THIS_WEEK_EXCLUDED
SCORE_DETAIL = PRIOR_SCORE_DETAIL + THIS_WEEK_SCORE_DETAIL

# Source Log is a reference catalog, not a weekly-accumulating log: load prior
# rows and append only genuinely new source rows (dedupe by source_name).
_PRIOR_SOURCES = _load_prior_rows("Source Log")
_existing_source_names = {r[0] for r in _PRIOR_SOURCES}
SOURCES = _PRIOR_SOURCES + [r for r in THIS_WEEK_SOURCES if r[0] not in _existing_source_names]

# ============================================================================
# Weekly Summary
# ============================================================================
SUMMARY_LINES = [
    ("Report", "Carolinas Job Growth & Housing Demand Report"),
    ("Week / Report date", REPORT_DATE + "  (Week 22)"),
    ("Coverage window", WINDOW + "  (trailing 6 months)"),
    ("Geography", "North Carolina + South Carolina"),
    ("Qualifying (ranked) deals this week", str(len(THIS_WEEK_RUNNING))),
    ("Qualifying (ranked) deals — cumulative", str(len(RUNNING))),
    ("Markets to Watch this week", str(len(THIS_WEEK_WATCH))),
    ("Excluded / Noise this week", str(len(THIS_WEEK_EXCLUDED))),
    ("", ""),
    ("Top market", "Charlotte / Uptown (Mecklenburg, NC) — SMBC Group, score 94 (unchanged) — no independently "
     "confirmed physical move-in found this cycle either despite a dedicated recheck."),
    ("Top mover", "No Ranked-tier score movement this cycle — all ten entries held flat for a tenth consecutive "
     "cycle. All five regions were searched broadly for new 500+ job/$100k+ wage qualifying announcements and "
     "none were found. The only genuinely new, dated development this cycle was procedural: Spartanburg Co., "
     "SC's AIB CLT2-CLT4 data-center agreements (Watch tier, jobs/wage below the Ranked bar) passed second "
     "reading on Dec. 7, 2026, with a third/final reading scheduled for Dec. 14, 2026 (the date of this report) "
     "whose outcome is not yet known."),
    ("Key takeaway", "A quiet cycle: no new Ranked-tier finds, no Ranked-tier score movement, and no new Watch or "
     "Excluded/Noise items were identified beyond what prior cycles already logged. Every one of the 75 "
     "carried-forward Watch items was rechecked; the only one with a genuine update was the Spartanburg Co. "
     "data-center cluster (AIB CLT2-CLT4 advancing from first to second reading, third/final reading pending "
     "same-day). JetZero and Scout Motors' Charlotte HQ, both tagged 'Updated' last cycle, found no further new "
     "facts this cycle and revert to 'Repeated.'"),
    ("Coverage note", "All five regions (Charlotte metro, NC Triangle, NC Triad/WNC/Coastal, Upstate SC, SC "
     "Midlands/Lowcountry) received a research pass this cycle, rechecking every Ranked entry directly and "
     "searching broadly for new qualifying announcements and new noise. No numbers were invented; 'Not "
     "disclosed' marks missing figures and 'Estimated/Inferred' marks derived ones with basis stated."),
    ("Window note", "Trailing 6 months now runs 2026-06-14 to 2026-12-14 — the window advanced one week. No "
     "Ranked entry's sole milestone aged out this cycle; several Ranked entries' primary announcement dates "
     "predate the current window but are kept qualifying on the basis of continuous active-commitment status "
     "and subsequent in-window milestones, consistent with every prior cycle's established practice."),
    ("Data-quality note", "A years-old (April 2024) SC State Ethics Commission order dismissing a lobbying-"
     "registration complaint against Scout Motors surfaced in trade-press recaps this cycle; its issuance date "
     "could not be independently confirmed (the source domain could not be directly fetched in this session), "
     "so it is noted here only and was NOT used to change the Scout Motors (Blythewood) entry's facts, score, "
     "or notes. All other previously-flagged unresolved discrepancies (Scout Motors cost-overrun figure range; "
     "AMAROK operational-date; TD Bank Ballantyne capacity-figure conflict; SMBC move-in timing) remain "
     "unresolved and unchanged this cycle."),
    ("Week-over-week", "All 10 Ranked entries repeated at their existing score (zero score movement for a tenth "
     "consecutive cycle). Watch tier: 0 items added, 0 items removed; all 75 carried-forward items were "
     "rechecked, with a genuine update found only for the Spartanburg Co., SC AIB data-center cluster (second "
     "reading passed Dec. 7, 2026; third/final reading same day as this report, outcome pending). 0 new "
     "Excluded/Noise entries were logged this cycle; every sub-threshold item surfaced by this cycle's searches "
     "was already on file from an earlier cycle."),
]


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = BORDER


def write_table(ws, headers, rows, start_row=1):
    for j, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=j, value=h)
    style_header(ws, start_row, len(headers))
    for i, row in enumerate(rows, start_row + 1):
        for j, val in enumerate(row, 1):
            cell = ws.cell(row=i, column=j, value=val)
            cell.alignment = WRAP
            cell.border = BORDER
            cell.font = Font(size=9)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)


def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


wb = Workbook()

# 1. Weekly Summary
ws = wb.active
ws.title = "Weekly Summary"
ws["A1"] = "Carolinas Job Growth & Housing Demand Report"
ws["A1"].font = TITLE_FONT
ws["A2"] = f"Week of {REPORT_DATE}  ·  Window {WINDOW}  ·  NC + SC"
ws["A2"].font = SUB_FONT
r = 4
for k, v in SUMMARY_LINES:
    ws.cell(row=r, column=1, value=k).font = Font(bold=True, size=10)
    c = ws.cell(row=r, column=2, value=v)
    c.alignment = WRAP
    c.font = Font(size=10)
    r += 1
set_widths(ws, {"A": 26, "B": 95})

# 2. Ranked Opportunities (subset of Running Database, all weeks to date)
ws = wb.create_sheet("Ranked Opportunities")
RANKED_HEADERS = ["report_date", "rank", "score", "market_submarket", "county", "state", "company_project",
                  "job_count", "job_type", "salary_wage_stated", "salary_inferred",
                  "capital_investment", "incentives", "announcement_type", "source_date",
                  "source_url", "confidence", "urban_suburban_rural", "housing_demand_implication"]
ranked_rows = []
idx = {h: RUNNING_HEADERS.index(h) for h in RANKED_HEADERS}
for row in RUNNING:
    ranked_rows.append([row[idx[h]] for h in RANKED_HEADERS])
write_table(ws, RANKED_HEADERS, ranked_rows)
set_widths(ws, {"A": 12, "B": 6, "C": 7, "D": 20, "E": 12, "F": 6, "G": 30, "H": 12, "I": 18,
                "J": 22, "K": 26, "L": 12, "M": 28, "N": 22, "O": 13, "P": 40, "Q": 16,
                "R": 14, "S": 50})

# 3. Running Database (full schema, one row per announcement, all weeks — ACCUMULATES)
ws = wb.create_sheet("Running Database")
write_table(ws, RUNNING_HEADERS, RUNNING)
widths = {get_column_letter(i): 18 for i in range(1, len(RUNNING_HEADERS) + 1)}
widths.update({"A": 12, "B": 22, "C": 5, "D": 6, "E": 20, "H": 30, "S": 40, "W": 45, "X": 40, "Q": 26, "P": 28})
set_widths(ws, widths)

# 4. Markets to Watch (all weeks — accumulates)
ws = wb.create_sheet("Markets to Watch")
write_table(ws, WATCH_HEADERS, WATCH)
set_widths(ws, {"A": 12, "B": 24, "C": 14, "D": 6, "E": 34, "F": 16, "G": 14,
                "H": 34, "I": 44, "J": 12, "K": 40, "L": 16})

# 5. Excluded / Noise (all weeks — accumulates)
ws = wb.create_sheet("Excluded_Noise")
write_table(ws, EXCLUDED_HEADERS, EXCLUDED)
set_widths(ws, {"A": 12, "B": 32, "C": 22, "D": 6, "E": 10, "F": 12, "G": 46, "H": 44})

# 6. Source Log
ws = wb.create_sheet("Source Log")
write_table(ws, SOURCE_HEADERS, SOURCES)
set_widths(ws, {"A": 34, "B": 20, "C": 46, "D": 24, "E": 44})

# 7. Scoring Methodology
ws = wb.create_sheet("Scoring Methodology")
write_table(ws, SCORING_HEADERS, SCORING)
set_widths(ws, {"A": 36, "B": 10, "C": 60})
start = len(SCORING) + 3
ws.cell(row=start, column=1, value="Per-deal score rationale (all weeks)").font = Font(bold=True, size=11, color="1F3864")
write_table(ws, SCORE_DETAIL_HEADERS, SCORE_DETAIL, start_row=start + 1)
ws.column_dimensions["A"].width = 14
ws.column_dimensions["B"].width = 32
ws.column_dimensions["C"].width = 10
ws.column_dimensions["D"].width = 75

out = OUT_PATH
wb.save(out)
print("Saved", out)
print("Tabs:", wb.sheetnames)
print("Ranked deals (cumulative):", len(RUNNING), "| Watch (cumulative):", len(WATCH), "| Excluded (cumulative):", len(EXCLUDED))
