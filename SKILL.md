---
name: reproducible-lit-review
description: >-
  Hallucination-free reproducible literature review methodology.
  Decompose → parallel dual-source search → PMID/DOI traceability →
  structured Excel with embedded search strategies so the user can
  independently re-run every query and verify every paper.
  Uses NCBI E-utilities API for PubMed (exact hit counts, NEVER estimates).
  Use on: 文献检索 / 文献调研 / literature review / "帮我查文献" /
  "像上次那样检索" / any multi-topic academic search where the
  user needs to verify results.
version: 2.1.0
author: OP-Research project
---

# Reproducible Literature Review — Methodology

## What this skill is

A **methodology template** for executing a literature review where every
result is traceable and every search is independently reproducible by the
user. The topic, domain, sub-topics, and output details are all
replaceable — the method is the constant.

It wraps `nature-academic-search` for source routing and tool selection,
then adds hard constraints that prevent hallucination and omission.

## The core guarantee

> After you run this workflow, the user can open PubMed / CNKI / the
> relevant database, paste the exact query you recorded, and see the
> **exact same hit count and paper list** you reported. No paper enters
> the output without a traceable identifier. Every PubMed hit count is
> an exact integer from the NCBI E-utilities API — never an estimate.

## Prerequisites

- **NCBI API key** (required for PubMed searches). Free registration at
  https://www.ncbi.nlm.nih.gov/account/ → API Key Management.
  Without a key: 3 requests/sec. With a key: 10 requests/sec.
- **Python 3** with stdlib only (urllib + xml.etree) for NCBI API calls.
  No pip dependencies required for PubMed exact search.

## When to trigger

- User asks for a literature search/review on **multiple sub-topics**
  (N herbs, N drugs, N diseases, N methods, N genes...)
- User says "可复现" / "我要能验证" / "别给我编文献"
- User references a prior reproducible review: "像上次那样检索"
- Any task where the user will act on the results (writing a paper,
  designing an experiment, submitting a grant) — stakes are high
  enough that hallucination is unacceptable

## The method (7 steps)

### Step 1: Load nature-academic-search core

Read from the plugin cache:
- `static/core/tools.md` — which search tools exist
- `static/core/routing-and-ops.md` — T1→T2→T3 fallback chain

If the plugin is absent, fall back to WebSearch → OpenAlex
(`scripts/academic_search.py`).

### Step 2: Decompose into sub-topics

The user's question is almost always multi-part. Break it down
explicitly:

| User asks | Decompose into |
|-----------|---------------|
| "六味地黄汤六味药的多糖研究" | 6 sub-topics (one per herb) |
| "A药 B药 C药对糖尿病的疗效" | 3 sub-topics (one per drug) |
| "PBPK建模软件的优缺点比较" | N sub-topics (one per software) |
| "某通路中5个关键基因的SNP研究" | 5 sub-topics (one per gene) |

For each sub-topic, determine:
- **English keywords** for international databases
- **Non-English keywords** (Chinese / Japanese / etc.) **if the domain
  has significant non-English literature** (TCM, regional public health,
  local clinical studies, etc.)
- **Domain type** → which T1 source to use (see Source Routing below)

### Step 3: Construct and execute reproducible queries

For every sub-topic, prepare at minimum one English query. Add a
non-English query when the domain warrants it.

**PubMed (biomedical) — NCBI E-utilities API ONLY**

PubMed queries MUST be executed via the NCBI E-utilities API, NOT
via WebSearch / Google / general web scraping. This guarantees:
- Exact hit count (integer from `<Count>` in XML response)
- Exact PMID list (from `<Id>` elements)
- The user can re-run the same API call and get the same results.

Query format: standard PubMed syntax with `[tiab]` field qualifiers.
```
(("keyword1"[tiab] OR "keyword2"[tiab]) AND "concept"[tiab])
```

API call pattern (Python stdlib, no extra deps):
```python
import urllib.request, urllib.parse, xml.etree.ElementTree as ET
API_KEY = "user_key_here"
query = '((Astragalus[tiab]) AND polysaccharide[tiab] AND absorption[tiab])'
params = urllib.parse.urlencode({"db":"pubmed","term":query,"retmax":"30","api_key":API_KEY})
url = f"https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi?{params}"
data = urllib.request.urlopen(url, timeout=30).read().decode("utf-8")
root = ET.fromstring(data)
count = int(root.findtext(".//Count","0"))  # EXACT integer
pmids = [e.text for e in root.findall(".//Id")]

# Fetch details:
params2 = urllib.parse.urlencode({"db":"pubmed","id":",".join(pmids),"retmode":"xml","api_key":API_KEY})
url2 = f"https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi?{params2}"
xml_data = urllib.request.urlopen(url2, timeout=60).read().decode("utf-8")
```

Record BOTH the human-readable PubMed query string AND the exact
URL-encoded API call in the Excel output.

Rate limit: 0.35s between calls with API key (~3/sec safe margin).

**CrossRef (cross-disciplinary)**
```
"[keyword]" AND "[concept]"  (no field qualifiers needed)
```

**arXiv (CS / physics / math)**
```
"[keyword]" AND "[concept]"
```

**CNKI (Chinese literature — TCM, regional studies)**
```
SU = '关键词1' * '关键词2'
```
CNKI may require manual CAPTCHA. If browser automation is blocked,
record the exact CNKI professional search query and ask the user to
run it manually, reporting back the exact hit count.

**Broad fallback (when precise query yields <5 hits)**
```
"[keyword1]" [keyword2]  (drop field qualifiers, use simpler terms)
```
If even the broadened query returns <5 hits, report it honestly as a
research gap — do NOT pad with unrelated papers.

Record every query string verbatim AND every exact hit count before
proceeding. Both go into the Excel output.

### Step 4: Execute ALL searches in parallel

This is non-negotiable. Parallelism prevents both omission and
confirmation bias (searching one topic at a time lets you
unconsciously narrow scope).

- **All sub-topics fire simultaneously**
- **English + non-English searches for the same topic fire together**
- **PubMed**: Use NCBI E-utilities API (`esearch` → `efetch`), NEVER WebSearch
- **CNKI**: Use dedicated CNKI skill or record exact query for manual run
- **CrossRef/arXiv/Semantic Scholar**: Use respective APIs
- Report per-source failures honestly and continue with remaining tools

### Step 5: Extract traceable identifiers

For each paper found, capture at minimum one of:

| Identifier | Best for | Example |
|-----------|----------|---------|
| **PMID** | Biomedical papers | `PMID: 38278384` |
| **DOI** | All disciplines | `10.1016/j.ijbiomac.2024.129555` |
| **arXiv ID** | Preprints | `arXiv:2301.12345` |
| **Exact search query** | Last resort (grey literature, reports) | The query that returns it as top-3 result |

**Hard rule**: if a paper has NONE of the above, it is NOT included.
This is the single mechanism that prevents hallucination. No
identifier → no entry.

### Step 6: Produce the output

Three deliverables, all in one Excel file:

**Sheet A: Overview**
Comparison table across all sub-topics. Columns:
`Sub-topic | Key Name | Research Maturity | Exact Hit Count (PubMed API) | Core Directions | Notable Gaps`

**Sheet B: Per-topic detail** (one sheet per sub-topic)
Two sections per sheet:
1. **Search Strategies** — a table of `[Database, Exact Query String, Expected Hit Count]`
2. **Paper List** — a table of `[#, Title, Authors, Journal, Year, PMID/DOI, Key Finding (1-2 sentences)]`

**Sheet C: Reproduction Guide**
- All search queries aggregated in one table
- Step-by-step instructions for the user to replicate each search
- Database comparison table (coverage, strengths, limitations)
- Search date prominently displayed

### Step 7: Save and report

Save to: `D:\literature-review-toolkit\output\<project>\<topic>\`
Naming: `[Topic]_LiteratureReview_[YYYY-MM-DD].xlsx`

Report to user:
- Total papers found across all sub-topics
- Which sub-topics had sparse results (and what was done about it)
- Path to the Excel file
- One-sentence confirmation that all queries are recorded and reproducible

---

## Quality constraints (HARD — never violate)

### Anti-hallucination
- **NEVER** invent a title, author, journal, or identifier
- **NEVER** write "studies have shown..." without a specific citation
- **NEVER** include a paper you did not retrieve from an actual search
- **ALWAYS** exclude papers that lack a traceable identifier
- **ALWAYS** distinguish between "I found this paper" and "this paper
  likely exists but I could not retrieve it"

### Anti-omission
- **NEVER** search sub-topics sequentially
- **NEVER** search only English databases when the domain has significant
  non-English literature (TCM, regional clinical studies, etc.)
- **NEVER** accept <5 results without broadening and retrying
- **ALWAYS** fire all searches in parallel
- **ALWAYS** report "0 results found for [sub-topic]" honestly — gaps
  are research findings too

### Reproducibility
- **NEVER** use a query you did not record
- **NEVER** omit the search date
- **NEVER** use WebSearch / Google / general web engines for PubMed
  queries — use NCBI E-utilities API ONLY. WebSearch returns fuzzy,
  non-reproducible results that cannot be verified by the user.
- **NEVER** report approximate hit counts ("~80篇", "约50篇", "~30篇").
  Every PubMed hit count MUST be an exact integer from the API
  `<Count>` element. If the count is uncertain, say so explicitly
  and explain why.
- **ALWAYS** include the exact query string + database name + **exact
  hit count** for every search you ran
- **ALWAYS** write the reproduction steps so that someone who was not
  in the room can follow them
- **ALWAYS** record both the human-readable query AND the URL-encoded
  API call for PubMed searches

---

## Source routing

| Domain | T1 (Primary) | T2 (Secondary) | Non-English DB |
|--------|-------------|-----------------|----------------|
| Biomedical / Pharmacology | PubMed | Semantic Scholar | CNKI / 万方 (if China-relevant) |
| TCM / Ethnopharmacology | PubMed + CNKI | 万方 + 维普 | — (covered by T1) |
| Chemistry / Molecular | PubMed + CrossRef | Semantic Scholar | — |
| CS / Engineering / Physics | arXiv + CrossRef | Semantic Scholar | — |
| Clinical / Public Health | PubMed | Cochrane / Embase | Regional DBs as needed |
| Cross-disciplinary | CrossRef | Semantic Scholar | As needed per region |

**Non-English DB decision rule**: If >20% of the relevant literature is
likely published in a non-English language, add that language's database
to the T1 set. Examples: TCM → CNKI; Japanese Kampo → J-STAGE;
Latin American public health → LILACS.

---

## Fallback chain

```
PubMed: NCBI E-utilities API (T1 — REQUIRED, no fallback permitted)
  → API call succeeds: get exact <Count> + <Id> list + efetch details
  → API call fails (network/rate-limit): retry once with backoff
      → still fails: report to user, explain the error, suggest:
          1. Check network / VPN / proxy settings
          2. Verify API key validity
          3. Try manual search at pubmed.ncbi.nlm.nih.gov with the
             recorded query string (URL-decoded from the API call)

CNKI: dedicated cnki-search skill (T1)
  → CAPTCHA blocks automation: record exact CNKI professional search
    query, ask user to run manually and report hit count
  → still blocked: use WebSearch CNKI as rough supplement, clearly
    labeled as "unverified count — user must verify"

CrossRef / arXiv / Semantic Scholar: respective APIs (T1)
  → API unavailable: academic_search.py / OpenAlex (T2)
      → still nothing: tell user and suggest alternatives
```

**CRITICAL**: WebSearch / general web engines are NOT acceptable
substitutes for PubMed searches. They return non-reproducible,
non-verifiable results. The user cannot paste a WebSearch query into
PubMed and see the same papers.

Report each tool failure at the source level — never silently skip a
source.

---

## Before you begin — checklist

- [ ] Nature-academic-search core loaded?
- [ ] Research question decomposed into N sub-topics?
- [ ] Each sub-topic has: English keywords + domain type?
- [ ] Non-English DB needed? (If yes, keywords ready?)
- [ ] NCBI API key configured? (REQUIRED for PubMed)
- [ ] Queries constructed and recorded (BOTH human-readable + URL-encoded)?
- [ ] All searches can be launched in parallel?
- [ ] Output directory exists?

If all checked → launch Step 4 (parallel search via NCBI API + CNKI).
Do NOT proceed serially. Do NOT use WebSearch for PubMed.

---

## Reference

- Skill file: `D:\OP-Research\.claude\skills\reproducible-lit-review\SKILL.md`
- Excel template: `D:\OP-Research\.claude\skills\reproducible-lit-review\assets\generate_excel_template.py`
- PubMed exact search script: `D:\OP-Research\.claude\skills\reproducible-lit-review\assets\pubmed_exact_search.py` (stdlib only)
- Example output (v2 precise): `D:\literature-review-toolkit\output\植物多糖促吸收调研\植物多糖促吸收_文献调研_2026-07-13.xlsx`
- Legacy example: `D:\literature-review-toolkit\output\ML_多糖促吸收\六味地黄汤专项\六味地黄汤六味药材多糖文献调研.xlsx`

## Changelog

- **v2.1.0** (2026-07-13): PubMed searches MUST use NCBI E-utilities API.
  WebSearch banned for PubMed. Exact hit counts required (no ~estimates).
  Added NCBI API key prerequisite. Updated fallback chain.
- **v2.0.0**: Initial structured release with 7-step SOP.
