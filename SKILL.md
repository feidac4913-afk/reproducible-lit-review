---
name: reproducible-lit-review
description: >-
  Hallucination-free reproducible literature review methodology.
  Decompose → parallel dual-source search → PMID/DOI traceability →
  structured Excel with embedded search strategies so the user can
  independently re-run every query and verify every paper.
  Use on: 文献检索 / 文献调研 / literature review / "帮我查文献" /
  "像上次那样检索" / any multi-topic academic search where the
  user needs to verify results.
version: 2.0.0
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
> same papers you cited. No paper enters the output without a
> traceable identifier.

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

### Step 3: Construct reproducible queries

For every sub-topic, prepare at minimum one English query. Add a
non-English query when the domain warrants it.

**PubMed (biomedical)**
```
"[MeSH term]" OR "[keyword]"[tiab] AND "[core concept]"[tiab]
```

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

**Broad fallback (when precise query yields <5 hits)**
```
"[keyword1]" [keyword2]  (drop field qualifiers, use simpler terms)
```

Record every query string verbatim before executing it. It will go
into the Excel output.

### Step 4: Execute ALL searches in parallel

This is non-negotiable. Parallelism prevents both omission and
confirmation bias (searching one topic at a time lets you
unconsciously narrow scope).

- **All sub-topics fire simultaneously**
- **English + non-English searches for the same topic fire together**
- Use `search_papers` (MCP T1) if available; `WebSearch` (T2) otherwise;
  `academic_search.py` (OpenAlex T3) if both fail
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
`Sub-topic | Key Name | Research Maturity | Volume Estimate | Core Directions | Notable Gaps`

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
- **ALWAYS** include the exact query string + database name for every
  search you ran
- **ALWAYS** write the reproduction steps so that someone who was not
  in the room can follow them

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
search_papers (MCP T1)
  → available: use it, get structured results with DOIs
  → unavailable: WebSearch (T2)
      → returns results: manually extract PMIDs/DOIs, organize
      → returns nothing or garbage: academic_search.py / OpenAlex (T3)
          → still nothing: tell user. Suggest:
              1. Broader/different keywords
              2. Alternative databases
              3. Expert librarian consultation
```

Report each tool failure at the source level — never silently skip a
source.

---

## Before you begin — checklist

- [ ] Nature-academic-search core loaded?
- [ ] Research question decomposed into N sub-topics?
- [ ] Each sub-topic has: English keywords + domain type?
- [ ] Non-English DB needed? (If yes, keywords ready?)
- [ ] Queries constructed and recorded?
- [ ] All searches can be launched in parallel?
- [ ] Output directory exists?

If all checked → launch Step 4 (parallel search). Do not proceed
serially.

---

## Reference

- Skill file: `D:\OP-Research\.claude\skills\reproducible-lit-review\SKILL.md`
- Excel template: `D:\OP-Research\.claude\skills\reproducible-lit-review\assets\generate_excel_template.py`
- Example output: `D:\literature-review-toolkit\output\ML_多糖促吸收\六味地黄汤专项\六味地黄汤六味药材多糖文献调研.xlsx`
