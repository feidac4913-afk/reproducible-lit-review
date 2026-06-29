# Reproducible Literature Review — Claude Code Skill

[![Version](https://img.shields.io/badge/version-2.0.0-blue)](SKILL.md)
[![License](https://img.shields.io/badge/license-MIT-green)](LICENSE)

A Claude Code skill for **hallucination-free, independently verifiable literature reviews**. Every paper has a traceable identifier (PMID/DOI/arXiv ID). Every search query is recorded so the user can re-run it and get the same results.

## The guarantee

> After this workflow runs, you can open PubMed / CNKI / any source database, paste the exact recorded query, and see the same papers. No paper enters the output without a traceable identifier.

## Quick start

1. Clone this repo into `~/.claude/skills/` (global) or `<project>/.claude/skills/` (per-project)
2. Restate the Claude Code session or open a new one
3. Type `/reproducible-lit-review` or say "帮我做一个可复现的文献调研"

## What it does

| Step | Action |
|:----:|--------|
| 1 | Load `nature-academic-search` tool inventory |
| 2 | Decompose research question into N parallel sub-topics |
| 3 | Build reproducible queries (PubMed / CNKI / CrossRef / arXiv) |
| 4 | Execute ALL searches in parallel (anti-omission) |
| 5 | Extract PMID/DOI/arXiv ID for every paper (anti-hallucination) |
| 6 | Generate structured Excel: Overview + Per-topic + Reproduction Guide |
| 7 | Report with gaps and traceability confirmation |

## Domain-adaptive source routing

| Domain | Primary | Secondary | Non-English |
|--------|---------|-----------|-------------|
| Biomedical | PubMed | Semantic Scholar | CNKI (if China-relevant) |
| TCM / Ethnopharmacology | PubMed + CNKI | 万方 + 维普 | — |
| Chemistry / Molecular | PubMed + CrossRef | Semantic Scholar | — |
| CS / Engineering / Physics | arXiv + CrossRef | Semantic Scholar | — |
| Cross-disciplinary | CrossRef | Semantic Scholar | Regional DBs |

## Quality constraints (never violated)

- **Anti-hallucination**: No identifier → no entry. Never invent papers.
- **Anti-omission**: All sub-topics searched in parallel. English + non-English simultaneously.
- **Reproducibility**: Every query recorded verbatim. User can independently replicate.

## File structure

```
reproducible-lit-review/
├── SKILL.md                              # Skill definition (methodology)
├── README.md                             # This file
├── assets/
│   └── generate_excel_template.py        # Excel output generator
└── .gitignore
```

## Dependencies

- **Claude Code** with `nature-skills@nature-skills` plugin enabled
- **Python 3** with `openpyxl` (for Excel generation)

## Example output

See: `D:\literature-review-toolkit\output\ML_多糖促吸收\六味地黄汤专项\`

A real-world run searching polysaccharide studies across 6 TCM herbs produced 9 Excel sheets with PMIDs/DOIs and exact CNKI/Pubmed search strings.

## License

MIT
