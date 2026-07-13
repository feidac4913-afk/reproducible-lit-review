#!/usr/bin/env python3
"""
PubMed exact search — NCBI E-utilities API (stdlib only, no pip deps).

Usage:
  python pubmed_exact_search.py "((Astragalus[tiab]) AND polysaccharide[tiab])" --api-key YOUR_KEY
  python pubmed_exact_search.py --queries-file queries.json --api-key YOUR_KEY

Output:
  JSON with {count (exact integer), pmids (list), articles (title/author/journal/year/doi)}
"""
import urllib.request, urllib.parse, xml.etree.ElementTree as ET, json, sys, time

BASE_SEARCH = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi"
BASE_FETCH = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi"

def search(query, api_key, retmax=30):
    """Return (exact_count: int, pmids: list)"""
    params = urllib.parse.urlencode({
        "db": "pubmed", "term": query, "retmax": str(retmax),
        "api_key": api_key, "usehistory": "n", "sort": "relevance"
    })
    data = urllib.request.urlopen(f"{BASE_SEARCH}?{params}", timeout=30).read().decode("utf-8")
    root = ET.fromstring(data)
    count = int(root.findtext(".//Count", "0"))
    pmids = [e.text for e in root.findall(".//Id")]
    return count, pmids

def fetch(pmids, api_key):
    """Return XML with full article metadata"""
    ids = ",".join(pmids[:50])
    params = urllib.parse.urlencode({"db": "pubmed", "id": ids, "retmode": "xml", "api_key": api_key})
    data = urllib.request.urlopen(f"{BASE_FETCH}?{params}", timeout=60).read().decode("utf-8")
    return data

def parse(xml_data, max_articles=25):
    """Parse efetch XML -> list of article dicts"""
    root = ET.fromstring(xml_data)
    articles = []
    for art in root.findall(".//PubmedArticle"):
        try:
            pmid = art.findtext(".//PMID", "")
            title = art.findtext(".//ArticleTitle", "")
            authors = [f"{a.findtext('LastName','')} {a.findtext('ForeName','')}".strip()
                       for a in art.findall(".//Author") if a.findtext("LastName","")]
            author_str = ", ".join(authors[:5])
            if len(authors) > 5: author_str += " et al."
            journal = art.findtext(".//Journal/Title", "") or art.findtext(".//Journal/ISOAbbreviation", "")
            year = art.findtext(".//PubDate/Year", "")
            if not year:
                md = art.findtext(".//PubDate/MedlineDate", "")
                year = md[:4] if md else ""
            doi = ""
            for eid in art.findall(".//ELocationID"):
                if eid.get("EIdType") == "doi": doi = eid.text
            articles.append({"pmid": pmid, "title": title, "authors": author_str,
                             "journal": journal, "year": year, "doi": doi})
            if len(articles) >= max_articles: break
        except Exception: pass
    return articles

if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("query", nargs="?", help="Pubmed query string")
    ap.add_argument("--api-key", required=True, help="NCBI API key")
    ap.add_argument("--queries-file", help="JSON file with {label: query} dict")
    ap.add_argument("--retmax", type=int, default=30)
    ap.add_argument("--output", default="pubmed_results.json")
    args = ap.parse_args()

    if args.queries_file:
        with open(args.queries_file, "r", encoding="utf-8") as f:
            queries = json.load(f)
    elif args.query:
        queries = {"query": args.query}
    else:
        ap.error("Provide query string or --queries-file")

    results = {}
    for label, query in queries.items():
        try:
            count, pmids = search(query, args.api_key, args.retmax)
            articles = fetch(pmids, args.api_key) if pmids else []
            if articles:
                articles = parse(articles, max_articles=args.retmax)
            results[label] = {"query": query, "count": count, "pmids": pmids, "articles": articles}
            print(f"{label}: {count} hits, {len(articles)} fetched")
            time.sleep(0.35)
        except Exception as e:
            results[label] = {"query": query, "count": 0, "pmids": [], "articles": [], "error": str(e)}
            print(f"{label}: ERROR - {e}")

    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    print(f"Saved to {args.output}")
