"""PubMed search and article fetching using NCBI E-utilities."""

import time
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Optional
import urllib.request
import urllib.parse
import urllib.error
import json


ENTREZ_BASE = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils"


@dataclass
class PubMedArticle:
    pmid: str
    title: str
    authors: list[str]
    journal: str
    year: str
    abstract: str
    doi: Optional[str] = None
    pub_types: list[str] = field(default_factory=list)
    mesh_terms: list[str] = field(default_factory=list)

    @property
    def citation(self) -> str:
        author_str = ", ".join(self.authors[:3])
        if len(self.authors) > 3:
            author_str += " et al."
        return f"{author_str}. {self.title}. {self.journal}. {self.year}."

    @property
    def pubmed_url(self) -> str:
        return f"https://pubmed.ncbi.nlm.nih.gov/{self.pmid}/"


def search_pubmed(keyword: str, max_results: int = 10, sort: str = "relevance") -> list[str]:
    """Search PubMed and return list of PMIDs."""
    params = {
        "db": "pubmed",
        "term": keyword,
        "retmax": str(max_results),
        "sort": sort,
        "retmode": "json",
        "usehistory": "y",
    }
    url = f"{ENTREZ_BASE}/esearch.fcgi?{urllib.parse.urlencode(params)}"
    try:
        with urllib.request.urlopen(url, timeout=15) as resp:
            data = json.loads(resp.read().decode())
        return data.get("esearchresult", {}).get("idlist", [])
    except Exception as e:
        raise RuntimeError(f"PubMed search failed: {e}")


def fetch_articles(pmids: list[str]) -> list[PubMedArticle]:
    """Fetch full article details for given PMIDs."""
    if not pmids:
        return []

    params = {
        "db": "pubmed",
        "id": ",".join(pmids),
        "retmode": "xml",
        "rettype": "abstract",
    }
    url = f"{ENTREZ_BASE}/efetch.fcgi?{urllib.parse.urlencode(params)}"
    try:
        with urllib.request.urlopen(url, timeout=30) as resp:
            xml_data = resp.read().decode("utf-8", errors="replace")
    except Exception as e:
        raise RuntimeError(f"PubMed fetch failed: {e}")

    return _parse_pubmed_xml(xml_data)


def _parse_pubmed_xml(xml_data: str) -> list[PubMedArticle]:
    """Parse PubMed XML response into PubMedArticle objects."""
    try:
        root = ET.fromstring(xml_data)
    except ET.ParseError as e:
        raise RuntimeError(f"XML parse error: {e}")

    articles = []
    for article_elem in root.findall(".//PubmedArticle"):
        try:
            article = _parse_single_article(article_elem)
            if article:
                articles.append(article)
        except Exception:
            continue

    return articles


def _parse_single_article(elem: ET.Element) -> Optional[PubMedArticle]:
    """Parse a single PubmedArticle XML element."""
    # PMID
    pmid_elem = elem.find(".//PMID")
    pmid = pmid_elem.text.strip() if pmid_elem is not None else ""

    # Title
    title_elem = elem.find(".//ArticleTitle")
    title = _get_text(title_elem) if title_elem is not None else "No title"

    # Authors
    authors = []
    for author in elem.findall(".//Author"):
        last = author.findtext("LastName", "")
        first = author.findtext("ForeName", "")
        collective = author.findtext("CollectiveName", "")
        if collective:
            authors.append(collective)
        elif last:
            authors.append(f"{last} {first}".strip())

    # Journal
    journal_elem = elem.find(".//Journal/Title")
    journal = journal_elem.text.strip() if journal_elem is not None else ""
    if not journal:
        journal_abbr = elem.findtext(".//Journal/ISOAbbreviation", "")
        journal = journal_abbr

    # Year
    year = ""
    pub_date = elem.find(".//PubDate")
    if pub_date is not None:
        year = (
            pub_date.findtext("Year")
            or pub_date.findtext("MedlineDate", "")[:4]
        )

    # Abstract
    abstract_parts = []
    for abstract_text in elem.findall(".//AbstractText"):
        label = abstract_text.get("Label", "")
        text = _get_text(abstract_text)
        if label:
            abstract_parts.append(f"{label}: {text}")
        elif text:
            abstract_parts.append(text)
    abstract = "\n".join(abstract_parts)

    # DOI
    doi = None
    for article_id in elem.findall(".//ArticleId"):
        if article_id.get("IdType") == "doi":
            doi = article_id.text.strip() if article_id.text else None

    # Publication types
    pub_types = [
        pt.text.strip()
        for pt in elem.findall(".//PublicationType")
        if pt.text
    ]

    # MeSH terms
    mesh_terms = [
        mh.findtext("DescriptorName", "").strip()
        for mh in elem.findall(".//MeshHeading")
        if mh.findtext("DescriptorName", "").strip()
    ]

    if not pmid:
        return None

    return PubMedArticle(
        pmid=pmid,
        title=title,
        authors=authors,
        journal=journal,
        year=year,
        abstract=abstract,
        doi=doi,
        pub_types=pub_types,
        mesh_terms=mesh_terms,
    )


def _get_text(elem: ET.Element) -> str:
    """Recursively get all text including sub-elements (handles italics/sup tags)."""
    if elem is None:
        return ""
    text = elem.text or ""
    for child in elem:
        text += _get_text(child)
        if child.tail:
            text += child.tail
    return text.strip()
