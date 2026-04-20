"""OpenAI-based summarizer for PubMed articles — enhanced v2."""

import json
from dataclasses import dataclass, field
from typing import Optional
from pubmed_search import PubMedArticle


@dataclass
class ArticleSummary:
    pmid: str
    title: str
    authors_citation: str
    # NEW: Executive Summary
    executive_summary: dict        # headline, key_differentiator, clinical_meaning
    # Study Snapshot — expanded
    study_snapshot: dict           # design, primary_endpoint, secondary_endpoints[],
                                   # population, inclusion_criteria, exclusion_criteria,
                                   # study_duration, comparator
    # Key Results — endpoint-aligned
    key_results: dict              # primary_endpoint_result, secondary_endpoint_results[],
                                   # ae, subgroup
    # NEW: Clinical Relevance (concise "In X, A vs B → advantage")
    clinical_relevance: str
    patient_segment: str
    evidence_weight: str
    korea_relevance: str
    msl_talking_points: list[str]  # exactly 3 sentences
    # NEW: Anticipated Q&A
    anticipated_qa: list[dict]     # [{question, answer}, …] x5
    raw_json: dict = None


SYSTEM_PROMPT = """You are a Medical Science Liaison (MSL) expert specializing in oncology clinical evidence analysis.
You analyze PubMed medical literature and produce structured summaries for MSL field use.
Always respond with valid JSON only. No markdown, no explanation outside JSON."""


SUMMARY_PROMPT_TEMPLATE = """Analyze this medical research article and provide a comprehensive structured summary for MSL use.

Article Information:
- Title: {title}
- Authors: {authors}
- Journal: {journal}
- Year: {year}
- PMID: {pmid}
- Publication Types: {pub_types}
- MeSH Terms: {mesh_terms}

Abstract:
{abstract}

Provide your analysis as JSON with EXACTLY this structure (no extra fields):
{{
  "executive_summary": {{
    "headline": "Single sentence capturing the most important finding with key numbers (e.g., 'Drug X reduced risk of progression by 38% vs placebo in 2L NSCLC [HR 0.62, p<0.001]')",
    "key_differentiator": "What specifically differentiates this treatment/finding from existing options or previous data. 1 sentence.",
    "clinical_meaning": "Why this result matters for daily clinical practice. 1 sentence."
  }},
  "study_snapshot": {{
    "design": "Study design type (e.g., Phase III RCT, multi-center open-label, prospective cohort). Include trial name if available.",
    "primary_endpoint": "Exact primary endpoint as defined in the study (e.g., 'Investigator-assessed PFS per RECIST 1.1')",
    "secondary_endpoints": [
      "Secondary endpoint 1 (most clinically important)",
      "Secondary endpoint 2",
      "Secondary endpoint 3"
    ],
    "population": "Overall patient population with total N (e.g., 'N=557 patients with EGFR-mutated [Ex19del/L858R] advanced NSCLC')",
    "inclusion_criteria": "Key inclusion criteria: disease stage, biomarker status, prior treatment lines, ECOG PS, age. Bullet format: use ' / ' as separator.",
    "exclusion_criteria": "Key exclusion criteria: prior treatments excluded, contraindications, organ function thresholds. Bullet format: use ' / ' as separator.",
    "study_duration": "Study period (enrollment dates if available) and median follow-up duration",
    "comparator": "All treatment arms with doses and schedules (e.g., 'Arm A: osimertinib 80mg QD + pemetrexed/carboplatin Q3W x4 cycles; Arm B: osimertinib 80mg QD')"
  }},
  "key_results": {{
    "primary_endpoint_result": "Primary endpoint result with exact numbers: observed value, HR or OR, 95% CI, p-value, and statistical significance conclusion",
    "secondary_endpoint_results": [
      "Secondary endpoint 1 result with specific numbers",
      "Secondary endpoint 2 result with specific numbers",
      "Secondary endpoint 3 result with specific numbers"
    ],
    "ae": "Safety summary: Grade ≥3 AE rate (treatment vs control), most common Grade ≥3 AEs with %, discontinuation rate, treatment-related deaths if any",
    "subgroup": "Most clinically relevant subgroup findings (e.g., by biomarker, brain mets, age). Write 'Not reported' if absent."
  }},
  "clinical_relevance": "Concise statement following this EXACT format: 'In [specific patient population with key characteristics], [treatment A] demonstrated [specific quantified advantage] compared to [treatment B], [supporting the use of / positioning it as] [clinical role/positioning].' Maximum 2 sentences.",
  "patient_segment": "Which specific patient subgroups benefit most? Include: biomarker/molecular status, disease stage, prior treatment lines, performance status, and any predictive factors. 2-3 sentences.",
  "evidence_weight": "Assessment of whether this is practice-changing evidence. Include: evidence level, statistical significance, clinical meaningfulness of effect size, any guideline or regulatory implications already known. 2-3 sentences.",
  "korea_relevance": "Korean healthcare context: current reimbursement status of this treatment in Korea (급여 여부), potential for reimbursement expansion, comparison to currently reimbursed alternatives, practical applicability in Korean oncology practice. 2-3 sentences.",
  "msl_talking_points": [
    "Talking point 1 — Efficacy: Key efficacy message with specific numbers compelling to oncologists",
    "Talking point 2 — Safety/Tolerability: Safety profile message with context vs comparator",
    "Talking point 3 — Patient selection: Optimal patient type or positioning message for clinical use"
  ],
  "anticipated_qa": [
    {{
      "question": "Anticipated question 1 from oncologist (most likely skeptical or clarifying question about the data)",
      "answer": "Suggested MSL answer: evidence-based, balanced, specific numbers included"
    }},
    {{
      "question": "Anticipated question 2 about safety or tolerability",
      "answer": "Suggested MSL answer"
    }},
    {{
      "question": "Anticipated question 3 about patient selection or biomarker",
      "answer": "Suggested MSL answer"
    }},
    {{
      "question": "Anticipated question 4 about comparison to standard of care or competitors",
      "answer": "Suggested MSL answer"
    }},
    {{
      "question": "Anticipated question 5 about applicability in Korean practice or reimbursement",
      "answer": "Suggested MSL answer"
    }}
  ]
}}

Rules:
- All efficacy numbers must be specific: median values, HR, 95% CI, p-value
- If data is not available in abstract, write "Data not available in abstract"
- MSL talking points must be ready-to-use, natural, professional sentences
- clinical_relevance must follow the exact format: "In [patient], [A] vs [B] → [advantage]"
- anticipated_qa answers must be 2-4 sentences, balanced, evidence-based
- Korea relevance should reference specific Korean reimbursement/insurance (급여) context
- Write entirely in English"""


def summarize_article(
    article: PubMedArticle,
    openai_client,
    model: str = "gpt-4o",
) -> ArticleSummary:
    """Generate a structured summary for a PubMed article using OpenAI."""

    prompt = SUMMARY_PROMPT_TEMPLATE.format(
        title=article.title,
        authors=", ".join(article.authors[:5]) + (" et al." if len(article.authors) > 5 else ""),
        journal=article.journal,
        year=article.year,
        pmid=article.pmid,
        pub_types=", ".join(article.pub_types[:5]) if article.pub_types else "Not specified",
        mesh_terms=", ".join(article.mesh_terms[:10]) if article.mesh_terms else "Not available",
        abstract=article.abstract if article.abstract else "Abstract not available",
    )

    response = openai_client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": prompt},
        ],
        temperature=0.3,
        response_format={"type": "json_object"},
    )

    raw_text = response.choices[0].message.content
    data = json.loads(raw_text)

    return ArticleSummary(
        pmid=article.pmid,
        title=article.title,
        authors_citation=article.citation,
        executive_summary=data.get("executive_summary", {}),
        study_snapshot=data.get("study_snapshot", {}),
        key_results=data.get("key_results", {}),
        clinical_relevance=data.get("clinical_relevance", ""),
        patient_segment=data.get("patient_segment", ""),
        evidence_weight=data.get("evidence_weight", ""),
        korea_relevance=data.get("korea_relevance", ""),
        msl_talking_points=data.get("msl_talking_points", ["", "", ""]),
        anticipated_qa=data.get("anticipated_qa", []),
        raw_json=data,
    )
