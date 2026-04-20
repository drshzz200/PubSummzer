"""
PubMed MSL Literature Summarizer — v2
Streamlit web application for searching PubMed and generating MSL-ready summaries.
"""

import os
import sys
import re
import streamlit as st
from openai import OpenAI

APP_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(APP_DIR)
sys.path.insert(0, APP_DIR)

from pubmed_search import search_pubmed, fetch_articles, PubMedArticle
from summarizer import summarize_article, ArticleSummary
from word_generator import generate_word_document
from ppt_generator import generate_ppt

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="PubMed MSL Summarizer",
    page_icon="🔬",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Custom CSS ───────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #08312A 0%, #007A73 100%);
        color: white; padding: 2rem 2.5rem;
        border-radius: 12px; margin-bottom: 1.5rem;
    }
    .main-header h1 { color: white; margin: 0; font-size: 1.8rem; }
    .main-header p  { color: rgba(255,255,255,0.8); margin: 0.4rem 0 0; }

    /* Executive summary highlight box */
    .exec-box {
        background: linear-gradient(135deg, #e8f5f4 0%, #f0faf9 100%);
        border: 2px solid #007A73;
        border-radius: 10px; padding: 1.2rem 1.4rem; margin: 0.6rem 0;
    }
    .exec-box .headline {
        color: #08312A; font-size: 1.05rem; font-weight: 700; margin-bottom: 0.6rem;
        line-height: 1.4;
    }
    .exec-box .diff-label { color: #007A73; font-size: 0.78rem; font-weight: 700;
        text-transform: uppercase; letter-spacing: 0.05em; margin-top: 0.5rem; }
    .exec-box .diff-text  { color: #1a1a1a; font-size: 0.92rem; margin-top: 0.15rem; }

    /* Section cards */
    .section-card {
        background: white; border-left: 4px solid #007A73;
        padding: 0.9rem 1.1rem; border-radius: 0 8px 8px 0;
        margin: 0.5rem 0; box-shadow: 0 1px 4px rgba(0,0,0,0.05);
    }
    .section-card h4 {
        color: #08312A; margin: 0 0 0.4rem;
        font-size: 0.8rem; text-transform: uppercase; letter-spacing: 0.05em;
    }
    .korea-card {
        background: linear-gradient(135deg, #fff7f4 0%, #fff 100%);
        border-left: 4px solid #E85B2A;
        padding: 0.9rem 1.1rem; border-radius: 0 8px 8px 0; margin: 0.5rem 0;
    }
    .talking-point {
        background: #08312A; color: white;
        padding: 0.75rem 1rem; border-radius: 8px;
        margin: 0.35rem 0; font-style: italic; line-height: 1.55;
    }
    .talking-point span {
        display: block; font-size: 0.72rem; font-style: normal;
        color: #88c4be; margin-bottom: 0.3rem; font-weight: 600;
        text-transform: uppercase;
    }
    .qa-block {
        background: #f8f9fa; border-radius: 8px;
        padding: 0.8rem 1rem; margin: 0.4rem 0;
        border-left: 3px solid #007A73;
    }
    .qa-block .q-text { color: #08312A; font-weight: 700; font-size: 0.95rem; }
    .qa-block .a-text { color: #1a1a1a; font-size: 0.92rem; margin-top: 0.35rem;
        line-height: 1.5; padding-left: 0.5rem; border-left: 2px solid #007A73; }
    .relevance-box {
        background: #f5fff9; border: 1px solid #007A73;
        border-radius: 8px; padding: 1rem 1.2rem; margin: 0.5rem 0;
        font-size: 1rem; line-height: 1.6; color: #08312A;
    }
    .stDownloadButton button {
        background: #007A73 !important; color: white !important;
        border: none !important; border-radius: 6px !important; font-weight: 600 !important;
    }
    .stDownloadButton button:hover { background: #08312A !important; }
</style>
""", unsafe_allow_html=True)

# ── Session state ────────────────────────────────────────────────────────────
for key, default in [
    ("articles", []),
    ("summaries", {}),
    ("selected_pmid", None),
    ("keyword", ""),
]:
    if key not in st.session_state:
        st.session_state[key] = default

# ── Sidebar ──────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ Configuration")
    api_key = st.text_input("OpenAI API Key", type="password", placeholder="sk-...")

    st.divider()
    st.markdown("### 🔍 Search Settings")
    max_results = st.slider("Max papers to fetch", 3, 20, 5)
    sort_order = st.selectbox("Sort by", ["relevance", "pub_date"])
    model_choice = st.selectbox(
        "AI Model",
        ["gpt-4o", "gpt-4o-mini", "gpt-4-turbo"],
        help="gpt-4o = best quality  |  gpt-4o-mini = faster/cheaper",
    )

    st.divider()
    st.markdown("""
    ### 📋 Output Sections
    ✅ Executive Summary  
    ✅ Study Snapshot (Design + Endpoints + Inclusion/Exclusion)  
    ✅ Key Results (Primary + 3 Secondary)  
    ✅ Clinical Relevance  
    ✅ Patient Segment  
    ✅ Evidence Weight  
    ✅ Korea Relevance  
    ✅ MSL Talking Points ×3  
    ✅ Anticipated Q&A ×5
    """)

# ── Header ───────────────────────────────────────────────────────────────────
st.markdown("""
<div class="main-header">
    <h1>🔬 PubMed MSL Literature Summarizer</h1>
    <p>Search the latest medical evidence · AI-powered MSL summaries · Word & PowerPoint export</p>
</div>
""", unsafe_allow_html=True)

# ── Search ───────────────────────────────────────────────────────────────────
col_s, col_b = st.columns([5, 1])
with col_s:
    keyword = st.text_input(
        "keyword", label_visibility="collapsed",
        placeholder='e.g. "osimertinib NSCLC first-line" or "pembrolizumab TNBC"',
    )
with col_b:
    search_clicked = st.button("🔍 Search", use_container_width=True, type="primary")

if search_clicked and keyword.strip():
    st.session_state.keyword = keyword.strip()
    st.session_state.articles = []
    st.session_state.summaries = {}
    st.session_state.selected_pmid = None
    with st.spinner(f'Searching PubMed for "{keyword}"...'):
        try:
            pmids = search_pubmed(keyword.strip(), max_results=max_results, sort=sort_order)
            if not pmids:
                st.warning("No results found. Try a different keyword.")
            else:
                articles = fetch_articles(pmids)
                st.session_state.articles = articles
                st.success(f"✅ Found {len(articles)} articles")
        except Exception as e:
            st.error(f"Search error: {e}")
elif search_clicked:
    st.warning("Please enter a keyword.")

# ── Article List ─────────────────────────────────────────────────────────────
if st.session_state.articles:
    st.markdown("---")
    st.markdown("### 📄 Search Results")
    st.caption(f"Keyword: **{st.session_state.keyword}** — Click ✨ Summarize to generate MSL summary")

    for i, article in enumerate(st.session_state.articles):
        is_done = article.pmid in st.session_state.summaries
        badge = " ✅" if is_done else ""
        with st.expander(
            f"**{i+1}.** {article.title[:110]}{'...' if len(article.title)>110 else ''}{badge}",
            expanded=(article.pmid == st.session_state.selected_pmid),
        ):
            c_info, c_act = st.columns([3, 1])
            with c_info:
                authors_str = ", ".join(article.authors[:3])
                if len(article.authors) > 3:
                    authors_str += " et al."
                st.markdown(f"**Authors:** {authors_str}  |  **Journal:** {article.journal}  |  **Year:** {article.year}")
                if article.pub_types:
                    st.caption("Type: " + " · ".join(article.pub_types[:3]))
                st.markdown(f"**PMID:** [{article.pmid}]({article.pubmed_url})")
                if article.abstract:
                    with st.expander("View Abstract"):
                        st.markdown(article.abstract)
                else:
                    st.caption("_Abstract not available_")
            with c_act:
                if not is_done:
                    if st.button("✨ Summarize", key=f"sum_{article.pmid}",
                                 use_container_width=True, type="primary"):
                        if not api_key:
                            st.error("⚠️ Enter OpenAI API key in sidebar.")
                        elif not article.abstract:
                            st.error("⚠️ No abstract available.")
                        else:
                            with st.spinner("Generating enhanced MSL summary..."):
                                try:
                                    client = OpenAI(api_key=api_key)
                                    summary = summarize_article(article, client, model=model_choice)
                                    st.session_state.summaries[article.pmid] = summary
                                    st.session_state.selected_pmid = article.pmid
                                    st.rerun()
                                except Exception as e:
                                    st.error(f"Summarization failed: {e}")
                else:
                    if st.button("📊 View Summary", key=f"view_{article.pmid}",
                                 use_container_width=True):
                        st.session_state.selected_pmid = article.pmid
                        st.rerun()

# ── Summary Display ──────────────────────────────────────────────────────────
if st.session_state.selected_pmid and st.session_state.selected_pmid in st.session_state.summaries:
    summary: ArticleSummary = st.session_state.summaries[st.session_state.selected_pmid]
    st.markdown("---")
    st.markdown(f"## 📋 MSL Summary")
    st.markdown(f"**{summary.title}**")
    st.caption(summary.authors_citation + f"  |  [PubMed ↗]({f'https://pubmed.ncbi.nlm.nih.gov/{summary.pmid}/'})")

    # ── EXECUTIVE SUMMARY ────────────────────────────────────────────────────
    st.markdown("### ⭐ Executive Summary")
    es = summary.executive_summary
    st.markdown(
        f'<div class="exec-box">'
        f'<div class="headline">{es.get("headline","")}</div>'
        f'<div class="diff-label">Key Differentiator</div>'
        f'<div class="diff-text">{es.get("key_differentiator","")}</div>'
        f'<div class="diff-label" style="margin-top:0.5rem;">Clinical Meaning</div>'
        f'<div class="diff-text">{es.get("clinical_meaning","")}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    # ── STUDY SNAPSHOT ───────────────────────────────────────────────────────
    st.markdown("### 1. Study Snapshot")
    snap = summary.study_snapshot
    sec_eps = snap.get("secondary_endpoints", [])

    col_d, col_p = st.columns(2)
    with col_d:
        st.markdown("**Design & Endpoints**")
        st.markdown(
            f'<div class="section-card"><h4>Study Design</h4>{snap.get("design","")}'
            f'<h4 style="margin-top:0.6rem;">Primary Endpoint</h4>{snap.get("primary_endpoint","")}'
            f'<h4 style="margin-top:0.6rem;">Key Secondary Endpoints</h4>'
            + "".join(f"<div>• {ep}</div>" for ep in sec_eps)
            + '</div>',
            unsafe_allow_html=True,
        )
    with col_p:
        st.markdown("**Population & Arms**")
        st.markdown(
            f'<div class="section-card">'
            f'<h4>Population</h4>{snap.get("population","")}'
            f'<h4 style="margin-top:0.6rem;">Inclusion Criteria</h4>{snap.get("inclusion_criteria","").replace(" / ","<br>• ")}'
            f'<h4 style="margin-top:0.6rem;">Exclusion Criteria</h4>{snap.get("exclusion_criteria","").replace(" / ","<br>• ")}'
            f'<h4 style="margin-top:0.6rem;">Study Duration</h4>{snap.get("study_duration","")}'
            f'<h4 style="margin-top:0.6rem;">Treatment Arms</h4>{snap.get("comparator","")}'
            f'</div>',
            unsafe_allow_html=True,
        )

    # ── KEY RESULTS ──────────────────────────────────────────────────────────
    st.markdown("### 2. Key Results")
    results = summary.key_results
    sec_results = results.get("secondary_endpoint_results", [])

    col_r1, col_r2 = st.columns(2)
    with col_r1:
        st.markdown("**Primary Endpoint Result**")
        st.success(results.get("primary_endpoint_result", "N/A"))
        st.markdown("**Secondary Endpoint Results**")
        for r in sec_results:
            st.info(r)
    with col_r2:
        st.markdown("**Safety & Adverse Events**")
        st.warning(results.get("ae", "N/A"))
        st.markdown("**Subgroup Findings**")
        st.info(results.get("subgroup", "Not reported"))

    # ── CLINICAL RELEVANCE ───────────────────────────────────────────────────
    st.markdown("### 3. Clinical Relevance")
    st.markdown(
        f'<div class="relevance-box">{summary.clinical_relevance}</div>',
        unsafe_allow_html=True,
    )

    # ── PATIENT SEGMENT ──────────────────────────────────────────────────────
    st.markdown("### 4. Patient Segment Relevance")
    st.markdown(
        f'<div class="section-card">{summary.patient_segment}</div>',
        unsafe_allow_html=True,
    )

    # ── EVIDENCE WEIGHT ──────────────────────────────────────────────────────
    st.markdown("### 5. Evidence Weight")
    st.markdown(
        f'<div class="section-card">{summary.evidence_weight}</div>',
        unsafe_allow_html=True,
    )

    # ── KOREA RELEVANCE ──────────────────────────────────────────────────────
    st.markdown("### 6. Korea Relevance")
    st.markdown(
        f'<div class="korea-card">{summary.korea_relevance}</div>',
        unsafe_allow_html=True,
    )

    # ── MSL TALKING POINTS ───────────────────────────────────────────────────
    st.markdown("### 7. MSL Talking Points")
    point_labels = ["Point 1 — Efficacy", "Point 2 — Safety / Tolerability", "Point 3 — Patient Selection"]
    for label, point in zip(point_labels, summary.msl_talking_points[:3]):
        st.markdown(
            f'<div class="talking-point"><span>{label}</span>"{point}"</div>',
            unsafe_allow_html=True,
        )

    # ── ANTICIPATED Q&A ──────────────────────────────────────────────────────
    st.markdown("### 8. Anticipated Q&A")
    for i, qa in enumerate(summary.anticipated_qa[:5], 1):
        q = qa.get("question", "")
        a = qa.get("answer", "")
        st.markdown(
            f'<div class="qa-block">'
            f'<div class="q-text">Q{i}. {q}</div>'
            f'<div class="a-text">{a}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

    # ── EXPORT ───────────────────────────────────────────────────────────────
    st.markdown("---")
    st.markdown("### 📥 Export")
    col_w, col_p, col_sp = st.columns([1, 1, 2])
    safe_title = re.sub(r"[^\w\s-]", "", summary.title[:40]).strip().replace(" ", "_")

    with col_w:
        try:
            word_bytes = generate_word_document(summary)
            st.download_button(
                label="📄 Download Word (.docx)",
                data=word_bytes,
                file_name=f"MSL_Summary_{safe_title}_{summary.pmid}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"Word generation failed: {e}")

    with col_p:
        try:
            ppt_bytes = generate_ppt(summary, keyword=st.session_state.keyword)
            st.download_button(
                label="📊 Download PowerPoint (.pptx)",
                data=ppt_bytes,
                file_name=f"MSL_Slides_{safe_title}_{summary.pmid}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"PowerPoint generation failed: {e}")


# ── Empty State ───────────────────────────────────────────────────────────────
elif not st.session_state.articles:
    st.markdown("---")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("**🔍 Step 1: Search**  \nEnter a drug name, disease, or trial name to find the latest PubMed papers.")
    with c2:
        st.markdown("**✨ Step 2: Summarize**  \nClick Summarize to get a full MSL-ready analysis including Q&A and talking points.")
    with c3:
        st.markdown("**📥 Step 3: Export**  \nDownload as a Boehringer-branded Word document or 7-slide PowerPoint.")
