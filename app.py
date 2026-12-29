"""RFP Copilot - run with:  streamlit run app.py"""
import os
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import pandas as pd
import streamlit as st

import questionnaire as qn
from engine import SUPPORTED, KnowledgeBase, LLMConfig, answer_question

st.set_page_config(page_title="RFP Copilot", page_icon="📑", layout="wide")

SAMPLE_DIR = Path(__file__).parent / "sample_data"

if "kb" not in st.session_state:
    st.session_state.kb = KnowledgeBase("data")
kb: KnowledgeBase = st.session_state.kb

# --------------------------------------------------------------------------- #
# Sidebar - settings
# --------------------------------------------------------------------------- #
with st.sidebar:
    st.title("📑 RFP Copilot")
    st.caption("AI proposal assistant for RFP / RFI / security questionnaires")
    st.subheader("⚙️ Settings")

    has_key = bool(os.getenv("ANTHROPIC_API_KEY"))
    provider_label = st.selectbox(
        "AI engine",
        ["Claude (Anthropic API)", "Local model (Ollama / OpenAI-compatible)", "Offline demo (no LLM)"],
        index=0 if has_key else 2,
        help="Offline mode just extracts the best matching sentences - use it as a fallback.",
    )
    cfg = LLMConfig()
    if provider_label.startswith("Claude"):
        cfg.provider = "anthropic"
        cfg.model = st.text_input("Model", "claude-sonnet-5")
        cfg.api_key = st.text_input("API key", os.getenv("ANTHROPIC_API_KEY", ""), type="password")
    elif provider_label.startswith("Local"):
        cfg.provider = "openai_compatible"
        cfg.base_url = st.text_input("Base URL", "http://localhost:11434/v1")
        cfg.model = st.text_input("Model", "llama3.1")
        cfg.api_key = st.text_input("API key (optional)", "", type="password")
    else:
        cfg.provider = "none"

    company = st.text_input("Your company name", "Apex Digital Solutions")
    tone = st.selectbox("Tone", ["professional and confident", "concise and factual", "warm and consultative"])
    top_k = st.slider("Passages retrieved per question", 3, 10, 6)
    workers = st.slider("Parallel requests", 1, 8, 4) if cfg.provider != "none" else 1

    st.divider()
    st.metric("Knowledge base", f"{len(kb.sources())} files · {len(kb.chunks)} chunks")

st.header("Proposal answers, grounded in your own documents")
tab_kb, tab_q, tab_ask = st.tabs(["1️⃣ Knowledge base", "2️⃣ Answer a questionnaire", "💬 Ask a single question"])

# --------------------------------------------------------------------------- #
# Tab 1 - Knowledge base
# --------------------------------------------------------------------------- #
with tab_kb:
    st.write("Upload the documents the answers should come from: past proposals, policies, whitepapers, "
             "product sheets, previous Q&A sheets.")
    c1, c2 = st.columns([3, 1])
    with c1:
        files = st.file_uploader("Add documents", type=[e.strip(".") for e in SUPPORTED],
                                 accept_multiple_files=True, key="kb_upload")
        if files and st.button("📥 Ingest uploaded files", type="primary"):
            with st.spinner("Reading and indexing..."):
                for f in files:
                    try:
                        n = kb.add_file(f.name, f.getvalue())
                        st.success(f"{f.name}: {n} chunks")
                    except Exception as e:  # noqa: BLE001
                        st.error(f"{f.name}: {e}")
            st.rerun()
    with c2:
        st.write("")
        st.write("")
        if SAMPLE_DIR.exists() and st.button("✨ Load demo documents"):
            for f in SAMPLE_DIR.iterdir():
                if f.name.startswith("Sample_RFP"):
                    continue
                kb.add_file(f.name, f.read_bytes())
            st.rerun()
        if kb.chunks and st.button("🗑️ Clear all"):
            kb.clear()
            st.rerun()

    if kb.sources():
        st.subheader("Indexed documents")
        for name, n in kb.sources().items():
            a, b, c = st.columns([6, 2, 1])
            a.write(f"📄 {name}")
            b.caption(f"{n} chunks")
            if c.button("✖", key=f"rm_{name}"):
                kb.remove_source(name)
                st.rerun()
    else:
        st.info("No documents yet. Upload some or click **Load demo documents**.")

# --------------------------------------------------------------------------- #
# Tab 2 - Questionnaire
# --------------------------------------------------------------------------- #
with tab_q:
    if not kb.chunks:
        st.warning("Add documents to the knowledge base first (tab 1).")
    up = st.file_uploader("Upload the questionnaire (Excel or CSV)", type=["xlsx", "xlsm", "csv"], key="q_upload")
    use_sample = False
    sample_q = SAMPLE_DIR / "Sample_RFP_Questionnaire.xlsx"
    if not up and sample_q.exists():
        use_sample = st.checkbox("Use the sample RFP questionnaire")

    name, data = (up.name, up.getvalue()) if up else ((sample_q.name, sample_q.read_bytes()) if use_sample else (None, None))

    if data:
        wb = qn.load_workbook_bytes(name, data)
        sheet = st.selectbox("Sheet", wb.sheetnames) if len(wb.sheetnames) > 1 else wb.sheetnames[0]
        ws = wb[sheet]
        guess = qn.sheet_info(ws)
        c1, c2, c3, c4 = st.columns(4)
        header_row = c1.number_input("Header row", 1, max(ws.max_row, 1), guess["header_row"])
        hdrs = qn.headers(ws, header_row)
        q_idx = (guess["q_col"] or 1) - 1
        q_name = c2.selectbox("Question column", hdrs, index=min(q_idx, len(hdrs) - 1))
        a_opts = ["➕ create new 'Answer' column"] + hdrs
        a_name = c3.selectbox("Answer column", a_opts, index=guess["a_col"] or 0)
        id_opts = ["(none)"] + hdrs
        id_guess = next((i + 1 for i, h in enumerate(hdrs) if h.lower() in ("ref", "id", "no", "#", "q#", "number")), 0)
        id_name = c4.selectbox("Reference / ID column", id_opts, index=id_guess)

        q_col = hdrs.index(q_name) + 1
        a_col = None if a_name.startswith("➕") else hdrs.index(a_name) + 1
        id_col = None if id_name == "(none)" else hdrs.index(id_name) + 1
        skip = st.checkbox("Skip rows that already have an answer", value=False)

        questions = qn.extract_questions(ws, header_row, q_col, a_col, skip, id_col)
        st.caption(f"Found **{len(questions)}** questions.")
        with st.expander("Preview questions"):
            st.dataframe(pd.DataFrame(questions), width="stretch", hide_index=True)

        can_generate = bool(kb.chunks) and not (cfg.provider == "anthropic" and not cfg.api_key)
        if questions and st.button(f"🚀 Generate answers for {len(questions)} questions", type="primary",
                                   disabled=not can_generate):
            if cfg.provider == "anthropic" and not cfg.api_key:
                st.error("Enter your Anthropic API key in the sidebar (or switch to Offline demo).")
                return
            bar = st.progress(0.0, text="Starting...")
            out = {}
            with ThreadPoolExecutor(max_workers=workers) as ex:
                futs = {
                    ex.submit(answer_question, kb, cfg, q["question"], top_k, company, tone): q
                    for q in questions
                }
                for i, fut in enumerate(as_completed(futs), 1):
                    q = futs[fut]
                    out[q["row"]] = fut.result()
                    bar.progress(i / len(questions), text=f"Answered {i}/{len(questions)}")
            bar.empty()
            rows = []
            for q in questions:
                r = out[q["row"]]
                rows.append({
                    "Row": q["row"], "Ref": q["id"], "Question": q["question"], "Answer": r["answer"],
                    "Confidence": r["confidence"], "Sources": "; ".join(r["sources"]),
                })
            st.session_state.results = pd.DataFrame(rows)
            st.session_state.wb_ctx = dict(name=name, data=data, sheet=sheet, header_row=header_row, a_col=a_col)

    # ---- results ---------------------------------------------------------- #
    if "results" in st.session_state:
        df: pd.DataFrame = st.session_state.results
        ctx = st.session_state.wb_ctx
        st.subheader("Review & edit")
        n_low = int((df["Confidence"] == "Low").sum())
        m1, m2, m3 = st.columns(3)
        m1.metric("Questions", len(df))
        m2.metric("High / Medium", len(df) - n_low)
        m3.metric("⚠️ Needs SME review", n_low)
        st.caption("Edit any answer directly in the table. Downloads below use your edits.")
        edited = st.data_editor(
            df,
            width="stretch",
            hide_index=True,
            num_rows="fixed",
            disabled=["Row", "Ref", "Question", "Sources"],
            column_config={
                "Row": st.column_config.NumberColumn(width="small"),
                "Ref": st.column_config.TextColumn(width="small"),
                "Question": st.column_config.TextColumn(width="medium"),
                "Answer": st.column_config.TextColumn(width="large"),
                "Confidence": st.column_config.SelectboxColumn(options=["High", "Medium", "Low"], width="small"),
                "Sources": st.column_config.TextColumn(width="medium"),
            },
            key="editor",
        )
        recs = [
            {"row": r.Row, "id": r.Ref, "question": r.Question, "answer": r.Answer,
             "confidence": r.Confidence, "sources": r.Sources}
            for r in edited.itertuples()
        ]
        title = f"{company} - Proposal Response"
        wb2 = qn.load_workbook_bytes(ctx["name"], ctx["data"])
        xlsx_bytes = qn.fill_workbook(wb2, ctx["sheet"], ctx["header_row"], ctx["a_col"], recs)
        d1, d2, d3 = st.columns(3)
        base = Path(ctx["name"]).stem
        d1.download_button("⬇️ Excel (filled questionnaire)", xlsx_bytes, f"{base}_answered.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
        d2.download_button("⬇️ Word document", qn.to_docx(recs, title, company), f"{base}_answers.docx",
                           "application/vnd.openxmlformats-officedocument.wordprocessingml.document", width="stretch")
        d3.download_button("⬇️ PDF", qn.to_pdf(recs, title, company), f"{base}_answers.pdf",
                           "application/pdf", width="stretch")

# --------------------------------------------------------------------------- #
# Tab 3 - Ad-hoc question
# --------------------------------------------------------------------------- #
with tab_ask:
    q = st.text_area("Ask anything a customer might ask", placeholder="e.g. What is your disaster recovery RTO?")
    if st.button("Answer", disabled=not (q and kb.chunks)):
        with st.spinner("Searching knowledge base..."):
            r = answer_question(kb, cfg, q, top_k, company, tone)
        st.markdown(f"**Confidence:** {r['confidence']}")
        st.write(r["answer"])
        if r.get("note"):
            st.caption(r["note"])
        if r["sources"]:
            st.caption("Sources: " + "; ".join(r["sources"]))
        with st.expander("Retrieved passages"):
            for c in r["passages"]:
                st.markdown(f"**{c.source}** · _{c.location}_")
                st.text(c.text)
