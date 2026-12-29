# Work Log Tracker - RFP Copilot

Local RAG demo for proposal teams. Upload company documents (PDF / Word / Excel / CSV / TXT / MD),
upload an RFP/RFI questionnaire (Excel), get grounded answers with confidence + source citations,
edit them, and download as Excel, Word, or PDF.

## Run (2 minutes)
```bash
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python make_sample_data.py                              # demo files (optional)
export ANTHROPIC_API_KEY=sk-ant-...                     # Windows: set ANTHROPIC_API_KEY=...
streamlit run app.py                                    # opens http://localhost:8501
```

## AI engine options (sidebar)
| Option | Needs | Notes |
|---|---|---|
| Claude (Anthropic API) | API key | Best quality. Model name is editable. |
| Local model | Ollama running (`ollama pull llama3.1`) | Fully on-prem; nothing leaves the machine. |
| Offline demo | nothing | No LLM - returns best matching sentences. Safety net if Wi-Fi fails. |

## Demo script
1. Tab 1 -> **Load demo documents** (company profile, security whitepaper, past answers).
2. Tab 2 -> tick **Use the sample RFP questionnaire** -> **Generate answers**.
3. Show answers, confidence colours, sources; note FedRAMP + financial statements are flagged Low / SME review.
4. Edit an answer, then download Excel (original layout preserved), Word and PDF.
5. Tab 3 -> ask a free-form question and show the retrieved passages.

## Architecture
- `engine.py` - loaders, chunking, BM25 retrieval, LLM providers, answer + confidence + citations
- `questionnaire.py` - detect question column, write answers back into the customer's workbook, Word/PDF export
- `app.py` - Streamlit UI. Knowledge base persists in `data/`.

## Roadmap (easy upgrades)
- Embeddings + vector DB (Chroma / pgvector) alongside BM25 for hybrid search
- Multi-user login, projects/workspaces, answer library with approval workflow
- Question categories, per-section tone, word limits, multi-sheet batch runs
- OCR for scanned PDFs, .doc/.xls legacy support, PowerPoint ingestion
