"""
RFP Copilot - core engine
-------------------------
1. Loaders   : PDF, DOCX, XLSX/CSV, TXT/MD  -> text sections
2. Chunking  : paragraph-aware chunks with source + location metadata
3. Retrieval : pure-python BM25 (no model downloads, works offline)
4. LLM       : Anthropic API | OpenAI-compatible (Ollama, LM Studio, vLLM) | offline extractive
5. Answering : grounded answer + confidence + citations
"""
from __future__ import annotations

import csv
import io
import json
import math
import re
import time
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, field
from pathlib import Path

# --------------------------------------------------------------------------- #
# Data model
# --------------------------------------------------------------------------- #


@dataclass
class Chunk:
    id: int
    source: str      # file name
    location: str    # page / heading / sheet+row
    text: str


# --------------------------------------------------------------------------- #
# Loaders  ->  list[(location, text)]
# --------------------------------------------------------------------------- #


def _load_pdf(data: bytes):
    from pypdf import PdfReader

    reader = PdfReader(io.BytesIO(data))
    for i, page in enumerate(reader.pages, 1):
        txt = (page.extract_text() or "").strip()
        if txt:
            yield f"page {i}", txt


def _load_docx(data: bytes):
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(io.BytesIO(data))
    heading, buf = "Introduction", []

    def flush():
        if buf:
            yield heading, "\n".join(buf)

    for child in doc.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            p = Paragraph(child, doc)
            t = p.text.strip()
            if not t:
                continue
            if (p.style.name or "").lower().startswith(("heading", "title")):
                yield from flush()
                buf.clear()
                heading = t
            else:
                buf.append(t)
        elif tag == "tbl":
            tbl = Table(child, doc)
            for row in tbl.rows:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                if any(cells):
                    buf.append(" | ".join(cells))
    yield from flush()


def _rows_to_chunks(sheet: str, rows):
    rows = [r for r in rows if any(str(c).strip() for c in r if c is not None)]
    if not rows:
        return
    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    for n, r in enumerate(rows[1:], 2):
        parts = []
        for h, c in zip(header, r):
            if c is None or str(c).strip() == "":
                continue
            parts.append(f"{h}: {c}" if h else str(c))
        if parts:
            yield f"{sheet}, row {n}", "\n".join(parts)


def _load_xlsx(data: bytes):
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    for ws in wb.worksheets:
        yield from _rows_to_chunks(ws.title, list(ws.iter_rows(values_only=True)))


def _load_csv(data: bytes):
    text = data.decode("utf-8", errors="ignore")
    yield from _rows_to_chunks("csv", list(csv.reader(io.StringIO(text))))


def _load_text(data: bytes):
    text = data.decode("utf-8", errors="ignore")
    # split markdown by headings if present
    parts = re.split(r"\n(?=#{1,4} )", text)
    for i, p in enumerate(parts, 1):
        p = p.strip()
        if p:
            m = re.match(r"#{1,4} (.+)", p)
            yield (m.group(1).strip() if m else f"section {i}"), p


LOADERS = {
    ".pdf": _load_pdf,
    ".docx": _load_docx,
    ".xlsx": _load_xlsx,
    ".xlsm": _load_xlsx,
    ".csv": _load_csv,
    ".txt": _load_text,
    ".md": _load_text,
}
SUPPORTED = sorted(LOADERS)


def chunk_text(text: str, size: int = 900, overlap: int = 150):
    """Paragraph-aware chunking with a little overlap."""
    paras = [p.strip() for p in re.split(r"\n{1,}", text) if p.strip()]
    chunks, cur = [], ""
    for p in paras:
        while len(p) > size:  # very long paragraph -> hard split on sentence end
            cut = p.rfind(". ", 0, size)
            cut = cut + 1 if cut > size * 0.4 else size
            if cur:
                chunks.append(cur)
                cur = ""
            chunks.append(p[:cut].strip())
            start = max(cut - overlap, 0)
            sp = p.find(" ", start)
            p = p[sp + 1 if 0 <= sp < cut else cut:].strip()
        if len(cur) + len(p) + 1 <= size:
            cur = f"{cur}\n{p}".strip()
        else:
            if cur:
                chunks.append(cur)
            cur = p
    if cur:
        chunks.append(cur)
    return chunks


# --------------------------------------------------------------------------- #
# BM25 retrieval
# --------------------------------------------------------------------------- #

STOP = set(
    "a an the and or of to in on for with by is are was were be been being this that these those it its as at "
    "from your you we our us do does did have has had can could will would should may shall any all please "
    "describe provide explain state what how which who whom whose when where why if than then so such into "
    "about over under also not no yes per via etc".split()
)
_SUFFIXES = ("ations", "ation", "ions", "ion", "ings", "ing", "ers", "er", "ed", "es", "ly", "s")


def _stem(w: str) -> str:
    for suf in _SUFFIXES:
        if w.endswith(suf) and len(w) - len(suf) >= 3:
            w = w[: -len(suf)]
            break
    return w[:-1] + "i" if w.endswith("y") else w


def tokenize(text: str):
    return [_stem(t) for t in re.findall(r"[a-z0-9]+", text.lower()) if t not in STOP and len(t) > 1]


class KnowledgeBase:
    def __init__(self, store_dir: str | Path = "data"):
        self.dir = Path(store_dir)
        self.dir.mkdir(parents=True, exist_ok=True)
        self.files_dir = self.dir / "kb_files"
        self.files_dir.mkdir(exist_ok=True)
        self.path = self.dir / "kb.json"
        self.chunks: list[Chunk] = []
        self._index_dirty = True
        self._load()

    # ---- persistence ---------------------------------------------------- #
    def _load(self):
        if self.path.exists():
            try:
                self.chunks = [Chunk(**c) for c in json.loads(self.path.read_text("utf-8"))]
            except Exception:
                self.chunks = []
        self._index_dirty = True

    def _save(self):
        self.path.write_text(json.dumps([asdict(c) for c in self.chunks], ensure_ascii=False), "utf-8")

    # ---- ingestion ------------------------------------------------------ #
    def add_file(self, name: str, data: bytes) -> int:
        ext = Path(name).suffix.lower()
        if ext not in LOADERS:
            raise ValueError(f"Unsupported file type: {ext}")
        self.remove_source(name, save=False)
        (self.files_dir / name).write_bytes(data)
        previous_chunks = list(self.chunks)
        try:
            n = 0
            next_id = max((c.id for c in self.chunks), default=-1) + 1
            for loc, text in LOADERS[ext](data):
                for piece in chunk_text(text):
                    self.chunks.append(Chunk(next_id, name, loc, piece))
                    next_id += 1
                    n += 1
        except Exception:
            # Loader failed: roll back to the previous chunks and remove the
            # partially-written file so disk and manifest stay consistent.
            self.chunks = previous_chunks
            f = self.files_dir / name
            if f.exists():
                f.unlink()
            self._index_dirty = True
            self._save()
            raise
        self._index_dirty = True
        self._save()
        return n

    def remove_source(self, name: str, save: bool = True):
        self.chunks = [c for c in self.chunks if c.source != name]
        f = self.files_dir / name
        if f.exists():
            f.unlink()
        self._index_dirty = True
        if save:
            self._save()

    def clear(self):
        for s in self.sources():
            self.remove_source(s, save=False)
        self.chunks = []
        self._index_dirty = True
        self._save()

    def sources(self) -> dict[str, int]:
        cnt = Counter(c.source for c in self.chunks)
        return dict(cnt)

    # ---- index ----------------------------------------------------------- #
    def _build(self):
        self.k1, self.b = 1.5, 0.75
        self.docs = [tokenize(f"{c.location} {c.text}") for c in self.chunks]
        self.tf = [Counter(d) for d in self.docs]
        self.dl = [len(d) for d in self.docs]
        self.avgdl = (sum(self.dl) / len(self.dl)) if self.dl else 1.0
        df = Counter()
        for d in self.docs:
            df.update(set(d))
        n = len(self.docs)
        self.idf = {t: math.log(1 + (n - f + 0.5) / (f + 0.5)) for t, f in df.items()}
        self.inv = defaultdict(list)
        for i, tf in enumerate(self.tf):
            for t in tf:
                self.inv[t].append(i)
        self._index_dirty = False

    def search(self, query: str, k: int = 5):
        if self._index_dirty:
            self._build()
        q = tokenize(query)
        if not q or not self.chunks:
            return []
        scores: dict[int, float] = defaultdict(float)
        for t in set(q):
            idf = self.idf.get(t)
            if idf is None:
                continue
            for i in self.inv[t]:
                f = self.tf[i][t]
                denom = f + self.k1 * (1 - self.b + self.b * self.dl[i] / self.avgdl)
                scores[i] += idf * f * (self.k1 + 1) / denom
        ranked = sorted(scores.items(), key=lambda x: -x[1])[:k]
        return [(self.chunks[i], s) for i, s in ranked]


# --------------------------------------------------------------------------- #
# LLM providers
# --------------------------------------------------------------------------- #


@dataclass
class LLMConfig:
    provider: str = "none"           # anthropic | openai_compatible | none
    model: str = "claude-sonnet-5"
    api_key: str = ""
    base_url: str = "http://localhost:11434/v1"  # Ollama default
    temperature: float = 0.2
    max_tokens: int = 1000


def call_llm(cfg: LLMConfig, system: str, user: str) -> str:
    if cfg.provider == "anthropic":
        import anthropic

        client = anthropic.Anthropic(api_key=cfg.api_key or None, timeout=180)
        msg = client.messages.create(
            model=cfg.model,
            max_tokens=cfg.max_tokens,
            temperature=cfg.temperature,
            system=system,
            messages=[{"role": "user", "content": user}],
        )
        return "".join(b.text for b in msg.content if getattr(b, "type", "") == "text")

    if cfg.provider == "openai_compatible":
        import requests

        headers = {"Content-Type": "application/json"}
        if cfg.api_key:
            headers["Authorization"] = f"Bearer {cfg.api_key}"
        r = requests.post(
            cfg.base_url.rstrip("/") + "/chat/completions",
            headers=headers,
            json={
                "model": cfg.model,
                "temperature": cfg.temperature,
                "max_tokens": cfg.max_tokens,
                "messages": [
                    {"role": "system", "content": system},
                    {"role": "user", "content": user},
                ],
            },
            timeout=180,
        )
        r.raise_for_status()
        return r.json()["choices"][0]["message"]["content"]

    raise RuntimeError("No LLM configured")


# --------------------------------------------------------------------------- #
# Answering
# --------------------------------------------------------------------------- #

SYSTEM_PROMPT = """You are a senior proposal writer{company_clause}. You answer RFP / RFI / security-questionnaire \
questions on behalf of the company.

RULES
- Use ONLY the numbered CONTEXT passages. Never invent facts, numbers, certifications, customers or dates.
- If the context does not contain enough information, set "answer" to a short note starting with \
"INSUFFICIENT INFORMATION:" that says what is missing, and set confidence to "Low".
- Write in first person plural ("We ..."), {tone}, ready to paste into a proposal.
- Be concise: 2-6 sentences unless the question clearly demands more. Use a short list only when it helps.
- If the question is Yes/No, begin with "Yes." or "No." then explain.

Return ONLY valid JSON, no markdown fences:
{{"answer": "...", "confidence": "High|Medium|Low", "sources": [1, 2]}}
"sources" = the numbers of the context passages you actually used."""


def _parse_json(text: str):
    text = text.strip()
    text = re.sub(r"^```(?:json)?|```$", "", text, flags=re.M).strip()
    m = re.search(r"\{.*\}", text, flags=re.S)
    if m:
        try:
            return json.loads(m.group(0))
        except Exception:
            pass
    return None


def _sentences(text: str):
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+|\n+", text) if len(s.strip()) > 25]


def _extractive_answer(question: str, hits):
    qt = set(tokenize(question))
    cands = []
    for rank, (c, score) in enumerate(hits):
        for s in _sentences(c.text):
            overlap = len(qt & set(tokenize(s)))
            if overlap:
                cands.append((overlap + score * 0.05 - rank * 0.1, s, rank))
    cands.sort(key=lambda x: -x[0])
    picked = sorted(cands[:3], key=lambda x: x[2])
    return " ".join(s for _, s, _ in picked)


def answer_question(kb: KnowledgeBase, cfg: LLMConfig, question: str, top_k: int = 6,
                    company: str = "", tone: str = "professional and confident",
                    min_score: float = 1.0, retries: int = 2) -> dict:
    """Returns {answer, confidence, sources:[str], passages:[Chunk], error?}"""
    question = (question or "").strip()
    hits = kb.search(question, k=top_k)
    base = {"answer": "", "confidence": "Low", "sources": [], "passages": [h[0] for h in hits]}

    if not hits or hits[0][1] < min_score:
        base["answer"] = ("INSUFFICIENT INFORMATION: nothing relevant found in the knowledge base. "
                          "Please have a subject-matter expert answer this.")
        return base

    # ---- offline extractive mode --------------------------------------- #
    if cfg.provider == "none":
        ans = _extractive_answer(question, hits)
        if not ans:
            base["answer"] = "INSUFFICIENT INFORMATION: no matching sentences found."
            return base
        top = hits[0][1]
        base.update(answer=ans, confidence="High" if top > 8 else "Medium" if top > 4 else "Low")
        base["sources"] = _fmt_sources([h[0] for h in hits[:2]])
        base["note"] = "extractive mode (no LLM)"
        return base

    # ---- LLM mode --------------------------------------------------------- #
    context = "\n\n".join(
        f"[{i}] (Source: {c.source} - {c.location})\n{c.text}" for i, (c, _) in enumerate(hits, 1)
    )
    system = SYSTEM_PROMPT.format(
        company_clause=f" at {company}" if company else "", tone=tone or "professional and confident"
    )
    user = f"CONTEXT:\n{context}\n\nQUESTION:\n{question}"

    last_err = None
    for attempt in range(retries + 1):
        try:
            raw = call_llm(cfg, system, user)
            data = _parse_json(raw)
            if data and "answer" in data:
                ids = [int(x) for x in data.get("sources", []) if str(x).isdigit() and 1 <= int(x) <= len(hits)]
                used = [hits[i - 1][0] for i in ids] or [hits[0][0]]
                conf = str(data.get("confidence", "Medium")).capitalize()
                if conf not in ("High", "Medium", "Low"):
                    conf = "Medium"
                ans = str(data["answer"]).strip()
                if ans.upper().startswith("INSUFFICIENT"):
                    conf = "Low"
                base.update(answer=ans, confidence=conf, sources=_fmt_sources(used))
            else:  # model ignored JSON format -> keep its text
                base.update(answer=raw.strip(), confidence="Medium", sources=_fmt_sources([hits[0][0]]))
            return base
        except Exception as e:  # noqa: BLE001
            last_err = e
            time.sleep(1.5 * (attempt + 1))
    base["answer"] = f"ERROR: {last_err}"
    base["error"] = str(last_err)
    return base


def _fmt_sources(chunks):
    seen, out = set(), []
    for c in chunks:
        s = f"{c.source} ({c.location})"
        if s not in seen:
            seen.add(s)
            out.append(s)
    return out
