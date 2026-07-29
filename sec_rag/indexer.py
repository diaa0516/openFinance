"""
sec_rag/indexer.py
------------------
Indexes 10-K, 10-Q, and 8-K sections into ChromaDB using nomic-embed-text via Ollama.
Exposes semantic search with confidence scores and LLM-synthesized answers.

Key upgrades over v1:
  - index_all_filings(ticker): indexes 10-K + 10-Q + 8-K in separate collections
  - search() returns SearchResult with confidence (cosine similarity)
  - semantic_search_answer(): full RAG pipeline → answer + source + confidence
"""

import os
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import chromadb
from chromadb.utils import embedding_functions

from sec_rag.fetcher import fetch_latest_10k, fetch_latest_10q, fetch_latest_8k

CHROMA_DB_DIR = Path(__file__).parent.parent / "sec_cache" / "chroma_db"


# ---------------------------------------------------------------------------
# Public data types
# ---------------------------------------------------------------------------
@dataclass
class SearchResult:
    """A single search hit from ChromaDB."""
    text:         str
    section:      str
    filing_type:  str      # "10-K", "10-Q", "8-K"
    ticker:       str
    filing_date:  str
    confidence:   float    # cosine similarity 0.0–1.0 (higher = more relevant)


# ---------------------------------------------------------------------------
# ChromaDB collection helpers
# ---------------------------------------------------------------------------
def _get_collection(ticker: str, filing_type: str):
    """Get or create a ChromaDB collection for a specific ticker + filing type."""
    CHROMA_DB_DIR.parent.mkdir(parents=True, exist_ok=True)

    client = chromadb.PersistentClient(path=str(CHROMA_DB_DIR))

    ef = embedding_functions.OllamaEmbeddingFunction(
        model_name="nomic-embed-text",
        url="http://localhost:11434/api/embeddings"
    )

    # Collection name: aapl_10k, aapl_10q, aapl_8k
    collection_name = f"{ticker.lower()}_{filing_type.lower().replace('-', '')}"
    return client.get_or_create_collection(
        name=collection_name,
        embedding_function=ef
    )


def _chunk_text(text: str, chunk_size: int = 2000, overlap: int = 200) -> list:
    """Split text into overlapping chunks."""
    chunks = []
    start  = 0
    while start < len(text):
        end = start + chunk_size
        chunks.append(text[start:end])
        start = end - overlap
    return chunks


def _distance_to_confidence(distance: float) -> float:
    """
    Convert ChromaDB L2 distance to a [0,1] confidence score.
    ChromaDB cosine distance = 1 - cosine_similarity.
    So confidence = max(0, 1 - distance).
    """
    return round(max(0.0, min(1.0, 1.0 - distance)), 3)


# ---------------------------------------------------------------------------
# Indexers
# ---------------------------------------------------------------------------
def _index_sections(collection, sections: dict, ticker: str, filing_type: str) -> int:
    """Index a dict of {section_name: text} into a ChromaDB collection. Returns chunk count."""
    docs, metadatas, ids = [], [], []
    filing_date = sections.get("_filing_date", "unknown")

    for section_name, text in sections.items():
        if section_name.startswith("_") or not text:
            continue

        chunks = _chunk_text(str(text))
        for i, chunk in enumerate(chunks):
            docs.append(chunk)
            metadatas.append({
                "section":      section_name,
                "ticker":       ticker.upper(),
                "filing_type":  filing_type,
                "filing_date":  str(filing_date),
            })
            ids.append(f"{ticker.lower()}_{filing_type.replace('-', '')}_{section_name.replace(' ', '_')}_{i}")

    if docs:
        batch_size = 10
        for i in range(0, len(docs), batch_size):
            collection.add(
                documents=docs[i:i + batch_size],
                metadatas=metadatas[i:i + batch_size],
                ids=ids[i:i + batch_size],
            )
            print(f"  [{filing_type}] Indexed batch {i // batch_size + 1}/{(len(docs) + batch_size - 1) // batch_size}")

    return len(docs)


def index_10k(ticker: str) -> None:
    """Index the latest 10-K for ticker (skips if already indexed)."""
    collection = _get_collection(ticker, "10-K")
    if collection.count() > 0:
        print(f"[Indexer] 10-K for {ticker} already indexed ({collection.count()} chunks). Skipping.")
        return

    print(f"[Indexer] Indexing 10-K for {ticker}...")
    sections = fetch_latest_10k(ticker)
    count = _index_sections(collection, sections, ticker, "10-K")
    print(f"[Indexer] 10-K: indexed {count} chunks for {ticker}")


def index_10q(ticker: str) -> None:
    """Index the latest 10-Q for ticker (skips if already indexed)."""
    collection = _get_collection(ticker, "10-Q")
    if collection.count() > 0:
        print(f"[Indexer] 10-Q for {ticker} already indexed ({collection.count()} chunks). Skipping.")
        return

    print(f"[Indexer] Indexing 10-Q for {ticker}...")
    sections = fetch_latest_10q(ticker)
    if sections:
        count = _index_sections(collection, sections, ticker, "10-Q")
        print(f"[Indexer] 10-Q: indexed {count} chunks for {ticker}")
    else:
        print(f"[Indexer] No 10-Q data available for {ticker}")


def index_8k(ticker: str) -> None:
    """Index recent 8-K filings for ticker (skips if already indexed)."""
    collection = _get_collection(ticker, "8-K")
    if collection.count() > 0:
        print(f"[Indexer] 8-K for {ticker} already indexed ({collection.count()} chunks). Skipping.")
        return

    print(f"[Indexer] Indexing 8-K filings for {ticker}...")
    filings = fetch_latest_8k(ticker, max_filings=5)
    total = 0
    for filing in filings:
        sections = {"8-K Filing": filing.get("text", "")}
        sections["_filing_date"] = filing.get("_filing_date", "unknown")
        total += _index_sections(collection, sections, ticker, "8-K")
    print(f"[Indexer] 8-K: indexed {total} chunks for {ticker}")


def index_all_filings(ticker: str) -> None:
    """Index 10-K, 10-Q, and 8-K for ticker."""
    ticker = ticker.upper()
    print(f"\n[Indexer] Indexing ALL filings for {ticker}...")
    index_10k(ticker)
    index_10q(ticker)
    index_8k(ticker)
    print(f"[Indexer] All filings indexed for {ticker}")


# ---------------------------------------------------------------------------
# Search
# ---------------------------------------------------------------------------
def search(
    query: str,
    ticker: str,
    top_k: int = 3,
    filing_types: Optional[list] = None,
) -> list[SearchResult]:
    """
    Search indexed SEC filings for the ticker.

    Args:
        query:        Natural language query string
        ticker:       Stock ticker (e.g. "AAPL")
        top_k:        Number of results to return per filing type
        filing_types: List of filing types to search (default: ["10-K", "10-Q", "8-K"])

    Returns:
        List of SearchResult sorted by confidence descending.
    """
    ticker = ticker.upper()
    if filing_types is None:
        filing_types = ["10-K", "10-Q", "8-K"]

    all_results: list[SearchResult] = []

    for filing_type in filing_types:
        try:
            collection = _get_collection(ticker, filing_type)

            # Auto-index if empty
            if collection.count() == 0:
                if filing_type == "10-K":
                    index_10k(ticker)
                elif filing_type == "10-Q":
                    index_10q(ticker)
                elif filing_type == "8-K":
                    index_8k(ticker)

            if collection.count() == 0:
                continue

            results = collection.query(query_texts=[query], n_results=min(top_k, collection.count()))

            if not results or not results["documents"] or not results["documents"][0]:
                continue

            for idx, doc in enumerate(results["documents"][0]):
                meta       = results["metadatas"][0][idx]
                distance   = results["distances"][0][idx] if results.get("distances") else 0.5
                confidence = _distance_to_confidence(distance)

                all_results.append(SearchResult(
                    text=doc.strip(),
                    section=meta.get("section", "Unknown"),
                    filing_type=meta.get("filing_type", filing_type),
                    ticker=meta.get("ticker", ticker),
                    filing_date=meta.get("filing_date", "unknown"),
                    confidence=confidence,
                ))

        except Exception as e:
            print(f"[Search] Error searching {filing_type} for {ticker}: {e}")

    # Sort by confidence descending
    all_results.sort(key=lambda r: r.confidence, reverse=True)
    return all_results[:top_k * len(filing_types)]


def search_as_text(query: str, ticker: str, top_k: int = 3) -> str:
    """
    Legacy string-output search (backward-compatible with run_report.py).
    Returns formatted passages as a single string.
    """
    results = search(query, ticker, top_k=top_k, filing_types=["10-K"])
    if not results:
        return ""

    passages = []
    for r in results:
        passages.append(
            f"--- Excerpt from {r.section} ({r.filing_type}, {r.filing_date}) "
            f"[confidence={r.confidence:.2f}] ---\n{r.text}"
        )
    return "\n\n".join(passages)


# ---------------------------------------------------------------------------
# Semantic search with LLM synthesis
# ---------------------------------------------------------------------------
def semantic_search_answer(
    query: str,
    ticker: str,
    top_k: int = 3,
    filing_types: Optional[list] = None,
) -> dict:
    """
    Full RAG pipeline: retrieve top passages → synthesize LLM answer.

    Returns:
        {
          "answer":           str  — LLM-synthesized answer,
          "source_paragraph": str  — best matching passage,
          "confidence":       float — confidence of top hit,
          "filing_type":      str  — which filing provided best answer,
          "filing_date":      str  — when filing was submitted,
          "sources":          list — all SearchResult metadata
        }
    """
    from llm_bridge.router import generate

    results = search(query, ticker, top_k=top_k, filing_types=filing_types)

    if not results:
        return {
            "answer":           f"No indexed SEC filings found for {ticker}.",
            "source_paragraph": "",
            "confidence":       0.0,
            "filing_type":      "N/A",
            "filing_date":      "N/A",
            "sources":          [],
        }

    # Build context from top hits
    context_blocks = []
    for r in results[:top_k]:
        context_blocks.append(
            f"[{r.filing_type} — {r.section}, filed {r.filing_date}]:\n{r.text}"
        )
    context_text = "\n\n".join(context_blocks)

    prompt = f"""You are a financial analyst assistant. Using ONLY the SEC filing excerpts below,
answer the following question clearly and concisely in 2-4 sentences.
Quote or paraphrase the relevant text. If the excerpts don't contain the answer, say so.

Question: {query}

SEC Filing Excerpts:
{context_text}

Answer:"""

    try:
        response = generate(prompt, max_tokens=500, temperature=0.2)
        answer   = response.text
    except Exception as e:
        answer = f"[LLM synthesis failed: {e}]"

    best = results[0]
    return {
        "answer":           answer,
        "source_paragraph": best.text,
        "confidence":       best.confidence,
        "filing_type":      best.filing_type,
        "filing_date":      best.filing_date,
        "sources": [
            {
                "section":     r.section,
                "filing_type": r.filing_type,
                "filing_date": r.filing_date,
                "confidence":  r.confidence,
                "text_preview": r.text[:200] + "..." if len(r.text) > 200 else r.text,
            }
            for r in results
        ],
    }


if __name__ == "__main__":
    ticker = "AAPL"

    # Test indexing
    index_all_filings(ticker)

    # Test semantic search
    print("\n--- Semantic Search Test ---")
    result = semantic_search_answer(
        "What did AAPL say about AI in their last 10-K?",
        ticker
    )
    print(f"Answer:     {result['answer']}")
    print(f"Confidence: {result['confidence']:.2f}")
    print(f"Source:     {result['filing_type']} / {result['filing_date']}")
    print(f"Excerpt:    {result['source_paragraph'][:300]}...")
