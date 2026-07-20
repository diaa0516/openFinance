"""
sec_rag/indexer.py
------------------
Indexes 10-K sections into ChromaDB using nomic-embed-text via Ollama.
Exposes a `search()` function to perform semantic retrieval.
"""

import os
from pathlib import Path
import chromadb
from chromadb.utils import embedding_functions

# Use the fetcher we just built
from sec_rag.fetcher import fetch_latest_10k

CHROMA_DB_DIR = Path(__file__).parent.parent / "sec_cache" / "chroma_db"

def _get_collection(ticker: str):
    """Initializes ChromaDB client and gets/creates the collection for the ticker."""
    CHROMA_DB_DIR.parent.mkdir(parents=True, exist_ok=True)
    
    # Persistent client
    client = chromadb.PersistentClient(path=str(CHROMA_DB_DIR))
    
    # We use nomic-embed-text through Ollama
    ef = embedding_functions.OllamaEmbeddingFunction(
        model_name="nomic-embed-text",
        url="http://localhost:11434/api/embeddings"
    )
    
    collection_name = f"{ticker.lower()}_10k"
    collection = client.get_or_create_collection(
        name=collection_name,
        embedding_function=ef
    )
    return collection

def _chunk_text(text: str, chunk_size: int = 2000, overlap: int = 200):
    """
    Splits text into chunks of roughly `chunk_size` characters with `overlap`.
    (Words would be ~500 words per chunk).
    """
    chunks = []
    start = 0
    while start < len(text):
        end = start + chunk_size
        chunks.append(text[start:end])
        start = end - overlap
    return chunks

def index_10k(ticker: str):
    """
    Fetches the latest 10-K and indexes its sections into ChromaDB.
    Skips if already indexed.
    """
    collection = _get_collection(ticker)
    
    # Check if we already have data
    if collection.count() > 0:
        print(f"[Indexer] Collection for {ticker} already has {collection.count()} chunks. Skipping index.")
        return

    print(f"[Indexer] Fetching 10-K data for {ticker}...")
    sections = fetch_latest_10k(ticker)
    
    print(f"[Indexer] Chunking and embedding text into ChromaDB...")
    
    docs = []
    metadatas = []
    ids = []
    
    for section_name, text in sections.items():
        if not text:
            continue
            
        chunks = _chunk_text(text)
        for i, chunk in enumerate(chunks):
            docs.append(chunk)
            metadatas.append({"section": section_name, "ticker": ticker.upper()})
            ids.append(f"{ticker.lower()}_{section_name.replace(' ', '_')}_{i}")
            
    if docs:
        # Add in batches to avoid huge requests.
        # Batch size lowered to 10 to avoid httpx.ReadTimeout when embedding huge fallback text on slow machines.
        batch_size = 10
        for i in range(0, len(docs), batch_size):
            collection.add(
                documents=docs[i:i+batch_size],
                metadatas=metadatas[i:i+batch_size],
                ids=ids[i:i+batch_size]
            )
            print(f"  Indexed batch {i//batch_size + 1}/{ (len(docs) + batch_size - 1)//batch_size }")
            
    print(f"[Indexer] Successfully indexed {len(docs)} chunks for {ticker}.")

def search(query: str, ticker: str, top_k: int = 3) -> str:
    """
    Searches the indexed 10-K for the ticker and returns the top_k most relevant passages.
    Returns a combined string of the passages.
    """
    collection = _get_collection(ticker)
    
    # If it's totally empty, index it first
    if collection.count() == 0:
        print(f"[Search] No index found for {ticker}. Indexing now...")
        index_10k(ticker)
        
    results = collection.query(
        query_texts=[query],
        n_results=top_k
    )
    
    if not results or not results['documents'] or not results['documents'][0]:
        return ""
        
    passages = []
    for idx, doc in enumerate(results['documents'][0]):
        meta = results['metadatas'][0][idx]
        passages.append(f"--- Excerpt from {meta['section']} ---\n{doc.strip()}")
        
    return "\n\n".join(passages)

if __name__ == "__main__":
    # Test index and search
    index_10k("AAPL")
    print("\n--- Search Test ---")
    res = search("What are Apple's main risks regarding supply chain?", "AAPL", top_k=2)
    print(res)
