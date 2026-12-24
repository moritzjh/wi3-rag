import json
import os
from datetime import date

import requests
from dotenv import load_dotenv
from fastmcp import FastMCP
from fastmcp.server.auth.providers.azure import AzureProvider
from fastmcp.server.dependencies import get_access_token
from qdrant_client import QdrantClient

load_dotenv()
BASE_URL = os.getenv("BASE_URL", "https://mcp.wi3-consulting.de")

MAX_DOCUMENTS = 5
MAX_CHUNKS_PER_DOCUMENT = 3

auth = AzureProvider(
    client_id=os.environ["LOGIN_CLIENT_ID"],
    client_secret=os.environ["LOGIN_CLIENT_SECRET"],
    tenant_id=os.environ["TENANT_ID"],
    base_url=BASE_URL,
    identifier_uri=f"{BASE_URL}/mcp",
    required_scopes=["access_as_user"],
    additional_authorize_scopes=["openid", "profile"],
    allowed_client_redirect_uris=[
        "https://claude.ai/*",
        "https://claude.com/*",
        "https://chatgpt.com/*",
        "https://oauth-redirect.googleusercontent.com/*",
        "https://oauth-redirect-sandbox.googleusercontent.com/*",
        "https://oauth-redirect-test.googleusercontent.com/*",
        "http://localhost:*",
        "http://127.0.0.1:*",
    ],
)

mcp = FastMCP("wi3-knowledge", auth=auth)

client = QdrantClient(url=os.getenv("QDRANT_URL", "http://localhost:6333"))

def get_embedding(text, model="bge-m3"):
    response = requests.post(
        os.getenv("OLLAMA_URL", "http://localhost:11434") + "/api/embeddings",
        json={"model": model, "prompt": text},
        timeout=60
    )
    response.raise_for_status()
    return response.json()["embedding"]

@mcp.tool()
def search_wi3_knowledge(query: str) -> str:
    """Durchsucht die wi3 consulting Wissensdatenbank (Sharepoint-Dokumente) nach relevanten Informationen zu einer Frage."""
    access_token = get_access_token()
    if access_token is None:
        return "Nicht angemeldet"

    email = access_token.claims.get("preferred_username", "")
    if not email.lower().endswith("@wi3-consulting.de"):
        return "Zugriff verweigert: keine wi3-consulting E-Mail"

    
    query_vector = get_embedding(query)
    results = client.query_points(
        collection_name="wi3_docs",
        query=query_vector,
        limit=20
    )
    log_query(query, results.points)

    if not results.points:
        return "Keine relevanten Dokumente gefunden"

    documents = {}
    for r in results.points:
        document_id = r.payload["document_id"]
        if document_id not in documents and len(documents) == MAX_DOCUMENTS:
            continue
        chunks = documents.setdefault(document_id, [])
        if len(chunks) < MAX_CHUNKS_PER_DOCUMENT:
            chunks.append(r.payload)

    parts = []
    for chunks in documents.values():
        text = "\n[...]\n".join(c["text"] for c in sorted(chunks, key=lambda c: c["chunk_index"]))
        parts.append(f"[{chunks[0]['filename']}]\nQuelle: {chunks[0]['web_url']}\n{text}")
    return "\n\n---\n\n".join(parts)

def log_query(query, points):
    entry = {
        "date": date.today().isoformat(),
        "question": query,
        "hit": list(dict.fromkeys(p.payload["filename"] for p in points)),
        "score": round(points[0].score, 3) if points else None
    }
    with open(os.getenv("QUERY_LOG", "queries.jsonl"), "a", encoding="utf-8") as f:
        f.write(json.dumps(entry, ensure_ascii=False) + "\n")

if __name__ == "__main__":
    mcp.run(transport="http", host="0.0.0.0", port=8000, path="/mcp")