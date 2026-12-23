import os
import requests
import jwt
from jwt import PyJWKClient
from dotenv import load_dotenv
from pydantic import AnyHttpUrl
from mcp.server import MCPServer
from mcp.server.auth.provider import AccessToken, TokenVerifier
from mcp.server.auth.middleware.auth_context import get_access_token
from mcp.server.auth.settings import AuthSettings
from qdrant_client import QdrantClient
import json
from datetime import date

load_dotenv()
TENANT_ID = os.getenv("TENANT_ID")
LOGIN_CLIENT_ID = os.getenv("LOGIN_CLIENT_ID")
MCP_URL = os.getenv("MCP_URL", "https://mcp.wi3-consulting.de/mcp")
SCOPE = "access_as_user"

MAX_DOCUMENTS = 5
MAX_CHUNKS_PER_DOCUMENT = 3

JWKS_URL = f"https://login.microsoftonline.com/{TENANT_ID}/discovery/v2.0/keys"
jwks_client = PyJWKClient(JWKS_URL)

class AzureADTokenVerifier(TokenVerifier):
    async def verify_token(self, token: str) -> AccessToken | None:
        try:
            signing_key =jwks_client.get_signing_key_from_jwt(token)
            claims = jwt.decode(
                token,
                signing_key.key,
                algorithms=["RS256"],
                audience=LOGIN_CLIENT_ID,
                issuer=f"https://login.microsoftonline.com/{TENANT_ID}/v2.0"
            )
            return AccessToken(
                token=token,
                client_id=claims.get("azp", ""),
                scopes=claims.get("scp", "").split(),
                claims=claims
            )
        except Exception as e:
            print(f"Token abgelehnt: {type(e).__name__}: {e}", flush=True)
            return None

mcp = MCPServer(
    "wi3-knowledge",
    token_verifier=AzureADTokenVerifier(),
    auth=AuthSettings(
        issuer_url=AnyHttpUrl(f"https://login.microsoftonline.com/{TENANT_ID}/v2.0"),
        resource_server_url=AnyHttpUrl(MCP_URL),
        required_scopes=[SCOPE],
        scopes_supported=[f"{MCP_URL}/{SCOPE}", "openid", "profile", "offline_access"],
        # Entra puts the client ID into "aud"; the verifier above checks it
        validate_token_resource=False
    )
)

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
    mcp.run(transport="streamable-http", host="0.0.0.0", port=8000)
