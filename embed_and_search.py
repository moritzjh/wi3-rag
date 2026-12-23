from qdrant_client import QdrantClient
from qdrant_client.models import Distance, VectorParams, PointStruct, Filter, FieldCondition, MatchValue, FilterSelector, PayloadSchemaType
import os
import sqlite3
import requests

connection = sqlite3.connect(os.getenv("DB_PATH", "sharpoint.db"))
cursor = connection.cursor()

client = QdrantClient(url=os.getenv("QDRANT_URL", "http://localhost:6333"))

if not client.collection_exists("wi3_docs"):
    client.create_collection(
        collection_name="wi3_docs",
        vectors_config=VectorParams(size=1024, distance=Distance.COSINE)
    )

client.create_payload_index(
    collection_name="wi3_docs",
    field_name="document_id",
    field_schema=PayloadSchemaType.KEYWORD
)


def get_embedding(text, model="bge-m3"):
    response = requests.post(
        os.getenv("OLLAMA_URL", "http://localhost:11434") + "/api/embeddings",
        json={"model": model, "prompt": text},
        timeout=300
    )
    response.raise_for_status()
    return response.json()["embedding"]


def get_existing_ids():
    existing_ids = set()
    next_offset = None
    while True:
        records, next_offset = client.scroll(
            collection_name="wi3_docs",
            limit=1000,
            offset=next_offset,
            with_payload=False,
            with_vectors=False
        )
        existing_ids.update(r.id for r in records)
        if next_offset is None:
            break
    return existing_ids


def embedd_chunks():
    chunks = cursor.execute("""SELECT * FROM chunks""").fetchall()
    total = len(chunks)

    print("Lade bereits vorhandene IDs aus Qdrant...")
    existing_ids = get_existing_ids()
    print(f"{len(existing_ids)} Chunks bereits vorhanden, {total} insgesamt in SQLite")

    BATCH_SIZE = 100
    batch = []
    skipped_errors = 0
    for i, (chunk_id, document_id, chunk_index, text, filename, web_url, mime_type, modified_at) in enumerate(chunks):

        if chunk_id in existing_ids:
            continue
        try:
            chunk_embedding = get_embedding(f"{filename}\n{text}")
        except requests.exceptions.RequestException as e:
            skipped_errors += 1
            print(f"FEHLER bei Chunk {chunk_id} ({filename}): {e}")
            continue
        point = PointStruct(id=chunk_id, vector=chunk_embedding, payload={
            "text": text,
            "document_id": document_id,
            "chunk_index": chunk_index,
            "filename": filename,
            "web_url": web_url,
            "mime_type": mime_type,
            "modified_at": modified_at
        })
        batch.append(point)



        if len(batch) >= BATCH_SIZE:
            client.upsert(collection_name="wi3_docs", points=batch)
            batch = []
            print(f"{i+1}/{total} Chunks eingespeist ({(i+1)/total*100:.1f}%)")

    if batch:
        client.upsert(collection_name="wi3_docs", points=batch)
        print(f"{total}/{total} Chunks eingespeist (100%)")

def delete_chunks(toDeleteId):
    if not toDeleteId:
        return 0

    condition = Filter(
        must=[FieldCondition(
            key="document_id",
            match=MatchValue(value=toDeleteId)
        )]
    )
    
    count = client.count(
        collection_name="wi3_docs",
        count_filter=condition,
        exact=True
    ).count

    if count:
        client.delete(
            collection_name="wi3_docs",
            points_selector=FilterSelector(filter=condition),
            wait=True
        )
    return count
    

def search(query, limit=5):
    query_vector = get_embedding(query)
    results = client.query_points(
        collection_name="wi3_docs",
        query=query_vector,
        limit=limit
    )
    seen_filenames = set()
    for r in results.points:
        filename = r.payload["filename"]
        if filename in seen_filenames:
            continue
        seen_filenames.add(filename)
        print(f"Score: {r.score:.3f} | {r.payload['filename']}")
        print(r.payload['text'][:200])
        print("-----")


if __name__ == "__main__":
    embedd_chunks()
    connection.close()