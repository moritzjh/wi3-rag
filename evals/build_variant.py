"""Baut eine Qdrant-Collection mit anderen Chunking-Werten, ohne die
Produktivcollection oder die chunks-Tabelle anzufassen.

Aufruf aus dem Projektwurzelverzeichnis:
    python evals/build_variant.py --chunk-size 300 --overlap 60 --collection wi3_c300
"""
import argparse
import os
import sqlite3
import sys

import requests
from qdrant_client import QdrantClient
from qdrant_client.models import (Distance, PayloadSchemaType, PointStruct,
                                  VectorParams)

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from chunking import chunk_text  # noqa: E402

OLLAMA = "http://localhost:11434/api/embeddings"
QDRANT = "http://localhost:6333"
BATCH_SIZE = 100

client = QdrantClient(url=QDRANT)


def get_embedding(text, model="bge-m3"):
    response = requests.post(OLLAMA, json={"model": model, "prompt": text}, timeout=60)
    response.raise_for_status()
    return response.json()["embedding"]


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--chunk-size", type=int, required=True)
    p.add_argument("--overlap", type=int, required=True)
    p.add_argument("--collection", required=True)
    args = p.parse_args()

    if args.collection == "wi3_docs":
        print("wi3_docs ist die Produktivcollection - bitte anderen Namen waehlen.")
        return
    if args.overlap >= args.chunk_size:
        print("overlap muss kleiner als chunk-size sein, sonst laeuft das Chunking endlos.")
        return

    connection = sqlite3.connect(os.path.join(ROOT, "sharpoint.db"))
    cursor = connection.cursor()
    documents = cursor.execute("""
        SELECT id, text, name, web_url, mime_type, modified_at FROM documents
    """).fetchall()
    connection.close()

    if not documents:
        print("Keine Dokumente in der Datenbank.")
        return

    if client.collection_exists(args.collection):
        client.delete_collection(args.collection)
    client.create_collection(
        collection_name=args.collection,
        vectors_config=VectorParams(size=1024, distance=Distance.COSINE)
    )
    client.create_payload_index(
        collection_name=args.collection,
        field_name="document_id",
        field_schema=PayloadSchemaType.KEYWORD
    )

    print(f"{len(documents)} Dokumente, chunk_size={args.chunk_size}, "
          f"overlap={args.overlap} -> '{args.collection}'")

    point_id = 0
    batch = []
    fehler = 0

    for n, (document_id, text, name, web_url, mime_type, modified_at) in enumerate(documents, 1):
        for index, chunk in enumerate(chunk_text(text, args.chunk_size, args.overlap)):
            try:
                vector = get_embedding(f"{name}\n{chunk}")
            except requests.exceptions.RequestException as e:
                fehler += 1
                print(f"\nFEHLER bei {name} Chunk {index}: {e}")
                continue
            point_id += 1
            batch.append(PointStruct(id=point_id, vector=vector, payload={
                "text": chunk,
                "document_id": document_id,
                "chunk_index": index,
                "filename": name,
                "web_url": web_url,
                "mime_type": mime_type,
                "modified_at": modified_at
            }))
            if len(batch) >= BATCH_SIZE:
                client.upsert(collection_name=args.collection, points=batch)
                batch = []
        print(f"\r{n}/{len(documents)} Dokumente, {point_id} Chunks", end="", flush=True)

    if batch:
        client.upsert(collection_name=args.collection, points=batch)

    print(f"\nFertig: {point_id} Chunks in '{args.collection}'"
          + (f", {fehler} Fehler" if fehler else ""))


if __name__ == "__main__":
    main()
