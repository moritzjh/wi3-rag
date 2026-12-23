"""Copies the wi3_docs collection from the local Qdrant to another one.

Open an SSH tunnel to the server first, then run this on the PC with the index:
    ssh -N -L 7333:localhost:6333 moritz@<server-ip>
    python copy_index.py http://localhost:7333

Copy sharpoint.db as well. Both belong together because they share the chunk IDs.
"""
import sys

from qdrant_client import QdrantClient
from qdrant_client.models import Distance, PointStruct, VectorParams

COLLECTION = "wi3_docs"

if len(sys.argv) != 2 or ":6333" in sys.argv[1]:
    sys.exit("Aufruf: python copy_index.py http://localhost:7333")

source = QdrantClient(url="http://localhost:6333")
target = QdrantClient(url=sys.argv[1], timeout=120)

if target.collection_exists(COLLECTION):
    if target.count(COLLECTION).count:
        sys.exit(f"{COLLECTION} ist auf dem Ziel schon gefuellt, es wurde nichts geaendert.")
else:
    target.create_collection(COLLECTION, vectors_config=VectorParams(size=1024, distance=Distance.COSINE))

total = source.count(COLLECTION).count
copied, offset = 0, None
while True:
    records, offset = source.scroll(COLLECTION, limit=200, offset=offset, with_payload=True, with_vectors=True)
    if records:
        target.upsert(COLLECTION, wait=True, points=[
            PointStruct(id=r.id, vector=r.vector, payload=r.payload) for r in records])
        copied += len(records)
        print(f"{copied}/{total}")
    if offset is None:
        break

print("Fertig, auf dem Ziel:", target.count(COLLECTION).count)
