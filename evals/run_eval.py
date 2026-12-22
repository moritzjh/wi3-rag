"""Misst die Retrieval-Qualitaet einer Qdrant-Collection gegen evals/fragen.json.

Aufruf aus dem Projektwurzelverzeichnis:
    python evals/run_eval.py [collection]
"""
import json
import os
import sys

import requests
from qdrant_client import QdrantClient

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FRAGEN = os.path.join(ROOT, "evals", "fragen.json")

OLLAMA = "http://localhost:11434/api/embeddings"
QDRANT = "http://localhost:6333"
LIMIT = 5

client = QdrantClient(url=QDRANT)


def get_embedding(text, model="bge-m3"):
    response = requests.post(OLLAMA, json={"model": model, "prompt": text}, timeout=60)
    response.raise_for_status()
    return response.json()["embedding"]


def main():
    collection = sys.argv[1] if len(sys.argv) > 1 else "wi3_docs"

    if not client.collection_exists(collection):
        print(f"Collection '{collection}' existiert nicht.")
        return

    with open(FRAGEN, encoding="utf-8") as f:
        fragen = json.load(f)

    if not fragen:
        print("fragen.json ist leer.")
        return

    treffer_1 = 0
    treffer_5 = 0
    mrr = 0.0
    fehler = []
    dokumente_pro_suche = []
    gewertet = 0

    for i, eintrag in enumerate(fragen, 1):
        frage = eintrag["frage"]
        erwartet = eintrag["document_id"]

        try:
            vector = get_embedding(frage)
        except requests.exceptions.RequestException as e:
            print(f"\nEmbedding fehlgeschlagen bei Frage {i}: {e}")
            continue

        punkte = client.query_points(
            collection_name=collection,
            query=vector,
            limit=LIMIT
        ).points

        gewertet += 1
        ids = [p.payload.get("document_id") for p in punkte]
        dokumente_pro_suche.append(len(set(ids)))

        if erwartet in ids:
            rang = ids.index(erwartet) + 1
            treffer_5 += 1
            mrr += 1 / rang
            if rang == 1:
                treffer_1 += 1
        else:
            fehler.append({
                "frage": frage,
                "erwartet": eintrag.get("quelle", erwartet),
                "bekommen": [p.payload.get("filename") for p in punkte]
            })

        print(f"\r{i}/{len(fragen)}", end="", flush=True)

    if not gewertet:
        print("\nKeine Frage konnte ausgewertet werden - laeuft Ollama?")
        return

    print(f"\n\nCollection: {collection}")
    print(f"Fragen:     {gewertet}")
    print(f"Recall@1:   {treffer_1 / gewertet:.1%}")
    print(f"Recall@5:   {treffer_5 / gewertet:.1%}")
    print(f"MRR:        {mrr / gewertet:.3f}")
    print(f"Verschiedene Dokumente pro Suche: "
          f"{sum(dokumente_pro_suche) / gewertet:.1f} von {LIMIT}")

    if fehler:
        print(f"\n--- {len(fehler)} Fragen ohne Treffer ---")
        for f in fehler:
            print(f"\nF: {f['frage']}")
            print(f"   erwartet: {f['erwartet']}")
            for name in f["bekommen"]:
                print(f"   bekommen: {name}")


if __name__ == "__main__":
    main()
