import argparse

from tqdm import tqdm

from vector_search.embeddings import E5Embedder
from vector_search.neo4j_store import Neo4jStore
from vector_search.qdrant_store import QdrantStore
from vector_search.settings import load_settings


def main() -> None:
    parser = argparse.ArgumentParser(description="Синхронизация embedding_text из Neo4j с Qdrant")
    parser.add_argument("--recreate", action="store_true")
    parser.add_argument("--prune", action="store_true")
    args = parser.parse_args()
    settings = load_settings()
    with Neo4jStore(settings) as neo4j:
        nodes = neo4j.fetch_embedding_nodes()
    print(f"В Neo4j найдено подготовленных узлов: {len(nodes)}")
    embedder, qdrant = E5Embedder(settings.embedding_model), QdrantStore(settings)
    qdrant.ensure_collection(embedder.dimension, recreate=args.recreate)
    indexed = {} if args.recreate else qdrant.indexed_state()
    changed = [
        node for node in nodes
        if indexed.get(node["id"]) != (
            node["source_hash"], settings.embedding_model,
            tuple(sorted(str(value) for value in node.get("case_numbers", []))),
        )
    ]
    print(f"Новых или изменённых узлов: {len(changed)}")
    for start in tqdm(range(0, len(changed), settings.batch_size), desc="Индексация"):
        batch = changed[start:start + settings.batch_size]
        qdrant.upsert(batch, embedder.passages([node["text"] for node in batch]), settings.embedding_model)
    if args.prune:
        stale = set(indexed) - {node["id"] for node in nodes}
        qdrant.delete_nodes(stale)
        print(f"Удалено устаревших точек: {len(stale)}")
    print(f"Готово. Коллекция: {settings.qdrant_collection}")


if __name__ == "__main__":
    main()
