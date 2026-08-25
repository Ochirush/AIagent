import argparse

from vector_search.embeddings import E5Embedder
from vector_search.neo4j_store import Neo4jStore
from vector_search.qdrant_store import QdrantStore
from vector_search.settings import load_settings


def print_hit(hit, context: dict) -> None:
    payload = hit.payload or {}
    print("\n" + "=" * 78)
    print(f"Релевантность: {hit.score:.3f} | {', '.join(payload.get('labels', []))}")
    print(f"Узел: {context.get('name') or payload.get('name') or payload.get('neo4j_id')}")
    print(payload.get("text", ""))
    for item in context.get("neighbors", [])[:15]:
        arrow = "->" if item["direction"] == "out" else "<-"
        print(f"  {arrow} {item['relation']} — {item.get('neighbor_name')} [{', '.join(item['neighbor_labels'])}]")


def main() -> None:
    parser = argparse.ArgumentParser(description="Семантический поиск Qdrant с контекстом Neo4j")
    parser.add_argument("query", nargs="*")
    parser.add_argument("--top-k", type=int, default=None)
    parser.add_argument("--min-score", type=float, default=None)
    parser.add_argument("--case", dest="case_number", default=None,
                        help="Искать только среди узлов указанного номера дела")
    args = parser.parse_args()
    settings = load_settings()
    embedder, qdrant = E5Embedder(settings.embedding_model), QdrantStore(settings)

    def run(query: str, neo4j: Neo4jStore) -> None:
        hits = qdrant.search(embedder.query(query), args.top_k or settings.top_k,
                             settings.min_score if args.min_score is None else args.min_score,
                             case_number=args.case_number)
        if not hits:
            print("Подходящих результатов с заданной релевантностью не найдено.")
            return
        for hit in hits:
            payload = hit.payload or {}
            print_hit(hit, neo4j.fetch_context(str(payload.get("neo4j_id", ""))))

    with Neo4jStore(settings) as neo4j:
        if args.query:
            run(" ".join(args.query), neo4j)
            return
        print("Семантический поиск. Ctrl+C для выхода.")
        while True:
            try:
                query = input("\nЗапрос: ").strip()
            except (EOFError, KeyboardInterrupt):
                print("\nВыход.")
                return
            if query:
                run(query, neo4j)


if __name__ == "__main__":
    main()
