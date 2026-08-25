from typing import Any

from qdrant_client import QdrantClient, models

from .settings import Settings
from .ids import point_id


class QdrantStore:
    def __init__(self, settings: Settings):
        self.collection = settings.qdrant_collection
        self.client = QdrantClient(url=settings.qdrant_url, api_key=settings.qdrant_api_key, timeout=120)

    def ensure_collection(self, dimension: int, recreate: bool = False) -> None:
        exists = self.client.collection_exists(self.collection)
        if exists and recreate:
            self.client.delete_collection(self.collection)
            exists = False
        if not exists:
            self.client.create_collection(
                collection_name=self.collection,
                vectors_config=models.VectorParams(size=dimension, distance=models.Distance.COSINE),
            )
        info = self.client.get_collection(self.collection)
        vectors = info.config.params.vectors
        actual_size = vectors.size if isinstance(vectors, models.VectorParams) else None
        if actual_size != dimension:
            raise RuntimeError(
                f"Коллекция имеет размерность {actual_size}, модель — {dimension}. "
                "Запустите index_vectors.py --recreate."
            )

    def indexed_state(self) -> dict[str, tuple[str, str, tuple[str, ...]]]:
        result, offset = {}, None
        while True:
            points, offset = self.client.scroll(
                collection_name=self.collection, limit=256, offset=offset,
                with_payload=["neo4j_id", "source_hash", "embedding_model", "case_numbers"],
                with_vectors=False,
            )
            for item in points:
                payload = item.payload or {}
                if payload.get("neo4j_id") and payload.get("source_hash"):
                    result[str(payload["neo4j_id"])] = (
                        str(payload["source_hash"]),
                        str(payload.get("embedding_model", "")),
                        tuple(sorted(str(value) for value in payload.get("case_numbers", []))),
                    )
            if offset is None:
                return result

    def upsert(self, nodes: list[dict[str, Any]], vectors: list[list[float]], model_name: str) -> None:
        points = [models.PointStruct(
            id=point_id(node["id"]), vector=vector,
            payload={"neo4j_id": node["id"], "labels": node["labels"], "name": node.get("name"),
                     "text": node["text"], "source_hash": node["source_hash"],
                     "embedding_model": model_name,
                     "case_numbers": sorted(str(value) for value in node.get("case_numbers", []))},
        ) for node, vector in zip(nodes, vectors)]
        self.client.upsert(collection_name=self.collection, points=points, wait=True)

    def delete_nodes(self, node_ids: set[str]) -> None:
        if node_ids:
            self.client.delete(
                collection_name=self.collection,
                points_selector=models.PointIdsList(points=[point_id(value) for value in node_ids]), wait=True,
            )

    def search(self, vector: list[float], limit: int, min_score: float | None = None,
               case_number: str | None = None):
        query_filter = None
        if case_number:
            query_filter = models.Filter(must=[models.FieldCondition(
                key="case_numbers", match=models.MatchValue(value=case_number),
            )])
        return self.client.query_points(
            collection_name=self.collection, query=vector, limit=limit,
            score_threshold=min_score, query_filter=query_filter, with_payload=True,
        ).points
