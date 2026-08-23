from __future__ import annotations

import os
from dataclasses import dataclass

from dotenv import load_dotenv


@dataclass(frozen=True)
class Settings:
    neo4j_uri: str
    neo4j_user: str
    neo4j_password: str
    qdrant_url: str
    qdrant_api_key: str | None
    qdrant_collection: str
    embedding_model: str
    labels: tuple[str, ...]
    batch_size: int
    top_k: int
    min_score: float


def load_settings() -> Settings:
    load_dotenv()

    def required(name: str) -> str:
        value = os.getenv(name, "").strip()
        if not value:
            raise RuntimeError(f"Не задана переменная {name}; скопируйте .env.example в .env")
        return value

    labels = tuple(value.strip() for value in os.getenv(
        "NEO4J_LABELS_FILTER", "Person,Event,Location,Organization,Evidence"
    ).split(",") if value.strip())
    return Settings(
        neo4j_uri=required("NEO4J_URI"), neo4j_user=required("NEO4J_USER"),
        neo4j_password=required("NEO4J_PASSWORD"),
        qdrant_url=os.getenv("QDRANT_URL", "http://localhost:6333").strip(),
        qdrant_api_key=os.getenv("QDRANT_API_KEY", "").strip() or None,
        qdrant_collection=os.getenv("QDRANT_COLLECTION", "case_entities").strip(),
        embedding_model=os.getenv("EMBEDDING_MODEL", "intfloat/multilingual-e5-base").strip(),
        labels=labels, batch_size=max(1, int(os.getenv("VECTOR_BATCH_SIZE", "32"))),
        top_k=max(1, int(os.getenv("SEARCH_TOP_K", "5"))),
        min_score=max(0.0, min(1.0, float(os.getenv("SEARCH_MIN_SCORE", "0.75")))),
    )
