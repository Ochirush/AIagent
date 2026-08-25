from typing import Any

from neo4j import GraphDatabase

from .settings import Settings


class Neo4jStore:
    def __init__(self, settings: Settings):
        self.driver = GraphDatabase.driver(settings.neo4j_uri, auth=(settings.neo4j_user, settings.neo4j_password))
        self.labels = settings.labels

    def close(self) -> None:
        self.driver.close()

    def __enter__(self):
        return self

    def __exit__(self, *_: Any) -> None:
        self.close()

    def fetch_embedding_nodes(self) -> list[dict[str, Any]]:
        query = """
        MATCH (n)
        WHERE n.embedding_ready = true AND n.embedding_text IS NOT NULL
          AND n.embedding_source_hash IS NOT NULL AND n.id IS NOT NULL
          AND (size($labels) = 0 OR any(label IN labels(n) WHERE label IN $labels))
        OPTIONAL MATCH (n)-[:ОТНОСИТСЯ_К_ДЕЛУ|УЧАСТВУЕТ_В_ДЕЛЕ]->(c:Case)
        RETURN n.id AS id, labels(n) AS labels, n.name AS name,
               n.embedding_text AS text, n.embedding_source_hash AS source_hash,
               collect(DISTINCT c.number) AS case_numbers
        ORDER BY n.id
        """
        with self.driver.session(default_access_mode="READ") as session:
            return [dict(record) for record in session.run(query, labels=list(self.labels))]

    def fetch_context(self, node_id: str) -> dict[str, Any]:
        query = """
        MATCH (n {id: $id})
        OPTIONAL MATCH (n)-[r]-(m)
        RETURN n.name AS name, labels(n) AS labels, n.embedding_text AS text,
               collect(DISTINCT CASE WHEN m IS NULL THEN NULL ELSE {
                   relation: type(r), direction: CASE WHEN startNode(r) = n THEN 'out' ELSE 'in' END,
                   neighbor_name: coalesce(m.name, m.number), neighbor_labels: labels(m)
               } END) AS neighbors
        """
        with self.driver.session(default_access_mode="READ") as session:
            record = session.run(query, id=node_id).single()
            if record is None:
                return {}
            data = dict(record)
            data["neighbors"] = [item for item in data["neighbors"] if item]
            return data
