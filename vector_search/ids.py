import uuid


POINT_NAMESPACE = uuid.UUID("e9e83086-46a3-4c23-b3a6-0ea576f63cb1")


def point_id(node_id: str) -> str:
    """Устойчивый UUID: одинаковый Neo4j n.id всегда обновляет ту же точку."""
    return str(uuid.uuid5(POINT_NAMESPACE, node_id))
