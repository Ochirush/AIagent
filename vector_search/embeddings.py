from sentence_transformers import SentenceTransformer


class E5Embedder:
    def __init__(self, model_name: str):
        self.model_name = model_name
        self._model = SentenceTransformer(model_name)

    @property
    def dimension(self) -> int:
        getter = getattr(self._model, "get_embedding_dimension", None)
        dimension = getter() if getter else self._model.get_sentence_embedding_dimension()
        if dimension is None:
            raise RuntimeError("Модель не сообщила размерность embedding")
        return int(dimension)

    def passages(self, texts: list[str]) -> list[list[float]]:
        return self._model.encode(
            [f"passage: {text}" for text in texts], normalize_embeddings=True,
            show_progress_bar=False,
        ).tolist()

    def query(self, text: str) -> list[float]:
        return self._model.encode(f"query: {text}", normalize_embeddings=True).tolist()
