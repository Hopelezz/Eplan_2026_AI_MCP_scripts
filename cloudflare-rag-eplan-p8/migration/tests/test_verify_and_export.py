import importlib.util
import json
from pathlib import Path
from types import SimpleNamespace

import numpy as np
import pytest


SCRIPT = Path(__file__).parents[1] / "scripts" / "01_verify_and_export.py"
spec = importlib.util.spec_from_file_location("verify_and_export", SCRIPT)
assert spec is not None and spec.loader is not None
exporter = importlib.util.module_from_spec(spec)
spec.loader.exec_module(exporter)


@pytest.mark.parametrize("as_array", [False, True])
def test_export_accepts_embedding_sequences_and_optional_metadata(tmp_path, monkeypatch, as_array):
    vectors = [[1.0] * 768, [0.5] * 768]
    embeddings = np.array(vectors) if as_array else vectors
    result = {
        "ids": ["one", "two"],
        "embeddings": embeddings,
        "metadatas": [None, {"title": "Title"}],
        "documents": [None, "Document"],
    }
    collection = SimpleNamespace(count=lambda: 2, get=lambda **kwargs: result)
    client = SimpleNamespace(
        list_collections=lambda: [],
        get_collection=lambda name: collection,
    )
    monkeypatch.setattr(exporter.chromadb, "PersistentClient", lambda **kwargs: client)
    monkeypatch.setattr(exporter, "CHROMA_DB_PATH", str(tmp_path))
    monkeypatch.setattr(exporter, "OUTPUT_DIR", str(tmp_path))

    exporter.main()

    lines = (tmp_path / "vectors_batch_0000.ndjson").read_text(encoding="utf-8").splitlines()
    records = [json.loads(line) for line in lines]
    assert records == [
        {"id": "one", "values": vectors[0], "metadata": {}},
        {"id": "two", "values": vectors[1], "metadata": {"title": "Title", "content": "Document"}},
    ]
    assert json.loads((tmp_path / "manifest.json").read_text())["total_vectors"] == 2


def test_export_fails_for_missing_batch_embeddings(tmp_path, monkeypatch):
    valid = {
        "ids": ["one"],
        "embeddings": [[1.0] * 768],
        "metadatas": None,
        "documents": None,
    }

    def get(**kwargs):
        if "offset" in kwargs:
            return {**valid, "embeddings": None}
        return valid

    collection = SimpleNamespace(count=lambda: 1, get=get)
    client = SimpleNamespace(
        list_collections=lambda: [],
        get_collection=lambda name: collection,
    )
    monkeypatch.setattr(exporter.chromadb, "PersistentClient", lambda **kwargs: client)
    monkeypatch.setattr(exporter, "CHROMA_DB_PATH", str(tmp_path))
    monkeypatch.setattr(exporter, "OUTPUT_DIR", str(tmp_path))

    with pytest.raises(ValueError, match="missing or incomplete embeddings"):
        exporter.main()
    assert not (tmp_path / "manifest.json").exists()
