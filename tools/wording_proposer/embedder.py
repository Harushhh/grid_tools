"""The local embedding model for registry/search.py: llama.cpp's server on 127.0.0.1, the same pinned and verified program as the offline proposer (llm_server.py).

It lives here and not in registry/: that package reaches no network, so the search takes an embedder from its caller.  The request itself is llm_server.py's, the one module of this
folder that talks to the server.  Nothing is downloaded: a model is used only when runtime.lock.json pins it and its file is already on this machine."""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
for _folder in (ROOT, HERE):
    if _folder not in sys.path:
        sys.path.append(_folder)

import fetch  # noqa
import llm_server  # noqa
from registry.search import EmbedderError  # noqa


class LlamaEmbedder:
    """one pinned local model behind llama.cpp's server, started for the time of one search; every start checks the program and the model against runtime.lock.json"""

    def __init__(self, entry):
        self.entry = entry
        self.id = f"{entry['id']}-{entry['sha256'][:12]}"
        self.query_prefix, self.doc_prefix = entry.get("query_prefix", ""), entry.get("doc_prefix", "")
        self.floor = float(entry.get("min_similarity", 0.0))
        self.server = None

    def __enter__(self):
        entry = self.entry
        pooling = entry.get("pooling") or ("" if entry.get("role") == "embedding" else "mean")       # a chat model has no pooling of its own

        class EmbedServer(llm_server.Server):
            def command(self, port):
                return super().command(port) + ["--embeddings", "-ub", str(self.ctx)] + (["--pooling", pooling] if pooling else [])

        try:
            self.server = EmbedServer(entry["id"], ctx=int(entry.get("ctx", 512)), start_timeout=300).start()
        except llm_server.ServerError as e:
            raise EmbedderError(str(e).splitlines()[0])
        return self

    def __exit__(self, *exc):
        if self.server is not None:
            self.server.stop()
            self.server = None

    def embed(self, texts):
        out = []
        for start in range(0, len(texts), 16):
            try:
                out += self.server.embeddings([t[:1200] or " " for t in texts[start:start + 16]])
            except llm_server.ServerError as e:
                raise EmbedderError(f"the local embedding request failed: {e}")
        return out


def local_embedder(env=None):
    """-> (embedder, "") or (None, why meaning search is off).  The model is the lock's embedding model; GRID_EMBED_MODEL names another pinned one, or 'off'."""
    env = os.environ if env is None else env
    wanted = env.get("GRID_EMBED_MODEL", "").strip()
    if wanted.lower() == "off":
        return None, "meaning search is switched off"
    try:
        lock = fetch.load_lock()
        entry = next((m for m in lock["models"] if (m["id"] == wanted if wanted else m.get("role") == "embedding")), None)
        if entry is None:
            return None, f"no model named {wanted!r} is pinned" if wanted else "no local embedding model is installed"
        if not os.path.isfile(os.path.join(fetch.folder("model", entry), entry["file"])):
            return None, f"the embedding model {entry['id']} is not on this machine"
        return LlamaEmbedder(entry), ""
    except (OSError, ValueError, KeyError, SystemExit) as e:
        return None, f"the local model setup cannot be read: {str(e)[:200]}"


def for_mode(mode, env=None):
    """what a search in this mode is given: a word search asks for no model"""
    return (None, "") if mode == "word" else local_embedder(env)
