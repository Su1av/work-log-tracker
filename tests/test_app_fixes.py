"""Tests for bug fixes in app.py (audit findings F-01, ...)."""
import pathlib


def test_no_st_stop_aborts_whole_app():
    """F-01: st.stop() must not abort the whole Streamlit script."""
    src = pathlib.Path("app.py").read_text()
    assert "st.stop()" not in src, "st.stop() must not abort the whole app"
    assert "can_generate" in src, "generation must be gated by can_generate"


def test_generation_button_disabled_without_api_key():
    """F-01: the generate button must be disabled when Anthropic lacks an API key."""
    src = pathlib.Path("app.py").read_text()
    assert 'disabled=not can_generate' in src


def test_anthropic_client_has_timeout():
    """F-02: Anthropic LLM client must be constructed with a timeout."""
    src = pathlib.Path("engine.py").read_text()
    assert "anthropic.Anthropic(api_key=cfg.api_key or None, timeout=180)" in src


def test_add_file_rolls_back_on_loader_failure(tmp_path, monkeypatch):
    """F-03: a failing loader must not leave disk/manifest inconsistent."""
    import engine

    kb = engine.KnowledgeBase(str(tmp_path / "kb"))
    # Seed one good chunk so we can verify rollback preserves it.
    kb.chunks = [engine.Chunk(0, "old.txt", "page 1", "old content")]
    kb._save()

    def bad_loader(data):
        raise ValueError("corrupt file")

    monkeypatch.setitem(engine.LOADERS, ".bad", bad_loader)

    try:
        kb.add_file("x.bad", b"garbage")
    except ValueError:
        pass

    # Manifest must still contain only the old chunk.
    sources = kb.sources()
    assert sources == {"old.txt": 1}, sources
    # The failed file must not linger on disk.
    assert not (kb.files_dir / "x.bad").exists()

