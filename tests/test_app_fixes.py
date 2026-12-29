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

