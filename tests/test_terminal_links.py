"""OSC 8 terminal hyperlink formatting for CLI/Docker startup messages."""

from edf_bill_fetcher.helpers.terminal import terminal_link


def test_terminal_link_wraps_url_in_osc8_escape_codes_on_a_tty(monkeypatch):
    monkeypatch.setattr("sys.stdout.isatty", lambda: True)
    assert terminal_link("http://127.0.0.1:8000") == (
        "\x1b]8;;http://127.0.0.1:8000\x1b\\http://127.0.0.1:8000\x1b]8;;\x1b\\"
    )


def test_terminal_link_uses_separate_display_text_on_a_tty(monkeypatch):
    monkeypatch.setattr("sys.stdout.isatty", lambda: True)
    assert terminal_link("http://127.0.0.1:8000", "Open the workspace") == (
        "\x1b]8;;http://127.0.0.1:8000\x1b\\Open the workspace\x1b]8;;\x1b\\"
    )


def test_terminal_link_falls_back_to_plain_text_when_not_a_tty(monkeypatch):
    monkeypatch.setattr("sys.stdout.isatty", lambda: False)
    assert terminal_link("http://127.0.0.1:8000") == "http://127.0.0.1:8000"
