"""Clickable terminal output (OSC 8 hyperlinks) for CLI/Docker startup messages."""

from __future__ import annotations

import sys


def terminal_link(url: str, text: str | None = None) -> str:
    """Wrap *url* as an OSC 8 hyperlink when stdout looks like an interactive terminal.

    A terminal that does not understand OSC 8 still shows *text* unharmed: the
    escape sequences carry no visible characters of their own. Piped/redirected
    output (``isatty()`` false) gets plain text, since most consumers of that
    output are not going to interpret the escape codes either.
    """
    text = text or url
    if not sys.stdout.isatty():
        return text
    return f"\x1b]8;;{url}\x1b\\{text}\x1b]8;;\x1b\\"
