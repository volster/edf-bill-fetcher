"""Read the project's published guides for the in-app Help viewer.

The viewer shows the same Markdown files published in the repository's
``docs/`` folder and the root ``README.md`` — there is no separate copy to
keep in sync by hand. A source checkout reads them directly; a frozen build
reads the copy ``ci_build.py`` bundles from this module's ``HELP_TOPICS``.
"""

from __future__ import annotations

import sys
from importlib.resources import files
from pathlib import Path

# (key, menu/list heading, path relative to the repository root). Order is
# display order. Keep this the single list of which guides ship in the app
# and under what heading — ci_build.py bundles exactly these for frozen
# builds, and nothing else needs to change to add or drop a topic.
HELP_TOPICS: tuple[tuple[str, str, str], ...] = (
    ("quick_start", "Quick start", "README.md"),
    ("user_guide", "Using and reviewing evidence", "docs/USER_GUIDE.md"),
    ("outputs", "Understanding your outputs", "docs/OUTPUTS.md"),
    ("rebilling", "Rebilling and claim review", "docs/REBILLING_LEDGER.md"),
    ("configuration", "Configuration", "docs/CONFIGURATION.md"),
    ("troubleshooting", "Troubleshooting", "docs/TROUBLESHOOTING.md"),
    ("macos", "Opening on macOS", "docs/MACOS.md"),
    ("cli", "Command-line usage", "docs/CLI.md"),
)
_TOPIC_PATHS = {key: relative for key, _heading, relative in HELP_TOPICS}
#: Map a topic's bundled filename back to its key, for in-viewer doc links.
FILENAME_TOPICS = {Path(relative).name: key for key, _heading, relative in HELP_TOPICS}


def read_help_topic(key: str) -> str:
    """Return one guide's Markdown, from the source tree or the bundled copy."""
    relative = _TOPIC_PATHS.get(key)
    if relative is None:
        return "*This topic is not available.*"
    if getattr(sys, "frozen", False):
        try:
            return (
                files("edf_bill_fetcher.data")
                .joinpath("help")
                .joinpath(Path(relative).name)
                .read_text(encoding="utf-8")
            )
        except OSError:
            return "*This topic could not be loaded from the packaged build.*"
    root = Path(__file__).resolve().parents[2]
    try:
        return (root / relative).read_text(encoding="utf-8")
    except OSError:
        return "*This topic could not be found in the source checkout.*"
