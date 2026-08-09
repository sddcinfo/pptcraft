"""Error type used across ppt-craft. Click-aware so the CLI surfaces it cleanly."""

from __future__ import annotations

import click


class SddcError(click.ClickException):
    """Domain error that prints itself politely to stderr."""

    exit_code = 1

    def format_message(self) -> str:  # pragma: no cover (click-internal)
        return f"ppt-craft: {self.message}"
