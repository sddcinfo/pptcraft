"""ppt-craft CLI.

Entrypoint for `ppt-craft <subcommand>` (also exposed as `sddc ppt`).

Subcommands:
  serve         - boot the FastAPI HTTPS server (taskpane + standalone)
  manifest      - emit the OfficeApp XML for sideloading
  cert init     - provision mkcert local CA + SAN keypair
  themes build  - generate the three baked theme PPTX templates
  themes list   - show which themes are available
  verify-deck   - run validators against an existing PPTX
  explain       - Qwen summary of an existing PPTX
  draft         - backend-only deck authoring (storyline + slide loop)

Qwen backend: defaults to `http://localhost:8010` (a local
OpenAI-compatible vLLM endpoint). Override with `--qwen-url` on any
subcommand that talks to the model.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

import click

DEFAULT_QWEN_URL = os.environ.get("PPT_CRAFT_QWEN_URL", "http://localhost:8010")


@click.group()
@click.version_option(package_name="ppt-craft", prog_name="ppt-craft")
def cli() -> None:
    """Local Claude-style PowerPoint add-in (Qwen3.6 backend)."""


# ── serve ────────────────────────────────────────────────────────────


@cli.command()
@click.option(
    "--host",
    default="127.0.0.1",
    show_default=True,
    help="Bind address. 127.0.0.1 = loopback only; use 0.0.0.0 for LAN exposure.",
)
@click.option("--port", default=3030, show_default=True, type=int)
@click.option(
    "--cert",
    "cert_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="HTTPS certificate (defaults to mkcert-issued if present).",
)
@click.option(
    "--key",
    "key_path",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    default=None,
    help="HTTPS private key.",
)
@click.option("--http", "force_http", is_flag=True, help="Skip HTTPS even if a cert is available. Loopback only.")
@click.option("--token", "auth_token", default=None, help="Bearer token (default: persisted; printed at boot).")
@click.option("--rotate-token", is_flag=True, help="Mint a fresh token instead of reusing the persisted one.")
@click.option(
    "--qwen-url",
    default=DEFAULT_QWEN_URL,
    show_default=True,
    help="Local Qwen backend URL (OpenAI-compatible vLLM endpoint).",
)
def serve(
    host: str,
    port: int,
    cert_path: Path | None,
    key_path: Path | None,
    force_http: bool,
    auth_token: str | None,
    rotate_token: bool,
    qwen_url: str,
) -> None:
    """Boot the ppt-craft server.

    DX: If neither --cert/--key are passed and no mkcert keypair is found
    under ~/.local/share/ppt-craft/tls/, falls back to HTTP on loopback so
    the browser app demos immediately. HTTPS is required for:
      - LAN exposure (--host 0.0.0.0)
      - the Office.js taskpane (PowerPoint requires HTTPS)
    Run `ppt-craft cert init` to upgrade to HTTPS.
    """
    from ppt_craft import server, tls

    if not force_http and (cert_path is None or key_path is None):
        existing = tls.find_existing_cert()
        if existing is not None:
            cert_path, key_path = existing

    using_https = (cert_path is not None and key_path is not None) and not force_http

    if not using_https and host == "0.0.0.0":
        raise click.ClickException(
            "refusing to expose HTTP on 0.0.0.0 - generate a cert first (`ppt-craft cert init`) or stay on 127.0.0.1."
        )
    if not using_https and host not in ("127.0.0.1", "localhost"):
        click.echo(
            f"WARNING: serving HTTP on {host} (no cert). The Office.js "
            "taskpane will refuse to load. Browser app over loopback works.",
            err=True,
        )
    if host == "0.0.0.0":
        click.echo("WARNING: binding 0.0.0.0 - anyone on the LAN can reach this server.", err=True)

    server.serve(
        host=host,
        port=port,
        ssl_certfile=cert_path if using_https else None,
        ssl_keyfile=key_path if using_https else None,
        auth_token=auth_token or os.environ.get("PPT_CRAFT_TOKEN") or os.environ.get("SDDC_PPT_TOKEN"),
        rotate_token=rotate_token,
        qwen_url=qwen_url,
    )


# ── manifest ─────────────────────────────────────────────────────────


@cli.command()
@click.option("--host", default="gb10.local", show_default=True, help="Hostname the manifest's URLs will point at.")
@click.option("--port", default=3030, show_default=True, type=int)
@click.option(
    "--out",
    "out_path",
    type=click.Path(dir_okay=False, path_type=Path),
    default=None,
    help="Write to this path (default: stdout).",
)
def manifest(host: str, port: int, out_path: Path | None) -> None:
    """Emit the OfficeApp manifest XML."""
    from ppt_craft import manifest as manifest_mod

    xml = manifest_mod.render_manifest(host=host, port=port)
    if out_path is None:
        click.echo(xml)
    else:
        out_path.write_text(xml)
        click.echo(f"wrote {out_path}")


# ── cert ─────────────────────────────────────────────────────────────


@cli.group()
def cert() -> None:
    """HTTPS certificate management (mkcert-backed)."""


@cert.command(name="init")
@click.option("--san", multiple=True, help="Extra hostnames to include in the SAN cert.")
def cert_init(san: tuple[str, ...]) -> None:
    """Install local CA (once) and issue the taskpane keypair."""
    from ppt_craft import tls

    click.echo("installing mkcert local CA (system trust store)...")
    tls.install_local_ca()
    hosts = tls.DEFAULT_HOSTS + tuple(san)
    cert_path, key_path = tls.issue_cert(hosts=hosts)
    click.echo(f"cert: {cert_path}")
    click.echo(f"key:  {key_path}")
    click.echo("(re-run with --san to extend coverage)")


# ── themes ──────────────────────────────────────────────────────────


@cli.group()
def themes() -> None:
    """Theme template management."""


@themes.command(name="list")
def themes_list() -> None:
    """List available baked themes."""
    from ppt_craft.themes import list_themes

    for name, ok, info in list_themes():
        marker = "✓" if ok else "·"
        click.echo(f"  {marker} {name:<14} {info}")


@themes.command(name="build")
@click.option("--theme", "theme_filter", default=None, help="Build only this theme (corporate/dark-tech/minimal).")
def themes_build(theme_filter: str | None) -> None:
    """(Re)generate the baked theme .pptx templates."""
    from ppt_craft.themes import build_all, build_one

    if theme_filter:
        path, info = build_one(theme_filter)
        click.echo(f"built {theme_filter}: {path} ({info})")
    else:
        for name, path, info in build_all():
            click.echo(f"built {name}: {path} ({info})")


# ── verify-deck ─────────────────────────────────────────────────────


@cli.command(name="verify-deck")
@click.argument("path", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option("--json", "json_mode", is_flag=True)
def verify_deck(path: Path, json_mode: bool) -> None:
    """Run geometry/contrast/placeholder validators against PATH."""
    from ppt_craft.ooxml.validate import validate_pptx

    issues = validate_pptx(path)
    if json_mode:
        click.echo(json.dumps([i.__dict__ for i in issues], indent=2))
    else:
        if not issues:
            click.echo("ok: zero issues")
            return
        for issue in issues:
            click.echo(f"  [{issue.code}] slide={issue.slide_id} shape={issue.shape_id}: {issue.message}")
        raise click.exceptions.Exit(1)


# ── explain ─────────────────────────────────────────────────────────


@cli.command()
@click.argument("path", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option("--qwen-url", default=DEFAULT_QWEN_URL, show_default=True)
def explain(path: Path, qwen_url: str) -> None:
    """Plain-English Qwen summary of an existing PPTX."""
    from ppt_craft.engine import explain_deck

    click.echo(explain_deck(path, qwen_url=qwen_url))


# ── draft ─────────────────────────────────────────────────────────────


@cli.command()
@click.option("--intent", required=True, help="Natural-language brief for the deck.")
@click.option(
    "--theme", default="corporate", show_default=True, type=click.Choice(["corporate", "dark-tech", "minimal"])
)
@click.option("--audience", default=None)
@click.option("--slides", "slide_count", default=8, show_default=True, type=int)
@click.option("--storyline-only", is_flag=True, help="Stop after Phase A (slide outlines).")
@click.option("--stream", is_flag=True, help="Print Qwen tokens to stderr as they generate.")
@click.option(
    "--reasoning/--no-reasoning", default=True, show_default=True, help="Toggle Qwen thinking mode for the first pass."
)
@click.option("--qwen-url", default=DEFAULT_QWEN_URL, show_default=True)
@click.option("--json", "json_mode", is_flag=True)
def draft(
    intent: str,
    theme: str,
    audience: str | None,
    slide_count: int,
    storyline_only: bool,
    stream: bool,
    reasoning: bool,
    qwen_url: str,
    json_mode: bool,
) -> None:
    """Generate a deck end-to-end via local Qwen (no PowerPoint host needed)."""
    from ppt_craft.engine import run_draft

    # Tokens go to stderr so a --json stdout stays clean and parseable.
    on_token = (lambda t: click.echo(t, nl=False, err=True)) if stream else None
    result = run_draft(
        intent=intent,
        theme=theme,
        audience=audience,
        slide_count=slide_count,
        storyline_only=storyline_only,
        qwen_url=qwen_url,
        reasoning=reasoning,
        on_token=on_token,
    )
    if json_mode:
        click.echo(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        click.echo(f"deck: {result['deck_id']}")
        click.echo(f"  storyline: {len(result.get('storyline', []))} slide(s)")
        click.echo(f"  pptx: {result.get('pptx_path', '(storyline-only)')}")


if __name__ == "__main__":
    cli()
