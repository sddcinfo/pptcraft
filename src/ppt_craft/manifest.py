"""OfficeApp manifest emitter.

Renders templates/manifest.xml.j2 with one stable per-install UUID. The UUID
is persisted under ~/.local/share/ppt-craft/install.id so re-emitting the
manifest produces a byte-identical Id (PowerPoint pins state to the
manifest Id; rotating it would force re-sideloading).
"""

from __future__ import annotations

import uuid
from pathlib import Path

from jinja2 import Environment, FileSystemLoader, select_autoescape

from ppt_craft import __version__ as PPT_VERSION

INSTALL_DIR = Path.home() / ".local" / "share" / "ppt-craft"
INSTALL_ID_PATH = INSTALL_DIR / "install.id"
TEMPLATES_DIR = Path(__file__).parent / "templates"


def get_or_create_install_id() -> str:
    """Return the persisted UUID, creating one on first call."""
    INSTALL_DIR.mkdir(parents=True, exist_ok=True)
    INSTALL_DIR.chmod(0o700)
    if INSTALL_ID_PATH.exists():
        return INSTALL_ID_PATH.read_text().strip()
    new_id = str(uuid.uuid4())
    INSTALL_ID_PATH.write_text(new_id + "\n")
    INSTALL_ID_PATH.chmod(0o600)
    return new_id


def render_manifest(*, host: str, port: int, scheme: str = "https", install_id: str | None = None) -> str:
    """Render the OfficeApp XML for `https://host:port`."""
    base_url = f"{scheme}://{host}:{port}"
    env = Environment(
        loader=FileSystemLoader(str(TEMPLATES_DIR)),
        autoescape=select_autoescape(["xml"]),
    )
    tmpl = env.get_template("manifest.xml.j2")
    return tmpl.render(
        manifest_id=install_id or get_or_create_install_id(),
        version=PPT_VERSION,
        base_url=base_url,
    )
