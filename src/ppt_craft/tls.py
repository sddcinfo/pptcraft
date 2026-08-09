"""mkcert-backed local-CA HTTPS for the taskpane host.

Office add-ins require HTTPS, even for sideloaded testing. We use mkcert
because it provisions a per-machine local CA that is trusted by browsers
and by Office desktop hosts (Windows/Mac), so the taskpane loads without
"Not Secure" warnings.

This module is just file-system glue; mkcert itself must already be on
PATH. `sddc ppt cert init` runs `mkcert -install` once and then issues a
SAN cert covering localhost / 127.0.0.1 / gb10.local (extra hosts via
`--san`). Output keypair lands under ~/.local/share/sddc/ppt/tls/.
"""

from __future__ import annotations

import os
import shutil
import socket
import subprocess
from pathlib import Path

from ppt_craft.errors import SddcError

TLS_DIR = Path.home() / ".local" / "share" / "ppt-craft" / "tls"


def default_hosts() -> tuple[str, ...]:
    """Default SAN list for the local-CA cert.

    Covers loopback plus the friendly `gb10.local` mDNS name, and adds
    this machine's own hostname (and its `.local` mDNS alias) so a remote
    browser hitting the box on its LAN name gets a clean cert. Add extra
    hosts/IPs via `--san`.
    """
    hosts = ["localhost", "127.0.0.1", "gb10.local"]
    try:
        host = socket.gethostname()
    except OSError:
        host = ""
    if host and host not in hosts:
        hosts.append(host)
        local = f"{host}.local"
        if local not in hosts:
            hosts.append(local)
    return tuple(hosts)


# Materialised once at import for callers that take the list as a default.
DEFAULT_HOSTS = default_hosts()


def mkcert_path() -> str:
    p = shutil.which("mkcert")
    if p:
        return p
    # Fall back to common install locations so the user doesn't have to
    # munge PATH. Mise's shim dir + per-version install dir + Homebrew.
    candidates = [
        Path.home() / ".local" / "share" / "mise" / "shims" / "mkcert",
        *sorted((Path.home() / ".local" / "share" / "mise" / "installs" / "mkcert").glob("*/mkcert"))[::-1],
        Path("/opt/homebrew/bin/mkcert"),
        Path("/usr/local/bin/mkcert"),
    ]
    for c in candidates:
        if c.exists() and c.is_file():
            return str(c)
    raise SddcError(
        "mkcert not found on PATH. Install via mise or your package manager:\n"
        "  mise use -g mkcert@latest    # OR\n"
        "  apt install mkcert            # OR\n"
        "  brew install mkcert"
    )


def install_local_ca() -> None:
    """Run `mkcert -install` to register the local CA system-wide."""
    subprocess.run([mkcert_path(), "-install"], check=True)


def issue_cert(hosts: tuple[str, ...] = DEFAULT_HOSTS, out_dir: Path = TLS_DIR) -> tuple[Path, Path]:
    """Issue a SAN cert covering `hosts`. Returns `(cert_path, key_path)`."""
    out_dir.mkdir(parents=True, exist_ok=True)
    out_dir.chmod(0o700)
    stem = "+".join(hosts).replace("/", "_")
    cert = out_dir / f"{stem}.pem"
    key = out_dir / f"{stem}-key.pem"
    subprocess.run(
        [mkcert_path(), "-cert-file", str(cert), "-key-file", str(key), *hosts],
        check=True,
    )
    os.chmod(key, 0o600)
    return cert, key


def find_existing_cert(out_dir: Path = TLS_DIR) -> tuple[Path, Path] | None:
    """Return the most-recent non-`-key.pem` pair in `out_dir`, else None."""
    if not out_dir.exists():
        return None
    candidates = [p for p in out_dir.glob("*.pem") if not p.name.endswith("-key.pem")]
    if not candidates:
        return None
    cert = max(candidates, key=lambda p: p.stat().st_mtime)
    key = cert.with_name(cert.stem + "-key.pem")
    if not key.exists():
        return None
    return cert, key
