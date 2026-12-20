"""Launch the same authenticated web application from source or a container."""

from __future__ import annotations

import argparse
import getpass
import os
import socket
from pathlib import Path

_DEFAULT_PORT = 8000
_DEFAULT_PORT_ATTEMPTS = 21


def _free_port(host: str, start_port: int, attempts: int = _DEFAULT_PORT_ATTEMPTS) -> int:
    """Return the first free TCP port at or after start_port, probed on host.

    A probe bind can't be atomic with the server's own bind, but it's the
    only way to tell before uvicorn tries. Only the unspecified default
    port is ever substituted this way; an explicitly chosen port is not.
    """
    family = socket.AF_INET6 if ":" in host else socket.AF_INET
    for port in range(start_port, start_port + attempts):
        with socket.socket(family, socket.SOCK_STREAM) as probe:
            probe.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                probe.bind((host, port))
            except OSError:
                continue
            return port
    raise OSError(
        f"No free TCP port found from {start_port} to {start_port + attempts - 1} on {host}"
    )


def main(argv: list[str] | None = None) -> None:
    """Capture server settings before importing optional HTTP dependencies."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--data", default=os.environ.get("EDF_WEB_DATA", "web-data"))
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument(
        "--port",
        type=int,
        default=None,
        help=f"Default: the first free port at or after {_DEFAULT_PORT}",
    )
    parser.add_argument(
        "--database-url", help="PostgreSQL/SQLite URL; defaults to EDF_DATABASE_URL or local SQLite"
    )
    parser.add_argument(
        "--init-user",
        help="Create a named account and exit; password is prompted or read from EDF_WEB_PASSWORD",
    )
    parser.add_argument("--source-root", action="append", default=[], metavar="NAME=PATH")
    parser.add_argument(
        "--reset-password",
        metavar="NAME",
        help="Reset an existing account's password and revoke its sessions",
    )
    parser.add_argument(
        "--secure-cookie",
        action="store_true",
        help="Require HTTPS for session cookies behind a local TLS proxy",
    )
    options = parser.parse_args(argv)
    try:
        import uvicorn

        from edf_bill_fetcher.web.api import create_app
        from edf_bill_fetcher.web.storage import Store
    except ImportError as error:
        parser.error(f"Install the web extra first: pip install '.[web,msg]' ({error})")
    store = Store(options.data, options.database_url)
    store.import_sqlite()
    if options.reset_password:
        from edf_bill_fetcher.web.accounts import username

        user = next(
            (
                user
                for user in store.accounts.users()
                if user["username"] == username(options.reset_password)
            ),
            None,
        )
        if user is None:
            parser.error("Account not found")
        store.accounts.credentials(
            user["id"],
            user["username"],
            os.environ.get("EDF_WEB_PASSWORD") or getpass.getpass("New password: "),
            reset=True,
        )
        store.engine.dispose()
        return
    if options.init_user:
        store.user(
            options.init_user,
            os.environ.get("EDF_WEB_PASSWORD") or getpass.getpass("New password: "),
        )
        store.engine.dispose()
        return
    store.engine.dispose()
    roots = {}
    for specification in options.source_root:
        name, separator, path = specification.partition("=")
        if not separator or not name or name in roots or not Path(path).is_dir():
            parser.error("Source roots must be unique NAME=PATH pairs pointing to existing folders")
        roots[name] = str(Path(path).resolve())
    try:
        application = create_app(
            options.data,
            roots=roots,
            secure_cookie=options.secure_cookie,
            database_url=options.database_url,
        )
    except ValueError as error:
        parser.error(str(error))
    from edf_bill_fetcher.helpers.terminal import terminal_link

    if options.port is None:
        try:
            port = _free_port(options.host, _DEFAULT_PORT)
        except OSError as error:
            parser.error(str(error))
    else:
        port = options.port
    # Both "0.0.0.0"/"::" comparisons below only format a message about
    # whatever host the user explicitly passed via --host (default is
    # 127.0.0.1, not all-interfaces); this is display logic, not the
    # bind call itself (see uvicorn.run(host=...) below).
    display_host = "localhost" if options.host in ("0.0.0.0", "::") else options.host  # nosec B104
    url = f"http://{display_host}:{port}"
    if options.port is None and port != _DEFAULT_PORT:
        print(
            f"Port {_DEFAULT_PORT} was already in use; serving the browser workspace at {terminal_link(url)} instead"
        )
    else:
        print(f"Serving the browser workspace at {terminal_link(url)}")
    if options.host in ("0.0.0.0", "::"):  # nosec B104
        print(f"(bound to {options.host}; also reachable at this machine's LAN address)")
    uvicorn.run(
        application,
        host=options.host,
        port=port,
        workers=1,
        proxy_headers=False,
    )


if __name__ == "__main__":
    main()
