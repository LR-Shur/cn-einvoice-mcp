"""Module entry point for ``python -m cn_einvoice_mcp``."""

from __future__ import annotations

from cn_einvoice_mcp.server import main

if __name__ == "__main__":
    raise SystemExit(main())
