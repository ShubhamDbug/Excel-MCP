"""Entry point: import tool modules (which registers them) and run over stdio."""

from . import tools  # noqa: F401  (importing registers all tools on the app)
from .app import mcp


def main() -> None:
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
