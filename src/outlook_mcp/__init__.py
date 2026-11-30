"""outlook-ews-mcp package."""

from importlib.metadata import version

__all__ = ["__version__"]

# Single source of truth is the git tag; setuptools-scm stamps it into the
# package metadata at build/install time.
__version__ = version("outlook-ews-mcp")
