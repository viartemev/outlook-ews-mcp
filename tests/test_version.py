from importlib.metadata import version

import outlook_mcp


def test_version_comes_from_package_metadata() -> None:
    # No hand-maintained number anywhere: setuptools-scm stamps it from the git tag.
    assert outlook_mcp.__version__ == version("outlook-ews-mcp")
    assert outlook_mcp.__version__[0].isdigit()
