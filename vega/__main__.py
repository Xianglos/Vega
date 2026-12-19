"""Small command-line help entry point for an installed Vega package."""

from __future__ import annotations

import argparse

from vega import __version__


def main() -> None:
    """Print package and configuration-location information."""
    parser = argparse.ArgumentParser(
        prog="vega-info",
        description="Show information about the Vega Excel add-in Python package.",
    )
    parser.parse_args()
    print(f"Vega {__version__}")
    print("Vega is started from the Vega Excel toolbar, not from this command.")
    print("Set VEGA_CONFIG to an absolute JSON configuration path, or create config/vega.json.")


if __name__ == "__main__":
    main()
