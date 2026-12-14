"""Compatibility entry point; the implementation lives in scripts.profile_csv."""

from scripts.profile_csv import classify, main, profile_csv


if __name__ == "__main__":
    raise SystemExit(main())
