# Contributing to allmarkdown

Thanks for your interest in contributing! This document explains how to set up
the project and submit changes.

## Getting started

```bash
git clone https://github.com/wangxwlt/allmarkdown.git
cd allmarkdown
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -e ".[test]"
```

Requires Python 3.11 or later.

## Running the tests

```bash
pytest
```

or, for verbose output:

```bash
pytest -v
```

Please make sure all tests pass before submitting a pull request.

## Code style

Linting uses `ruff`, configured in `pyproject.toml`:

```bash
ruff check allmarkdown tests
```

Please:

- Keep comments in English.
- Match the style of the surrounding code.
- Keep changes minimal and focused on a single concern.

## Reporting issues

Before opening an issue, please:

1. Search existing issues to avoid duplicates.
2. Include the following information:
   - Your Python version and operating system.
   - The `allmarkdown` version (`allmarkdown --help` or `pip show allmarkdown`).
   - The input file format (docx / pdf / xlsx / xls / txt).
   - The exact command or code you ran.
   - The expected vs. actual output (a small excerpt is enough).

Please do not upload confidential documents. If a sample file is needed to
reproduce the issue, reduce it to the smallest file that still triggers the
problem.

## Submitting changes

1. Create a branch off `main`.
2. Make your changes, add tests if applicable.
3. Run `ruff check allmarkdown tests` and `pytest` locally.
4. Push your branch and open a pull request with a clear description of what
   changed and why.

## License

By contributing, you agree that your contributions will be licensed under the
[AGPL-3.0](LICENSE) license of this project.