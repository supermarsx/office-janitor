---
layout: manual
title: "Build and contribute"
permalink: /development/
searchable: true
---

# Develop and build

## Run the source checkout

~~~powershell
git clone https://github.com/supermarsx/office-janitor.git
cd office-janitor
py .\oj_entry.py --help
~~~

## Contributing & Testing

### Development Setup

```powershell
git clone https://github.com/supermarsx/office-janitor.git
cd office-janitor
python -m venv .venv
.venv\Scripts\activate
pip install -e ".[dev]"
```

### Running Tests

```powershell
# Run all tests
pytest

# With coverage
pytest --cov=src/office_janitor

# Specific test file
pytest tests/test_odt_build.py -v
```

### Code Quality

```powershell
# Format
black .

# Lint
ruff check .

# Type check
mypy src tests

# All checks (PowerShell helper)
.\scripts\lint_format.ps1 -Fix
.\scripts\type_check.ps1
.\scripts\test.ps1
```

### Building

```powershell
# PyInstaller executable
.\scripts\build_pyinstaller.ps1

# Distribution packages
.\scripts\build_dist.ps1
```

### Documentation Style

Use Doxygen-style docstrings:

```python
def my_function(arg: str) -> bool:
    """!
    @brief Short description.
    @details Extended description if needed.
    @param arg Description of parameter.
    @returns Description of return value.
    """
```

---

## License

See [license.md](https://github.com/supermarsx/office-janitor/blob/main/license.md) for licensing information.

For implementation details, see the [architecture specification](https://github.com/supermarsx/office-janitor/blob/main/spec.md).

## Community

[Contributing guide](https://github.com/supermarsx/office-janitor/blob/main/contributing.md) · [Code of conduct](https://github.com/supermarsx/office-janitor/blob/main/code_of_conduct.md) · [Security policy](https://github.com/supermarsx/office-janitor/blob/main/security.md)
