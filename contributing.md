# Contributing to Office Janitor

Bug reports, docs corrections, and narrowly scoped patches are welcome. This is a maintainer-led project: [@supermarsx](https://github.com/supermarsx) has the final say on direction and what merges. A working patch doesn't have to become a feature the project carries forever. You're free to fork under the [MIT license](license.md).

## Start with the problem

- **Found a bug?** Check [existing issues](https://github.com/supermarsx/office-janitor/issues). Include the Office Janitor and Windows versions, Office edition and install type, what you ran, and what you expected. Redact logs, product keys, account information, and identifying paths. Report sensitive problems through the [security policy](security.md).
- **Small fix?** Open a focused pull request against `main`. No issue required for a typo or similarly small correction.
- **Bigger change?** Open an issue first, especially for new removal or registry rules, dependencies, broad refactors, installer changes, or package publishing. Explain the problem and the smallest fix you see. An open issue isn't an approval or a delivery promise.

## Before opening a pull request

1. Keep unrelated formatting and dependency changes out. Target Python 3.9+ and keep runtime code standard-library-only. See the [architecture and safety rules](spec.md).
2. Explain what you changed and how you checked it. Add a regression test for behavior changes where practical; prefer fixtures, dry runs, and isolated Windows VMs over changing Office on a real workstation.
3. Follow the [build and test guide](https://supermarsx.github.io/office-janitor/development/). Run `python -m pytest`, `python -m black --check src tests oj_entry.py`, `python -m ruff check src tests oj_entry.py`, and `python -m mypy src tests`. Say which checks you couldn't run. For installer changes, include install, launch, upgrade when applicable, and uninstall evidence.
4. Don't commit private logs, real product keys, Office media, or generated release binaries. Submit only material you can contribute under the project's [MIT license](license.md).

Review is about correctness, fit, and maintenance cost, not who submitted the patch. Keep interactions in line with the [code of conduct](code_of_conduct.md).
