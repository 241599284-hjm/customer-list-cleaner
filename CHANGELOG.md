# Changelog

All notable changes to this project are documented here. The format is
based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and
this project adheres to [Semantic Versioning](https://semver.org/).

## [0.1.0] - 2026-12-23

### Added

- Initial release: clean a messy customer CSV export into a formatted
  Excel workbook (`Cleaned Customers` + `Cleaning Report` sheets).
- Whitespace trimming and repeated-space collapsing; name/company/city
  casing normalization; state codes uppercased; emails lowercased.
- Placeholder values (`N/A`, `unknown`, `-`, ...) treated as missing.
- US phone normalization to `+1-XXX-XXX-XXXX`, including numbers with
  extensions (`ext. 214`).
- Duplicate removal by email, then by name + phone; blank rows dropped
  and counted; problem rows flagged in a `Data Issues` column and
  highlighted instead of being silently deleted.
- Header aliases for common export spellings (`Email Address`,
  `Phone Number`, ...) and a clear error when required columns are
  missing.
- Command-line interface with optional input/output paths and
  `--version`.
- Bundled fictional sample data (`sample_data/customers_raw.csv`)
  demonstrating the dirty-data shapes above.
- Pytest test suite under `tests/`.
- Windows `.exe` packaging via PyInstaller (`clean_customers.spec`,
  `build_exe.bat`, GitHub Actions workflow).
