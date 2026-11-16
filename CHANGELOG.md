# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).
Until 1.0.0, the major and minor version numbers track `xlsxrb`; patch versions are used for changes in `xlsxrb-adapters` itself.

## [Unreleased]

Initial public release as `0.2.0`, matching the `xlsxrb` `0.2.x` series (`0.1.x` was never published).

### Added
- Drop-in compatibility adapters on top of `xlsxrb` `0.2.x` for `rubyXL`, `caxlsx` (`axlsx`), `roo`, `xsv`, `creek`, `fast_excel`, `write_xlsx`, `xlsxtream`, and `simple_xlsx_reader`.

### Changed
- Set version to `0.2.0` to align major and minor versions with `xlsxrb` `0.2.x`.
- Constrain the `xlsxrb` dependency in `xlsxrb-adapters.gemspec` to `"~> 0.2.0"` (`>= 0.2.0`, `< 0.3`).
- Lower `required_ruby_version` to `>= 3.4.0` to support Ruby 3.4 and 4.0, matching `xlsxrb` `0.2.0`.
