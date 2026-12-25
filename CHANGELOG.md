# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).
Until 1.0.0, the major and minor version numbers track `xlsxrb`; patch versions are used for changes in `xlsxrb-adapters` itself.

## [0.3.0] - 2026-12-25

### Changed
- Set version to `0.3.0` to align major and minor versions with `xlsxrb` `0.3.x`.
- Constrain the `xlsxrb` dependency in `xlsxrb-adapters.gemspec` to `"~> 0.3.0"` (`>= 0.3.0`, `< 0.4`).
- Support `xlsxrb` `0.3.0` breaking changes across adapters:
  - Pass workbook and worksheet metadata (`core_properties`, `app_properties`, `custom_properties`, `workbook_properties`, `workbook_view`, `calc_properties`, `workbook_protection`, `merged_cells`, `auto_filter`, `page_margins`, `page_setup`, `print_options`, `header_footer`, `sheet_protection`, `sheet_view`, `freeze_pane`, `split_pane`, `selection`, `images`, `tables`, `filter_columns`, `sort_state`, `pivot_tables`, `header_footer_images`) as first-class keyword arguments instead of `unmapped_data[:facade]`.
  - Split `WorkbookProperties`, `WorkbookView` (`active_sheet_index`, `first_sheet_index`, `show_sheet_tabs`, `tab_ratio`), and `CalcProperties` (`full_calc_on_load`), and use `wb.first_sheet_index` instead of `wb.first_sheet`.
  - Pass `workbook_view:` and `calc_properties:` in `CaxlsxStreamWriter#close`.
  - Adopt renamed attributes and value objects: `DimensionBounds#max_row`/`#max_column`, `Cell#number_format`, `SheetView#show_row_column_headers`, `Font#size`/`#vertical_align`, `ConditionalFormat#formulas` (flattened without `:rules`/`:format_id`), positive `allow_*` flags and `legacy_password_hash` on `SheetProtection`, `Elements::Color` for `tab_color`, `Elements::RichTextRun#font` as `Elements::Font`, `Elements::BorderSide`, chart series `:categories`/`:values`, and flat `SheetProperties` outline/page setup options.
  - Normalize OOXML enum inputs to canonical `snake_case` `Symbol`s (and stringify RubyXL enum/style fields where required for RubyXL compatibility).
  - Use `Xlsxrb.date_to_serial` for plain `Date` values instead of `Xlsxrb.time_to_serial`.
  - Avoid mutating deeply frozen objects returned by `xlsxrb` `0.3.0`.
- Support `rubyXL` `3.5.0` compatibility: raise `ArgumentError` instead of `RuntimeError` for invalid indices, shift options, color codes, and font sizes, and add `CalculationChain` / `CalculationChainCell` handling in `Cell#remove_formula`.
- Update peer gem baselines in `Gemfile.lock`, runners, and benchmarks (`roo` `4.0.0`, `rubyXL` `3.5.0`, `fast_excel` `0.6.1`, `write_xlsx` `1.15.7`) and refresh `README.md` / `docs/BENCHMARK.md` measurements for `xlsxrb` `0.3.0`.

## [0.2.0] - 2026-12-25

Initial public release as `0.2.0`, matching the `xlsxrb` `0.2.x` series (`0.1.x` was never published).

### Added
- Drop-in compatibility adapters on top of `xlsxrb` `0.2.x` for `rubyXL`, `caxlsx` (`axlsx`), `roo`, `xsv`, `creek`, `fast_excel`, `write_xlsx`, `xlsxtream`, and `simple_xlsx_reader`.

### Changed
- Set version to `0.2.0` to align major and minor versions with `xlsxrb` `0.2.x`.
- Constrain the `xlsxrb` dependency in `xlsxrb-adapters.gemspec` to `"~> 0.2.6"` (`>= 0.2.6`, `< 0.3`).
- Lower `required_ruby_version` to `>= 3.4.0` to support Ruby 3.4 and 4.0, matching `xlsxrb` `0.2.0`.
- Support `xlsxrb` `0.2.6` APIs and deprecations across adapters: column `end_index`/`best_fit`/`collapsed`, row `collapsed`, shared formula attributes, `StreamWriter::WorksheetProxy` streaming calls, `Xlsxrb::Colors.to_hex`, and `hide_drop_down`.
