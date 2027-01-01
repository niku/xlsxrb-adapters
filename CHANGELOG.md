# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).
Until 1.0.0, the major and minor version numbers track `xlsxrb`; patch versions are used for changes in `xlsxrb-adapters` itself.

## [0.5.0] - 2027-01-01

### Changed
- Set version to `0.5.0` to align major and minor versions with `xlsxrb` `0.5.x`.
- Constrain the `xlsxrb` dependency in `xlsxrb-adapters.gemspec` to `"~> 0.5.0"` (`>= 0.5.0`, `< 0.6`).
- Support `xlsxrb` `0.5.0` breaking changes across adapters:
  - Convert the words, flags, and numbers that the original gems accept, such as `"greaterThan"`, `0`, and `"1.5"`, into the Symbols, `true` and `false`, and numbers that `xlsxrb` takes. The adapters accept the same values as before.
  - Leave out a merge of a single cell and a frozen pane without a row or a column, which `xlsxrb` refuses and which change nothing in Excel.
  - Use `Xlsxrb.format_value` in `Roo` and `differential_format` for the `:dxf` option of `WriteXLSX`.
- The Hashes of `RubyXL::Worksheet#sheet_views`, `#sheet_format_pr`, and `#sheet_properties`, which have the keys of `xlsxrb`, take only the values that `xlsxrb` takes, such as `true` in place of `1`.
- `Caxlsx`, `WriteXLSX`, and `RubyXL` raise `ArgumentError` for a word that Excel does not know, such as an unknown `imeMode`, when the workbook is converted.
- Refresh the `README.md` / `docs/BENCHMARK.md` measurements for `xlsxrb` `0.5.0`.

### Fixed
- `Caxlsx` and `RubyXL`: a flag given as `0`, `"0"`, or `"false"` is off. It was written as on.
- `WriteXLSX`: write `"group"` as the minimum or the maximum of a sparkline as the type of its axis, and the tab ratio as an integer.
- `WriteXLSX#conditional_formatting`:
  - Accept the types `date`, `time`, `text`, and `formula`, the periods of more than one word such as `last 7 days`, `<>`, `1` and `0` for `:stop_if_true`, a cell given by its row and its column, and several ranges such as `"B3:K6,B8:K11"`. They raised `ArgumentError`, and only the first of several ranges was used.
  - Write the types and the values of color scales and data bars, `:bar_only`, `:icons`, `:icons_only`, and `:reverse_icons`, the formula of a time period, and the rank of 10 that `top` and `bottom` have without a value. Quote a text that is compared with cells.
  - Write the border, the number format, the strikethrough, the kind of underline, and the fill pattern of a format, and leave out the font size, which Excel does not take in a rule.
  - `3_symbols` are the symbols without a circle.
- `WriteXLSX#data_validation`:
  - Accept a single cell, `any value`, `whole number`, `whole`, `text length`, `<>`, `:show_input`, `:show_error`, and `:other_cells`. A single cell raised `ArgumentError`.
  - Convert dates and times, and ignore blank cells and show the messages unless an option turns it off, as `write_xlsx` does.
- `WriteXLSX`: accept `set_page_view`, the options and the images of `set_header` and `set_footer`, the types of `set_custom_property`, and a `String` as a row height, a font size, or a number of pages, which raised errors. Add `set_pagebreak_view` and `paper=`. A row without a height of its own, or with a height of 0, keeps the standard height.
- `RubyXL.from_xlsxrb`: a date of a workbook that does not hold its style, such as one from `Roo` or `Xsv`, is a `DateTime` with a date format. It was the text of the date.
- `RubyXL`: write the serial number of a date and time as the nearest number, so that a present-day time is read back within a microsecond. It was off by up to 1.2 microseconds.
- `Xsv`: `#to_xlsxrb` takes a date whose serial number has a part of a day.

## [0.4.0] - 2026-12-30

### Changed
- Set version to `0.4.0` to align major and minor versions with `xlsxrb` `0.4.x`.
- Constrain the `xlsxrb` dependency in `xlsxrb-adapters.gemspec` to `"~> 0.4.0"` (`>= 0.4.0`, `< 0.5`).
- Support `xlsxrb` `0.4.0` breaking changes across adapters:
  - Adopt renamed style keys (`cell_formats`, `differential_formats`, `number_formats`, `number_format_id`, `size`, `vertical_align`, `pattern_type`, `foreground_color`, `background_color`), `calculation_properties`, `sheet_calculation_properties`, `selections`, `evaluation_error`, and the conditional format keys `differential_format_id`, `standard_deviation`, and `formulas`.
  - Pass scales, data bars, icon sets, tables, hyperlinks, chart axes, and legends in the shape of the `xlsxrb` value objects.
  - Close `StreamingPackage` through `Xlsxrb::StreamWriter#close` instead of a copy of it.
- A date in a cell without a date format is still written as its serial number, as `rubyXL`, `caxlsx`, and `fast_excel` do; `xlsxrb` `0.4.0` gives such a cell a date format.
- `RubyXL` still returns the text rotation and the `_xlfn.` prefix of newer functions as they are in the file, as `rubyXL` does.
- Objects returned by `#to_xlsxrb` and `Chart#to_chart_options` have the `xlsxrb` `0.4.0` names.
- Run the tests on Ruby 4.1 as well, and move the Dev Container to it. `Gemfile.lock` has `nokogiri` `1.20.0`, whose precompiled gems support Ruby 4.1.
- Refresh the `README.md` / `docs/BENCHMARK.md` measurements for `xlsxrb` `0.4.0` on Ruby 4.1.0.

### Fixed
- `Caxlsx`: write the cell references of chart series, the direction of bar charts, the columns and style flags of tables, and the targets of hyperlinks. Accept `caxlsx` option names and `ColorScale`, `DataBar`, and `IconSet` objects in `StreamingWorksheet#add_conditional_formatting`.
- `WriteXLSX`: accept `:header` columns in `add_table` and write the header cells, translate the table options (`:style`, `:banded_rows`, `:total_row`, `:header_row`, `:autofilter`, and so on), and no longer raise for a chart with `set_legend`.
- `WriteXLSX` and `FastExcel`: write the position of `split_panes` in the units of the original gems. `FastExcel` had the two directions swapped.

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
