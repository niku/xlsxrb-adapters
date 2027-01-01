# frozen_string_literal: true

require "test_helper"

# Parsing a file, editing it and writing it back must keep what was not edited,
# as a template-based export with rubyXL does.
class XlsxrbAdaptersRubyXLRoundTripTest < Test::Unit::TestCase
  def write_template(path)
    Xlsxrb.write(path) do |w|
      w.sheet("Template") do |s|
        s.sheet_format(default_row_height: 21.0)
        s.row(%w[202502 202503])
        s.conditional_format("A1:B1", type: :cell_is, operator: :greater_than, formulas: ["15"], priority: 1)
      end
    end
  end

  def test_text_that_looks_like_a_number_stays_text
    with_tempfile do |path|
      write_template(path)

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal %w[202502 202503], wb["Template"][0].cells.map(&:value)
      assert_equal %w[202502 202503], ::RubyXL::Parser.parse(path)["Template"][0].cells.map(&:value)

      wb.write(path)
      assert_equal %w[202502 202503], ::RubyXL::Parser.parse(path)["Template"][0].cells.map(&:value)
    end
  end

  def test_sheet_state_is_read_and_written_in_rubyxl_form
    with_tempfile do |path|
      source = ::RubyXL::Workbook.new
      source[0].sheet_name = "Visible"
      source.add_worksheet("Hidden").state = "hidden"
      source.write(path)

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_nil wb["Visible"].state
      assert_equal "hidden", wb["Hidden"].state

      wb["Visible"].state = "hidden"
      wb["Hidden"].state = nil
      wb.write(path)
      official = ::RubyXL::Parser.parse(path)
      assert_equal "hidden", official["Visible"].state
      assert_nil official["Hidden"].state
    end
  end

  def test_conditional_formatting_and_sheet_format_can_be_copied_to_another_sheet
    with_tempfile do |path|
      write_template(path)

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      template = wb["Template"]
      copy = wb.add_worksheet("Copy")
      copy.conditional_formatting = template.conditional_formatting.dup
      copy.sheet_format_pr = template.sheet_format_pr
      wb.write(path)

      official = ::RubyXL::Parser.parse(path)["Copy"]
      assert_equal(["A1:B1"], official.conditional_formatting.map { |cf| cf.sqref.to_s })
      assert_in_delta 21.0, official.sheet_format_pr.default_row_height, 1e-6
    end
  end

  def test_active_tab_and_full_calc_on_load_are_written
    with_tempfile do |path|
      write_template(path)

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      wb.add_worksheet("Second")
      wb.book_views.first.active_tab = 1
      wb.calc_pr.full_calc_on_load = true
      wb.company = "Example"
      wb.write(path)

      official = ::RubyXL::Parser.parse(path)
      assert_equal 1, official.book_views.first.active_tab
      assert_equal true, official.calc_pr.full_calc_on_load
      assert_equal "Example", official.company

      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 1, reparsed.book_views.first.active_tab
      assert_equal true, reparsed.calc_pr.full_calc_on_load
    end
  end

  def test_sheet_views_can_be_dropped
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.sheet("A") do |s|
          s.sheet_view(zoom_scale: 150)
          s.row(["a"])
        end
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 150, wb["A"].sheet_views[:zoom_scale].to_i
      wb["A"].sheet_views = nil
      wb.write(path)

      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_nil reparsed["A"].sheet_views[:zoom_scale]
    end
  end

  def test_data_validation_object_and_hash_access
    ws = Xlsxrb::Adapters::RubyXL::Worksheet.new
    ws.data_validations = [{ type: "list", sqref: "A1:A10", formula1: '"Option1,Option2"' }]
    val = ws.data_validations.first

    # Object-style access
    assert_equal "list", val.type
    assert_equal "A1:A10", val.sqref
    assert_equal '"Option1,Option2"', val.formula1

    # Hash-style access
    assert_equal "list", val[:type]
    assert_equal "A1:A10", val[:sqref]

    # Modification via setter
    val.type = "whole"
    assert_equal "whole", val.type
    assert_equal "whole", val[:type]
  end

  def test_round_trip_preserves_merged_cells_and_defined_names
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.sheet("Sheet1") do |s|
          s.row(%w[A1 B1])
          s.row(%w[A2 B2])
          s.merge("A1:B1")
        end
        w.defined_name("MyRange", "Sheet1!$A$1:$B$1", scope: "Sheet1", hidden: false)
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 1, wb[0].merged_cells.size
      assert_equal "A1:B1", wb[0].merged_cells.first.ref.to_s
      assert_equal 1, wb.defined_names.size
      assert_equal "MyRange", wb.defined_names.first.name
      assert_equal 0, wb.defined_names.first.local_sheet_id
      assert_equal false, wb.defined_names.first.hidden

      # Write and verify reparsed
      wb.write(path)
      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 1, reparsed[0].merged_cells.size
      assert_equal "A1:B1", reparsed[0].merged_cells.first.ref.to_s
      assert_equal 1, reparsed.defined_names.size
      assert_equal "MyRange", reparsed.defined_names.first.name
    end
  end

  def test_column_ranges_min_max_preservation_roundtrip
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.sheet("Cols") do |s|
          s.column(0, width: 18.5)
          s.row([10])
        end
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      ws = wb[0]
      cr = ws.cols.first
      cr.min = 1
      cr.max = 5
      cr.width = 18.5
      wb.write(path)

      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      re_cr = reparsed[0].cols.first
      assert_equal 1, re_cr.min
      assert_equal 5, re_cr.max
      assert_in_delta 18.5, re_cr.width, 0.1
    end
  end

  def test_data_validation_show_drop_down_and_ime_mode_roundtrip
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::RubyXL::Workbook.new
      ws = wb[0]
      ws.sheet_name = "DVTest"
      ws.add_cell(0, 0, "Test")
      ws.data_validations = [
        {
          type: "list",
          sqref: "A1:A10",
          formula1: '"Yes,No"',
          show_drop_down: true,
          ime_mode: "hiragana"
        }
      ]
      wb.write(path)

      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      dv = reparsed[0].data_validations.first
      assert_equal true, dv.show_drop_down
      assert_equal "hiragana", dv.ime_mode
    end
  end

  def test_dxf_preservation_roundtrip
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.sheet("CF") do |s|
          s.row([10, 20])
          s.conditional_format("A1:B1", type: :cell_is, operator: :greater_than, formulas: ["15"], priority: 1, fill_color: "FFBFBFBF")
        end
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 1, wb.stylesheet.dxfs.size
      wb.write(path)

      re_styles = Xlsxrb::Ooxml::StylesParser.parse(Xlsxrb::Ooxml::ZipReader.open(path) { |z| z.read_entry("xl/styles.xml") })
      assert_equal 1, re_styles.differential_formats.size
    end
  end

  def test_code_name_and_sheet_pr_roundtrip
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.code_name = "WorkbookVBA"
        w.sheet("Sheet1", code_name: "WorksheetVBA") do |s|
          s.tab_color = "FF00AA"
          s.fit_to_page = true
          s.row(["Hello"])
        end
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal "WorkbookVBA", wb.workbook_properties.code_name
      ws = wb["Sheet1"]
      assert_equal "WorksheetVBA", ws.sheet_pr.code_name
      assert_equal "FFFF00AA", ws.sheet_pr.tab_color
      assert_equal true, ws.sheet_pr.page_set_up_pr.fit_to_page

      # Modify and write back
      ws.sheet_pr.code_name = "ModifiedSheetVBA"
      wb.workbook_properties.code_name = "ModifiedWbVBA"
      wb.write(path)

      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal "ModifiedWbVBA", reparsed.workbook_properties.code_name
      assert_equal "ModifiedSheetVBA", reparsed["Sheet1"].sheet_pr.code_name
      assert_equal "FFFF00AA", reparsed["Sheet1"].sheet_pr.tab_color
      assert_equal true, reparsed["Sheet1"].sheet_pr.page_set_up_pr.fit_to_page
    end
  end

  def test_ignored_errors_roundtrip
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.sheet("Sheet1") do |s|
          s.row(["0123"])
          s.ignored_error("A1:C10", number_stored_as_text: true)
        end
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 1, wb["Sheet1"].ignored_errors.size
      assert_equal "A1:C10", wb["Sheet1"].ignored_errors.first.to_h[:sqref]
      assert_equal true, wb["Sheet1"].ignored_errors.first.to_h[:number_stored_as_text]

      wb["Sheet1"].ignored_errors << { sqref: "D1:D5", eval_error: true }
      wb.write(path)

      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 2, reparsed["Sheet1"].ignored_errors.size
    end
  end

  def test_workbook_views_roundtrip
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.tab_ratio = 600
        w.show_sheet_tabs = true
        w.sheet("First") { |s| s.row([1]) }
        w.sheet("Second", active: true) { |s| s.row([2]) }
        w.first_sheet = 0
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      view = wb.book_views.first
      assert_equal 1, view.active_tab
      assert_equal 600, view.tab_ratio
      assert_equal 0, view.first_sheet
      assert_equal true, view.show_sheet_tabs

      view.tab_ratio = 700
      wb.write(path)

      reparsed = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      assert_equal 1, reparsed.book_views.first.active_tab
      assert_equal 700, reparsed.book_views.first.tab_ratio
    end
  end

  def test_non_finite_float_raises_argument_error
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::RubyXL::Workbook.new
      ws = wb[0]
      ws.add_cell(0, 0, Float::INFINITY)
      assert_raises(ArgumentError) do
        wb.write(path)
      end
    end

    with_tempfile do |path|
      wb = Xlsxrb::Adapters::RubyXL::Workbook.new
      ws = wb[0]
      ws.add_cell(0, 0, Float::NAN)
      assert_raises(ArgumentError) do
        wb.write(path)
      end
    end
  end

  def test_column_and_row_outline_collapsed_roundtrip
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.sheet("Outline") do |s|
          s.column(0, width: 15, outline_level: 1, collapsed: true)
          s.row(["Row1"], outline_level: 1, collapsed: true)
        end
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      cr = wb[0].cols.first
      assert_equal 1, cr.outline_level
      assert_equal true, cr.collapsed
      assert_equal 1, wb[0][0].outline_level
      assert_equal true, wb[0][0].collapsed?

      wb.write(path)

      reloaded = Xlsxrb.load(path).sheet(0)
      assert_equal 1, reloaded.columns.first.outline_level
      assert_equal true, reloaded.columns.first.collapsed?
      assert_equal 1, reloaded.rows.first.outline_level
      assert_equal true, reloaded.rows.first.collapsed?

      official = ::RubyXL::Parser.parse(path)[0]
      assert_equal 1, official.cols.first.outline_level
      assert_equal true, official.cols.first.collapsed
      assert_equal 1, official[0].outline_level
      assert_equal true, official[0].collapsed
    end
  end

  def test_shared_formulas_roundtrip
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.sheet("Shared") do |s|
          s.row([1, 10, Xlsxrb.shared_formula("B1*2", ref: "C1:C2", shared_index: 0, cached_value: 20)])
          s.row([2, 20, Xlsxrb.shared_formula(shared_index: 0, cached_value: 40)])
        end
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      master = wb[0][0][2].formula
      slave = wb[0][1][2].formula
      assert_equal "B1*2", master.expression
      assert_equal :shared, master.type
      assert_equal "C1:C2", master.ref
      assert_equal 0, master.shared_index
      assert_equal "B2*2", slave.expression
      assert_equal :shared, slave.type
      assert_nil slave.ref
      assert_equal 0, slave.shared_index

      wb.write(path)

      reloaded = Xlsxrb.load(path).sheet(0)
      re_master = reloaded.rows[0].cells[2].formula
      re_slave = reloaded.rows[1].cells[2].formula
      assert_equal "B1*2", re_master.expression
      assert_equal :shared, re_master.type
      assert_equal "C1:C2", re_master.ref
      assert_equal 0, re_master.shared_index
      assert_equal "B2*2", re_slave.expression
      assert_equal :shared, re_slave.type
      assert_nil re_slave.ref
      assert_equal 0, re_slave.shared_index
    end
  end

  def test_dates_without_a_date_format_stay_serial_numbers
    with_tempfile do |path|
      formats = [::RubyXL, Xlsxrb::Adapters::RubyXL].map do |mod|
        wb = mod::Workbook.new
        wb[0].add_cell(0, 0, Date.new(2026, 1, 15))
        wb.write(path)
        Zip::File.open(path) { |zip| zip.read("xl/styles.xml")[%r{<cellXfs.*?</cellXfs>}m].scan(/numFmtId="(\d+)"/) }
      end
      assert_equal [["0"]], formats[0]
      assert_equal formats[0], formats[1]
    end
  end

  def test_newer_functions_have_the_prefix_of_the_file
    with_tempfile do |path|
      Xlsxrb.write(path) { |w| w.sheet("S") { |s| s.row([1, Xlsxrb.formula("XLOOKUP(1,A1:A1,A1:A1)", cached_value: 1)]) } }

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      expected = ::RubyXL::Parser.parse(path)[0][0][1].formula.expression
      assert_equal expected, wb[0][0][1].formula.expression

      wb.write(path)
      assert_equal expected, ::RubyXL::Parser.parse(path)[0][0][1].formula.expression
    end
  end

  def test_text_rotation_is_read_in_the_units_of_the_file
    with_tempfile do |path|
      Xlsxrb.write(path) do |w|
        w.style(:down, alignment: { text_rotation: -45 })
        w.sheet("S") { |s| s.row(["x"], cell_styles: [:down]) }
      end
      assert_equal ::RubyXL::Parser.parse(path)[0][0][0].text_rotation, Xlsxrb::Adapters::RubyXL::Parser.parse(path)[0][0][0].text_rotation
    end
  end

  def test_words_and_flags_of_the_file_are_taken
    wb = Xlsxrb::Adapters::RubyXL::Workbook.new
    ws = wb[0]
    ws.add_cell(0, 0, 1)
    ws.data_validations = [{ type: "textLength", operator: "notBetween", sqref: "A1", formula1: "1", formula2: "2", allow_blank: 0, error_style: "warning" }]
    ws.data_validations << { type: "list", sqref: "B1", formula1: '"a,b"' }
    ws.conditional_formatting = [{ sqref: "A1:A5", type: "aboveAverage", above_average: 0, stop_if_true: "1", priority: 1 }]
    assert_equal "notBetween", ws.data_validations.first.operator

    sheet = Xlsxrb.load(StringIO.new(wb.stream.string)).sheet(0)
    first, second = sheet.data_validations.map(&:to_h)
    assert_equal %i[text_length not_between warning], first.values_at(:type, :operator, :error_style)
    assert_equal false, first.fetch(:allow_blank, false)
    assert_equal :list, second[:type]
    format = sheet.conditional_formats.first.to_h
    assert_equal [:above_average, false, true], format.values_at(:type, :above_average, :stop_if_true)
  end

  def test_a_file_with_a_pane_and_a_merge_that_do_nothing
    with_tempfile do |path|
      Xlsxrb.write(path) { |w| w.sheet("S") { |s| s.row([1, 2]) } }
      Zip::File.open(path) do |zip|
        xml = zip.read("xl/worksheets/sheet1.xml").sub(%r{<sheetViews>.*?</sheetViews>}m, "")
        xml = xml.sub("<sheetData>", '<sheetViews><sheetView workbookViewId="0"><pane state="frozen" topLeftCell="A1"/></sheetView></sheetViews><sheetData>')
        xml = xml.sub("</sheetData>", '</sheetData><mergeCells count="1"><mergeCell ref="A1"/></mergeCells>')
        zip.get_output_stream("xl/worksheets/sheet1.xml") { |io| io.write(xml) }
      end

      wb = Xlsxrb::Adapters::RubyXL::Parser.parse(path)
      sheet = Xlsxrb.load(StringIO.new(wb.stream.string)).sheet(0)
      assert_nil sheet.freeze_pane
      assert_equal [], sheet.merged_cells.to_a
      assert_equal 2, sheet.rows.first.cells[1].value
    end
  end

  def test_dates_of_a_workbook_without_their_style
    cells = [Date.new(2026, 1, 2), Time.utc(2026, 1, 2, 3, 4, 5), 5].each_with_index.map { |value, index| Xlsxrb::Elements::Cell.new(row_index: 0, column_index: index, value: value) }
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: cells)])
    wb = Xlsxrb::Adapters::RubyXL::Workbook.from_xlsxrb(Xlsxrb::Elements::Workbook.new(sheets: [sheet]))
    assert_equal [DateTime.new(2026, 1, 2), DateTime.new(2026, 1, 2, 3, 4, 5), 5], wb[0][0].cells.map(&:value)

    written = Xlsxrb.load(StringIO.new(wb.stream.string)).sheet(0).rows.first.cells
    assert_equal Date.new(2026, 1, 2), written[0].typed_value
    assert_equal 5, written[2].typed_value
  end
end
