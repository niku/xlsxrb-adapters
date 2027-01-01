# frozen_string_literal: true

require "test_helper"

class XlsxrbAdaptersCaxlsxFeaturesTest < Test::Unit::TestCase
  def test_merged_cells
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Merged")
    ws.add_row(["Header 1", "Header 2", "Header 3"])
    ws.add_row(["Data 1", "Data 2", "Data 3"])

    ws.merge_cells "A1:C1"
    assert_equal 1, ws.merged_cells.size
    assert_equal "A1:C1", ws.merged_cells.first

    # Multiple merges
    ws.merge_cells "A2:B2"
    assert_equal 2, ws.merged_cells.size
    assert_equal ["A1:C1", "A2:B2"], ws.merged_cells
  end

  def test_auto_filter
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Filtered")
    ws.add_row(%w[Name Department Salary])
    ws.add_row(["Alice", "Engineering", 120_000])
    ws.add_row(["Bob", "Marketing", 90_000])

    ws.auto_filter = "A1:C3"
    assert_equal "A1:C3", ws.auto_filter.range

    ws.auto_filter.add_column(1, :filters, filter_val: ["Engineering"])

    assert_equal 1, ws.auto_filter.columns.size
    assert_equal 1, ws.auto_filter.columns.first.col_id
  end

  def test_page_setup_and_margins
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "PageSetup")

    ws.page_setup.orientation = :landscape
    ws.page_setup.paper_size = 9 # A4
    ws.page_setup.fit_to_width = 1
    ws.page_setup.fit_to_height = 0

    assert_equal :landscape, ws.page_setup.orientation
    assert_equal 9, ws.page_setup.paper_size
    assert_equal 1, ws.page_setup.fit_to_width
    assert_equal 0, ws.page_setup.fit_to_height

    ws.page_margins.left = 1.0
    ws.page_margins.right = 1.0
    ws.page_margins.top = 1.2
    ws.page_margins.bottom = 1.2

    assert_in_delta 1.0, ws.page_margins.left, 0.001
    assert_in_delta 1.2, ws.page_margins.top, 0.001
  end

  def test_sheet_views_and_panes
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "FreezePanes")
    ws.add_row(["Header 1", "Header 2"])
    10.times { |i| ws.add_row(["Val #{i}", i * 10]) }

    ws.sheet_view.pane do |pane|
      pane.top_left_cell = "A2"
      pane.state = :frozen
      pane.y_split = 1
      pane.active_pane = :bottom_left
    end

    pane = ws.sheet_view.pane
    refute_nil pane
    assert_equal "A2", pane.top_left_cell
    assert_equal "frozen", pane.state
    assert_equal 1, pane.y_split
    assert_equal "bottomLeft", pane.active_pane
  end

  def test_sheet_views_selection_and_tab_selected
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "SelectedSheet")
    ws.sheet_view.tab_selected = true
    ws.sheet_view.add_selection(:bottom_right, active_cell: "B2", sqref: "B2:C3")

    with_tempfile do |path|
      pkg.serialize(path)
      wb = Xlsxrb.load(path)
      sheet = wb.sheets.first
      assert_equal true, sheet.sheet_view.to_h[:tab_selected]
      assert_equal({ active_cell: "B2", sqref: "B2:C3", pane: :bottom_right }, sheet.selections.first.to_h)
    end
  end

  def test_sheet_view_with_a_selection_per_pane
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Panes")
    ws.add_row(%w[a b c])
    ws.sheet_view.add_selection(:top_right, active_cell: "B1", sqref: "B1")
    ws.sheet_view.add_selection(:bottom_right, active_cell: "C3", sqref: "C3:D4")

    with_tempfile do |path|
      pkg.serialize(path)
      xml = Xlsxrb::Ooxml::ZipReader.open(path).read_entry("xl/worksheets/sheet1.xml")
      assert_includes xml, '<selection pane="topRight" activeCell="B1" sqref="B1"/>'
      assert_includes xml, '<selection pane="bottomRight" activeCell="C3" sqref="C3:D4"/>'
    end
  end

  def test_data_validation_show_drop_down_and_ime_mode
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "DataValidation")
    ws.add_data_validation("A1:A10", {
                             type: :list,
                             formula1: '"Option1,Option2"',
                             showDropDown: true,
                             imeMode: "hiragana"
                           })

    with_tempfile do |path|
      pkg.serialize(path)
      wb = Xlsxrb.load(path)
      sheet = wb.sheets.first
      dv = sheet.data_validations.first
      assert_equal true, dv.hide_drop_down?
      assert_equal :hiragana, dv.to_h[:ime_mode]
    end
  end

  def test_sheet_protection
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Protected")

    ws.sheet_protection.password = "secure_pwd"
    ws.sheet_protection.sheet = true
    ws.sheet_protection.objects = true
    ws.sheet_protection.scenarios = true
    ws.sheet_protection.format_cells = false

    assert ws.sheet_protection.sheet
    assert ws.sheet_protection.objects
    assert ws.sheet_protection.scenarios
    refute ws.sheet_protection.format_cells
    refute_nil ws.sheet_protection.password
  end

  def test_comments
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Comments")
    ws.add_row(["Data with comment"])

    comment = ws.add_comment(ref: "A1", text: "Check this figure", author: "Reviewer")
    assert_equal 1, ws.comments.size
    assert_equal "A1", comment.ref
    assert_equal "Check this figure", comment.text
    assert_equal "Reviewer", comment.author
  end

  def test_data_validation
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Validation")
    ws.add_row([10])

    ws.add_data_validation(
      "A1:A10",
      type: :whole,
      operator: :between,
      formula1: "1",
      formula2: "100",
      showErrorMessage: true,
      errorTitle: "Input Error",
      error: "Value must be between 1 and 100"
    )

    assert_equal 1, ws.data_validations.size
    dv = ws.data_validations.first
    assert_equal "A1:A10", dv.sqref
    assert_equal :whole, dv.type
    assert_equal :between, dv.operator
  end

  def test_conditional_formatting
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "CondFormat")
    ws.add_row([50])
    ws.add_row([150])

    dxf_id = ws.workbook.styles.add_style(type: :dxf, b: true, fg_color: "FF0000")

    ws.add_conditional_formatting(
      "A1:A2",
      type: :cellIs,
      operator: :greaterThan,
      formula: "100",
      dxfId: dxf_id,
      priority: 1
    )

    assert_equal 1, ws.conditional_formattings.size
    cf = ws.conditional_formattings.first
    assert_equal "A1:A2", cf.sqref
    assert_equal 1, cf.rules.size
    rule = cf.rules.first
    assert_equal :cellIs, rule.type
    assert_equal :greaterThan, rule.operator
    assert_equal dxf_id, rule.dxfId
  end

  def test_tables
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "TableSheet")
    ws.add_row(%w[Product Qty Price])
    ws.add_row(["Keyboard", 2, 50.0])
    ws.add_row(["Mouse", 5, 25.0])

    table = ws.add_table("A1:C3", name: "ProductTable", style_info: { name: "TableStyleLight1" })
    assert_equal 1, ws.tables.size
    assert_equal "ProductTable", table.name
    assert_equal "A1:C3", table.ref
    assert_equal "TableStyleLight1", table.style_info.name
  end

  def test_pivot_tables
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "DataSheet")
    ws.add_row(%w[Year Quarter Revenue])
    ws.add_row(["2025", "Q1", 10_000])
    ws.add_row(["2025", "Q2", 15_000])
    ws.add_row(["2026", "Q1", 20_000])

    pivot_ws = pkg.workbook.add_worksheet(name: "PivotSheet")
    pt = pivot_ws.add_pivot_table("A3:D10", "DataSheet!A1:C4") do |pivot|
      pivot.rows = ["Year"]
      pivot.columns = ["Quarter"]
      pivot.data = [{ ref: "Revenue", subtotal: "sum" }]
    end

    assert_equal 1, pivot_ws.pivot_tables.size
    assert_equal "DataSheet!A1:C4", pt.range
    assert_equal ["Year"], pt.rows
    assert_equal ["Quarter"], pt.columns
  end

  def test_charts_creation_and_series
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "ChartSheet")
    ws.add_row(%w[Quarter Revenue])
    ws.add_row(["Q1", 100])
    ws.add_row(["Q2", 150])
    ws.add_row(["Q3", 200])

    # BarChart
    chart = ws.add_chart(Xlsxrb::Adapters::Caxlsx::BarChart, title: "Quarterly Revenue", start_at: [0, 5], end_at: [5, 20])
    chart.add_series(data: ws["B2:B4"], titles: ws["A2:A4"], title: "Rev")

    assert_instance_of Xlsxrb::Adapters::Caxlsx::BarChart, chart
    assert_equal "Quarterly Revenue", chart.title.text
    assert_equal 1, chart.series.size
    assert_equal 1, ws.drawing.charts.size

    # LineChart
    line_chart = ws.add_chart(Xlsxrb::Adapters::Caxlsx::LineChart, title: "Trend", start_at: [6, 5], end_at: [11, 20])
    line_chart.add_series(data: ws["B2:B4"])
    assert_instance_of Xlsxrb::Adapters::Caxlsx::LineChart, line_chart
    assert_equal 2, ws.drawing.charts.size

    # PieChart
    pie_chart = ws.add_chart(Xlsxrb::Adapters::Caxlsx::PieChart, title: "Share", start_at: [0, 22], end_at: [5, 37])
    pie_chart.add_series(data: ws["B2:B4"], labels: ws["A2:A4"])
    assert_instance_of Xlsxrb::Adapters::Caxlsx::PieChart, pie_chart
    assert_equal 3, ws.drawing.charts.size

    # Verify chart serialization
    stream = pkg.to_stream
    refute_nil stream
    assert stream.size.positive?
  end

  def test_hyperlinks
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Links")
    ws.add_row(["Visit Web", "Documentation"])

    ws.add_hyperlink(location: "https://github.com", ref: "A1")
    ws.add_hyperlink(location: "https://example.org", ref: "B1", display: "Docs")

    assert_equal 2, ws.hyperlinks.size
    assert_equal "https://github.com", ws.hyperlinks[0].location
    assert_equal "A1", ws.hyperlinks[0].ref
    assert_equal "Docs", ws.hyperlinks[1].display
  end

  def test_full_features_serialization_to_stream
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Complete")
    ws.add_row(%w[Name Value])
    ws.add_row(["A", 10])
    ws.add_row(["B", 20])

    ws.merge_cells "A4:B4"
    ws.auto_filter = "A1:B3"
    ws.add_comment(ref: "A2", text: "Sample note", author: "Author")
    ws.add_hyperlink(location: "https://example.com", ref: "A1")

    stream = pkg.to_stream
    assert_instance_of StringIO, stream
    assert stream.size.positive?

    # Ensure it can be written to disk and is a valid zip
    with_tempfile do |path|
      assert pkg.serialize(path)
      assert File.exist?(path)
      assert File.size(path).positive?
    end
  end

  def test_rich_text_roundtrip_with_rich_text_run
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "RichTextSheet")

    rt = Xlsxrb::Adapters::Caxlsx::RichText.new
    rt.add_run("Normal ")
    rt.add_run("Bold", b: true, sz: 14, color: "FF0000")
    rt.add_run(" Italic", i: true)

    ws.add_row([rt])

    xlsxrb_wb = pkg.to_xlsxrb
    xlsxrb_sheet = xlsxrb_wb.sheet("RichTextSheet")
    cell_val = xlsxrb_sheet.rows[0].cells[0].value
    assert_instance_of Xlsxrb::Elements::RichText, cell_val
    assert_equal 3, cell_val.runs.size
    assert_instance_of Xlsxrb::Elements::RichTextRun, cell_val.runs[0]
    assert_equal "Normal ", cell_val.runs[0].text
    assert_nil cell_val.runs[0].font
    assert_instance_of Xlsxrb::Elements::RichTextRun, cell_val.runs[1]
    assert_equal "Bold", cell_val.runs[1].text
    assert_instance_of Xlsxrb::Elements::Font, cell_val.runs[1].font
    assert_equal true, cell_val.runs[1].font.bold?
    assert_equal 14.0, cell_val.runs[1].font.size
    assert_equal "FFFF0000", cell_val.runs[1].font.color.rgb
    assert_equal "Normal Bold Italic", cell_val.to_s

    # Verify serialization and reading via xlsxrb
    with_tempfile do |path|
      assert pkg.serialize(path)
      read_wb = Xlsxrb.load(path)
      read_cell = read_wb.sheet(0).rows[0].cells[0]
      assert_instance_of Xlsxrb::Elements::RichText, read_cell.value
      assert_equal "Normal Bold Italic", read_cell.value.to_s
    end
  end

  def test_date1904_calendar_system
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    pkg.workbook.date1904 = true
    ws = pkg.workbook.add_worksheet(name: "Dates")
    test_date = Date.new(2026, 9, 27)
    ws.add_row([test_date])

    xlsxrb_wb = pkg.to_xlsxrb
    assert xlsxrb_wb.date1904?
    assert_equal true, xlsxrb_wb.workbook_properties.date1904?

    with_tempfile do |path|
      assert pkg.serialize(path)
      read_wb = Xlsxrb.load(path)
      assert read_wb.date1904?
    end
  end

  def test_first_class_conditional_formatting_and_data_validations
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "ValidationSheet")
    ws.add_row([10, 20, "Active"])

    ws.add_conditional_formatting("A1:A10", { type: :cellIs, operator: :greaterThan, formula: "15" })
    ws.add_data_validation("C1:C10", { type: :list, formula1: '"Active,Inactive"', allow_blank: true })

    xlsxrb_wb = pkg.to_xlsxrb
    xlsxrb_sheet = xlsxrb_wb.sheet(0)

    # First-class DOM assertions on Worksheet
    assert_equal 1, xlsxrb_sheet.conditional_formats.size
    assert_equal "A1:A10", xlsxrb_sheet.conditional_formats.first.to_h[:sqref]
    assert_equal :cell_is, xlsxrb_sheet.conditional_formats.first.to_h[:type]

    assert_equal 1, xlsxrb_sheet.data_validations.size
    assert_equal "C1:C10", xlsxrb_sheet.data_validations.first.to_h[:sqref]
    assert_equal :list, xlsxrb_sheet.data_validations.first.to_h[:type]

    # Verify serialization and reading via xlsxrb
    with_tempfile do |path|
      assert pkg.serialize(path)
      read_wb = Xlsxrb.load(path)
      assert_equal 1, read_wb.sheet(0).conditional_formats.size
      assert_equal "A1:A10", read_wb.sheet(0).conditional_formats.first.to_h[:sqref]
      assert_equal 1, read_wb.sheet(0).data_validations.size
      assert_equal "C1:C10", read_wb.sheet(0).data_validations.first.to_h[:sqref]
    end
  end

  def test_sheet_properties_code_name_tab_color_and_fit_to_page
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "PropsSheet")
    ws.sheet_pr.code_name = "SheetPrVBA"
    ws.sheet_pr.tab_color = "FF00AA"
    ws.page_setup.fit_to(width: 1, height: 1)
    ws.add_row(["Sample"])

    with_tempfile do |path|
      assert pkg.serialize(path)
      read_wb = Xlsxrb.load(path)
      sheet = read_wb.sheet(0)
      assert_equal "SheetPrVBA", sheet.code_name
      assert_equal "FFFF00AA", sheet.tab_color.rgb
      assert_equal true, sheet.fit_to_page?
    end
  end

  def test_workbook_views_properties
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    pkg.workbook.add_view(tab_ratio: 650, first_sheet: 0, show_sheet_tabs: true)
    ws1 = pkg.workbook.add_worksheet(name: "W1")
    ws2 = pkg.workbook.add_worksheet(name: "W2")
    ws1.add_row([1])
    ws2.add_row([2])

    with_tempfile do |path|
      assert pkg.serialize(path)
      read_wb = Xlsxrb.load(path)
      assert_equal 650, read_wb.tab_ratio
      assert_equal 0, read_wb.first_sheet_index
      assert_equal true, read_wb.show_sheet_tabs?
    end
  end

  def test_rich_text_run_size_property_and_from_xlsxrb
    run = Xlsxrb::Adapters::Caxlsx::RichTextRun.new("Hello", size: 18)
    assert_equal 18, run.sz
    assert_equal 18, run.size
    run.size = 20
    assert_equal 20, run.sz

    # from_xlsxrb with size: key
    imported = Xlsxrb::Adapters::Caxlsx::RichTextRun.from_xlsxrb(text: "Imported", font: { size: 15, bold: true })
    assert_equal "Imported", imported.value
    assert_equal 15, imported.sz
    assert_equal 15, imported.size
  end

  def test_non_finite_float_raises_argument_error
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Inf")
    ws.add_row([Float::INFINITY], types: [:float])

    with_tempfile do |path|
      assert_raises(ArgumentError) do
        pkg.serialize(path)
      end
    end

    pkg_nan = Xlsxrb::Adapters::Caxlsx::Package.new
    ws_nan = pkg_nan.workbook.add_worksheet(name: "NaN")
    ws_nan.add_row([Float::NAN], types: [:float])

    with_tempfile do |path|
      assert_raises(ArgumentError) do
        pkg_nan.serialize(path)
      end
    end
  end

  def test_sanitize_sheet_name
    assert_equal "My_Sheet_Name", Xlsxrb::Adapters::Caxlsx.sanitize_sheet_name("My[Sheet]Name")
    assert_equal "Sheet-Name", Xlsxrb::Adapters::Caxlsx.sanitize_sheet_name("Sheet/Name", replace_char: "-")
    long_name = "A" * 50
    assert_equal 31, Xlsxrb::Adapters::Caxlsx.sanitize_sheet_name(long_name).length
  end

  def test_workbook_sheet_names
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    pkg.workbook.add_worksheet(name: "First")
    pkg.workbook.add_worksheet(name: "Second")
    assert_equal %w[First Second], pkg.workbook.sheet_names
  end

  def test_font_vert_align
    font = Xlsxrb::Adapters::Caxlsx::Font.new(vert_align: :superscript)
    assert_equal :superscript, font.vertAlign
    assert_equal :superscript, font.vert_align
    assert_includes font.to_xml_string, '<vertAlign val="superscript"/>'
    assert_equal :superscript, font.to_xlsxrb_hash[:vertical_align]

    font.vert_align = :subscript
    assert_equal :subscript, font.vertAlign
    assert_includes font.to_xml_string, '<vertAlign val="subscript"/>'
    assert_equal :subscript, font.to_xlsxrb_hash[:vertical_align]

    assert_raises(ArgumentError) do
      font.vert_align = :invalid_align
    end
  end

  def test_outline_properties_and_column_grouping
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "OutlineCols")
    ws.sheet_pr.outline_pr.summary_below = false
    ws.sheet_pr.outline_pr.summary_right = false
    ws.sheet_view.show_outline_symbols = true
    ws.add_row(%w[Header1 Header2])
    ws.column_info.first.outline_level = 2
    ws.column_info.first.collapsed = true

    ewb = pkg.workbook.to_xlsxrb
    sheet = ewb.sheets.first
    assert_equal false, sheet.sheet_properties.summary_below?
    assert_equal false, sheet.sheet_properties.summary_right?
    assert_equal true, sheet.sheet_view.to_h[:show_outline_symbols]
    assert_equal 2, sheet.columns.first.outline_level
    assert_equal true, sheet.columns.first.collapsed?
  end

  def test_column_best_fit_and_collapsed_roundtrip
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Cols")
    ws.add_row(%w[Alpha Beta])
    ws.column_widths(12, nil)
    ws.column_info[0].collapsed = true
    ws.column_info[0].outline_level = 1

    ewb = pkg.workbook.to_xlsxrb
    col = ewb.sheets.first.columns.first
    assert_equal true, col.best_fit?
    assert_equal true, col.collapsed?
    assert_equal 1, col.outline_level

    with_tempfile do |path|
      assert pkg.serialize(path)
      reloaded = Xlsxrb.load(path).sheet(0).columns.first
      assert_equal true, reloaded.best_fit?
      assert_equal true, reloaded.collapsed?
      assert_equal 1, reloaded.outline_level
    end
  end

  def test_tables_preservation
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "Tables")
    ws.add_row(%w[Col1 Col2])
    ws.add_row([10, 20])
    ws.add_table "A1:B2", name: "SummaryTable"

    ewb = pkg.workbook.to_xlsxrb
    assert_equal 1, ewb.sheets.first.tables.size
    tbl = ewb.sheets.first.tables.first
    assert_equal "SummaryTable", tbl.to_h[:name]
    assert_equal "A1:B2", tbl.to_h[:ref]
  end

  def test_charts_refer_to_the_cells_of_their_series
    with_tempfile do |path|
      pkg = Xlsxrb::Adapters::Caxlsx::Package.new
      pkg.workbook.add_worksheet(name: "D") do |ws|
        ws.add_row %w[Name Amount]
        ws.add_row ["a", 1]
        ws.add_row ["b", 2]
        ws.add_chart(Xlsxrb::Adapters::Caxlsx::BarChart, bar_dir: :col) do |c|
          c.add_series data: ws["B2:B3"], labels: ws["A2:A3"], title: ws["B1"]
        end
        ws.add_chart(Xlsxrb::Adapters::Caxlsx::BarChart) { |c| c.add_series data: ws["B2:B3"], title: "Literal" }
      end
      pkg.serialize(path)

      columns, bars = Xlsxrb.load(path).sheet(0).charts
      assert_equal :column, columns.bar_direction
      series = columns.series.first.to_h
      assert_equal "'D'!$A$2:$A$3", series[:categories]
      assert_equal "'D'!$B$2:$B$3", series[:values]
      assert_equal "Amount", series[:name]
      assert_equal :bar, bars.bar_direction
      assert_equal "Literal", bars.series.first.name
    end
  end

  def test_tables_hyperlinks_and_split_panes_match_caxlsx
    with_tempfile do |path|
      parts = [[::Axlsx::Package, ::Axlsx], [Xlsxrb::Adapters::Caxlsx::Package, Xlsxrb::Adapters::Caxlsx]].map do |klass, _|
        pkg = klass.new
        pkg.workbook.add_worksheet(name: "D") do |ws|
          ws.add_row %w[Name Amount]
          ws.add_row ["a", 1]
          ws.add_table "A1:B2", name: "Tbl", style_info: { name: "TableStyleMedium23", show_row_stripes: true }
          ws.add_hyperlink location: "https://example.com/a", ref: "A2"
          ws.add_hyperlink location: "'D'!B2", ref: "B2", target: :sheet
          ws.sheet_view.pane do |pane|
            pane.state = :split
            pane.x_split = 2000
            pane.y_split = 1000
          end
        end
        pkg.serialize(path)
        Zip::File.open(path) do |zip|
          sheet = zip.read("xl/worksheets/sheet1.xml")
          table = zip.read("xl/tables/table1.xml")
          [table.scan(/<tableColumn [^>]*name="([^"]+)"/), table[/showRowStripes="\d"/], sheet.scan(/[xy]Split="\d+"/).sort,
           sheet.scan(/<hyperlink [^>]*>/).map { |tag| [tag[/ ref="[^"]*"/], tag[/ location="[^"]*"/]] },
           zip.read("xl/worksheets/_rels/sheet1.xml.rels")[/Target="(https[^"]*)"/, 1]]
        end
      end
      assert_equal [["Name"], ["Amount"]], parts[0][0]
      assert_equal parts[0], parts[1]
    end
  end

  def test_flags_take_the_spellings_of_caxlsx
    with_tempfile do |path|
      { 0 => false, "false" => false, 1 => true, "true" => true }.each do |given, flag|
        pkg = Xlsxrb::Adapters::Caxlsx::Package.new
        pkg.workbook.add_worksheet(name: "S") do |ws|
          ws.add_row [1, 2]
          ws.sheet_view.show_grid_lines = given
          ws.sheet_protection.format_cells = given
          ws.add_data_validation("A1", type: :list, formula1: "1,2", allowBlank: given, hideDropDown: given)
          ws.add_conditional_formatting("A1:A2", type: :aboveAverage, aboveAverage: given, stopIfTrue: given, priority: 1)
        end
        pkg.serialize(path)

        sheet = Xlsxrb.load(path).sheet(0)
        assert_equal flag, sheet.sheet_view.to_h.fetch(:show_grid_lines, true), given.inspect
        assert_equal flag, sheet.data_validations.first.to_h.fetch(:allow_blank, false), given.inspect
        assert_equal flag, sheet.data_validations.first.to_h.fetch(:hide_drop_down, false), given.inspect
        assert_equal flag, sheet.conditional_formats.first.to_h.fetch(:stop_if_true, false), given.inspect
        assert_equal flag, sheet.conditional_formats.first.to_h.fetch(:above_average, true), given.inspect
        xml = Zip::File.open(path) { |zip| zip.read("xl/worksheets/sheet1.xml") }
        assert_equal !flag, xml.include?('formatCells="0"'), given.inspect
      end
    end
  end

  def test_words_of_the_file_become_symbols
    pkg = Xlsxrb::Adapters::Caxlsx::Package.new
    ws = pkg.workbook.add_worksheet(name: "S")
    ws.add_row [1, 2]
    ws.add_data_validation("A1", type: :textLength, operator: :greaterThan, formula1: "1", errorStyle: :warning, imeMode: "fullKatakana")
    ws.add_conditional_formatting("A1:A2", type: :timePeriod, timePeriod: :last7Days, formula: "1", priority: 1)
    ws.add_conditional_formatting("B1:B2", type: :iconSet, icon_set: Xlsxrb::Adapters::Caxlsx::IconSet.new(iconSet: "4RedToBlack"), priority: 2)

    sheet = pkg.workbook.to_xlsxrb.sheets.first
    validation = sheet.data_validations.first.to_h
    assert_equal %i[text_length greater_than warning full_katakana], validation.values_at(:type, :operator, :error_style, :ime_mode)
    period, icons = sheet.conditional_formats.map(&:to_h)
    assert_equal %i[time_period last7_days], period.values_at(:type, :time_period)
    assert_equal :four_red_to_black, icons.dig(:icon_set, :icon_style)
  end

  def test_merge_of_one_cell_and_pane_without_rows_or_columns_are_left_out
    with_tempfile do |path|
      pkg = Xlsxrb::Adapters::Caxlsx::Package.new
      pkg.workbook.add_worksheet(name: "S") do |ws|
        ws.add_row [1, 2]
        ws.merge_cells "A1:A1"
        ws.merge_cells "$B$1:$B$1"
        ws.merge_cells "A2:B2"
        ws.sheet_view.pane { |pane| pane.state = :frozen }
        assert_equal %w[A1:A1 $B$1:$B$1 A2:B2], ws.merged_cells
      end
      pkg.serialize(path)

      sheet = Xlsxrb.load(path).sheet(0)
      assert_equal %w[A2:B2], sheet.merged_cells.map(&:to_s)
      assert_nil sheet.freeze_pane
    end
  end
end
