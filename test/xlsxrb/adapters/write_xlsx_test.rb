# frozen_string_literal: true

require "test_helper"
require "stringio"

class XlsxrbAdaptersWriteXLSXTest < Test::Unit::TestCase
  def test_constants_and_limits
    assert_equal 1_048_576, Xlsxrb::Adapters::WriteXLSX::ROW_MAX
    assert_equal 16_384, Xlsxrb::Adapters::WriteXLSX::COL_MAX
    assert_equal 32_767, Xlsxrb::Adapters::WriteXLSX::STR_MAX
    assert_equal 2079, Xlsxrb::Adapters::WriteXLSX::URL_MAX

    assert_equal StandardError, Xlsxrb::Adapters::WriteXLSX::WriteXLSXInsufficientArgumentError.superclass
    assert_equal StandardError, Xlsxrb::Adapters::WriteXLSX::WriteXLSXDimensionError.superclass
    assert_equal StandardError, Xlsxrb::Adapters::WriteXLSX::WriteXLSXOptionParameterError.superclass
  end

  def test_colors_and_palette
    colors = Xlsxrb::Adapters::WriteXLSX::Colors

    assert_equal "FF0000", colors.to_hex("red")
    assert_equal "0000FF", colors.to_hex(:blue)
    assert_equal "00FF00", colors.to_hex("#00FF00")
    assert_equal "FFFFFF", colors.to_hex("#FFF")
    assert_equal "000000", colors.to_hex(8) # Palette 8 is black
    assert_equal "FFFFFF", colors.to_hex(9) # Palette 9 is white
    assert_equal "FF0000", colors.to_hex(10) # Palette 10 is red
    assert_equal "000000", colors.to_hex(0x000000)
    assert_equal "AABBCC", colors.to_hex(0xAABBCC)
    assert_nil colors.to_hex(nil)
  end

  def test_utility_cell_reference
    cell_ref = Xlsxrb::Adapters::WriteXLSX::Utility::CellReference

    assert_equal "A1", cell_ref.xl_rowcol_to_cell(0, 0)
    assert_equal "$A$1", cell_ref.xl_rowcol_to_cell(0, 0, 1, 1)
    assert_equal "$A1", cell_ref.xl_rowcol_to_cell(0, 0, 0, 1)
    assert_equal "A$1", cell_ref.xl_rowcol_to_cell(0, 0, 1, 0)
    assert_equal "B3", cell_ref.xl_rowcol_to_cell(2, 1)
    assert_equal "Z100", cell_ref.xl_rowcol_to_cell(99, 25)
    assert_equal "AA1", cell_ref.xl_rowcol_to_cell(0, 26)

    assert_equal [0, 0, false, false], cell_ref.xl_cell_to_rowcol("A1")
    assert_equal [2, 1, false, false], cell_ref.xl_cell_to_rowcol("B3")
    assert_equal [0, 0, true, true], cell_ref.xl_cell_to_rowcol("$A$1")
    assert_equal [99, 25, false, false], cell_ref.xl_cell_to_rowcol("Z100")

    assert_equal "A", cell_ref.xl_col_to_name(0)
    assert_equal "Z", cell_ref.xl_col_to_name(25)
    assert_equal "AA", cell_ref.xl_col_to_name(26)
    assert_equal "XFD", cell_ref.xl_col_to_name(16_383)

    assert_equal "A1:B2", cell_ref.xl_range(0, 1, 0, 1)
    assert_equal "=Sheet1!$A$1:$B$2", cell_ref.xl_range_formula("Sheet1", 0, 1, 0, 1)
    assert_equal "='My Sheet'!$A$1:$B$2", cell_ref.xl_range_formula("My Sheet", 0, 1, 0, 1)
    assert_equal "'Sheet 1'", cell_ref.quote_sheetname("Sheet 1")
    assert_equal "Sheet1", cell_ref.quote_sheetname("Sheet1")

    assert_equal [0, 0, 1, 1], cell_ref.row_col_notation("A1:B2")
    assert_equal [0, 0], cell_ref.row_col_notation("A1")
    assert_nil cell_ref.row_col_notation(0)
  end

  def test_utility_common_and_datetime
    common = Xlsxrb::Adapters::WriteXLSX::Utility::Common

    assert_equal true, common.ptrue?(1)
    assert_equal true, common.ptrue?(true)
    assert_equal true, common.ptrue?("1")
    assert_equal true, common.ptrue?("true")
    assert_equal false, common.ptrue?(0)
    assert_equal false, common.ptrue?(false)
    assert_equal false, common.ptrue?(nil)
    assert_equal false, common.ptrue?("0")

    dt_mod = Xlsxrb::Adapters::WriteXLSX::Utility::DateTime
    t = Time.utc(2026, 1, 1, 12, 0, 0)
    serial = dt_mod.convert_date_time(t, false)
    assert_in_delta 46_023.5, serial, 0.001

    d = Date.new(2026, 1, 1)
    serial_d = dt_mod.convert_date_time(d, false)
    assert_in_delta 46_023.0, serial_d, 0.001

    iso_serial = dt_mod.convert_date_time("2026-01-01T12:00:00", false)
    assert_in_delta 46_023.5, iso_serial, 0.001

    # Out-of-range dates return nil
    assert_nil dt_mod.convert_date_time(Date.new(1800, 1, 1), false)
    assert_nil dt_mod.convert_date_time(Time.utc(1850, 1, 1), false)
  end

  def test_format_properties_and_styles
    wb = Xlsxrb::Adapters::WriteXLSX.new
    fmt = wb.add_format
    fmt.set_bold
    fmt.set_italic
    fmt.set_underline(1)
    fmt.set_strikeout
    fmt.set_font("Courier New")
    fmt.set_size(14)
    fmt.set_color("red")
    fmt.set_align("center")
    fmt.set_valign("vcenter")
    fmt.set_bg_color("yellow")
    fmt.set_border(1)
    fmt.set_border_color("blue")
    fmt.set_num_format("#,##0.00")
    fmt.set_text_wrap
    fmt.set_rotation(45)

    assert_equal 1, fmt.bold
    assert_equal true, fmt.bold?
    assert_equal 1, fmt.italic
    assert_equal true, fmt.italic?
    assert_equal 1, fmt.underline
    assert_equal 1, fmt.strikeout
    assert_equal "Courier New", fmt.font
    assert_equal 10, fmt.font_color
    assert_equal 2, fmt.align
    assert_equal 2, fmt.valign
    assert_equal 13, fmt.bg_color
    assert_equal 1, fmt.border
    assert_equal 12, fmt.border_color
    assert_equal "#,##0.00", fmt.num_format
    assert_equal 1, fmt.text_wrap
    assert_equal 45, fmt.rotation

    # Test copy
    fmt2 = wb.add_format
    fmt2.copy(fmt)
    assert_equal 1, fmt2.bold
    assert_equal "Courier New", fmt2.font
    assert_equal 14, fmt2.size

    # Test set_format_properties
    fmt3 = wb.add_format(bold: 1, color: "green", size: 16)
    assert_equal 1, fmt3.bold
    assert_equal 17, fmt3.font_color
    assert_equal 16, fmt3.size

    # Style generation
    style = fmt.to_style_hash
    assert_instance_of Hash, style
    assert_equal true, style.dig(:font, :bold)
    assert_equal true, style.dig(:font, :italic)
    assert_equal "Courier New", style.dig(:font, :name)
    assert_equal 14, style.dig(:font, :size)
    assert_equal "center", style.dig(:alignment, :horizontal)
    assert_equal "center", style.dig(:alignment, :vertical)
    assert_equal 45, style.dig(:alignment, :text_rotation)
    assert_equal true, style.dig(:alignment, :wrap_text)
  end

  def test_chart_creation_and_subclasses
    wb = Xlsxrb::Adapters::WriteXLSX.new
    chart = wb.add_chart(type: :column)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Column, chart

    chart.add_series(
      categories: "=Sheet1!$A$2:$A$5",
      values: "=Sheet1!$B$2:$B$5",
      name: "Test Series"
    )
    chart.set_title(name: "My Chart")
    chart.set_x_axis(name: "Categories")
    chart.set_y_axis(name: "Values")
    chart.set_legend(position: "bottom")
    chart.set_style(10)

    opts = chart.to_chart_options
    assert_equal :column, opts[:type]
    assert_equal "My Chart", opts[:title]
    assert_equal({ title: "Categories" }, opts[:category_axis])
    assert_equal({ title: "Values" }, opts[:value_axis])
    assert_equal({ position: :bottom }, opts[:legend])
    assert_equal 10, opts[:style]
    assert_equal 1, opts[:series].size
    assert_equal "Sheet1!$A$2:$A$5", opts[:series].first[:categories]
    assert_equal "Sheet1!$B$2:$B$5", opts[:series].first[:values]

    # Other subclasses
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Area, wb.add_chart(type: :area)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Bar, wb.add_chart(type: :bar)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Line, wb.add_chart(type: :line)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Pie, wb.add_chart(type: :pie)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Scatter, wb.add_chart(type: :scatter)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Radar, wb.add_chart(type: :radar)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Chart::Doughnut, wb.add_chart(type: :doughnut)
  end

  def test_read_string_without_worksheets_adds_a_default_worksheet
    wb = Xlsxrb::Adapters::WriteXLSX.new

    assert_equal ["Sheet1"], Xlsxrb.load(StringIO.new(wb.read_string)).sheets.map(&:name)
  end

  def test_worksheet_writing_and_features
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("Data")

    # String, number, blank, boolean, formula
    ws.write(0, 0, "Hello")
    ws.write("B1", 42)
    ws.write(0, 2, nil)
    ws.write("D1", true)
    ws.write(0, 4, "=SUM(A1:C1)")

    # Date and Time
    t = Time.utc(2026, 6, 15, 10, 30, 0)
    ws.write_date_time("A2", t)

    # URL
    ws.write_url("B2", "https://github.com", nil, "GitHub")

    # Rich string
    bold_fmt = wb.add_format(bold: 1)
    ws.write_rich_string("C2", "Normal and ", bold_fmt, "Bold")

    # Arrays: write_row, write_col
    ws.write_row("A3", %w[Row1 Row2 Row3])
    ws.write_col("E1", [100, 200, 300])

    # Columns and rows settings
    ws.set_column(0, 0, 15)
    ws.set_column_pixels(1, 1, 140)
    ws.set_row(0, 25)

    # Merge range
    merge_fmt = wb.add_format(align: "center")
    ws.merge_range("A5:C5", "Merged Header", merge_fmt)

    # Autofilter
    ws.autofilter("A3:C3")
    ws.filter_column(0, "Row1")

    # Panes
    ws.freeze_panes(1, 0)

    # Page setup
    ws.set_landscape
    ws.set_paper(9) # A4
    ws.set_margins(0.5, 0.5, 0.75, 0.75)
    ws.set_header("&CReport")
    ws.set_footer("&RPage &P")
    ws.fit_to_pages(1, 1)

    # Table & Data Validation
    ws.add_table("A8:C12", name: "MyTable")
    ws.data_validation("A8:A12", validate: "list", source: %w[High Med Low])

    # Verify dimensions
    dim = ws.dimension
    assert_equal 0, dim[:row_min]
    assert_equal 7, dim[:row_max] # The header row of the table
    assert_equal 0, dim[:col_min]
    assert_equal 4, dim[:col_max]

    # Convert to xlsxrb
    xlsxrb_ws = ws.to_xlsxrb
    assert_instance_of Xlsxrb::Elements::Worksheet, xlsxrb_ws
    assert_equal "Data", xlsxrb_ws.name
    assert_equal 5, xlsxrb_ws.rows.first.cells.size
    assert_equal "Hello", xlsxrb_ws.rows.first.cells[0].value
    assert_equal 42, xlsxrb_ws.rows.first.cells[1].value
    assert_equal true, xlsxrb_ws.rows.first.cells[3].value
  end

  def test_workbook_file_output_and_stringio
    with_tempfile do |filepath|
      wb = Xlsxrb::Adapters::WriteXLSX.new(filepath)
      ws = wb.add_worksheet("Test")
      ws.write(0, 0, "Test Value")
      wb.close

      assert File.exist?(filepath)
      assert File.size(filepath).positive?

      doc = Xlsxrb.load(filepath)
      assert_equal ["Test"], doc.sheets.map(&:name)
      assert_equal "Test Value", doc.sheets.first[0, 0]&.value
    end

    # Test read_string
    wb_mem = Xlsxrb::Adapters::WriteXLSX.new
    ws_mem = wb_mem.add_worksheet("Memory")
    ws_mem.write(0, 0, "Memory Value")
    binary_data = wb_mem.read_string
    assert_instance_of String, binary_data
    assert binary_data.bytesize.positive?

    # Test StringIO
    sio = StringIO.new
    wb_sio = Xlsxrb::Adapters::WriteXLSX.new(sio)
    ws_sio = wb_sio.add_worksheet("Stream")
    ws_sio.write(0, 0, "Stream Value")
    wb_sio.close
    assert sio.string.bytesize.positive?
  end

  def test_bridge_roundtrip
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws1 = wb.add_worksheet("SheetA")
    fmt = wb.add_format(bold: 1, color: "blue")
    ws1.write(0, 0, "Key", fmt)
    ws1.write(0, 1, 999)
    ws2 = wb.add_worksheet("SheetB")
    ws2.write(0, 0, "Another")

    xlsxrb_wb = wb.to_xlsxrb
    assert_instance_of Xlsxrb::Elements::Workbook, xlsxrb_wb
    assert_equal 2, xlsxrb_wb.sheets.size
    assert_equal %w[SheetA SheetB], xlsxrb_wb.sheets.map(&:name)

    # from_xlsxrb
    roundtrip_wb = Xlsxrb::Adapters::WriteXLSX.from_xlsxrb(xlsxrb_wb)
    assert_instance_of Xlsxrb::Adapters::WriteXLSX::Workbook, roundtrip_wb
    assert_equal 2, roundtrip_wb.sheets.size
    assert_equal "Key", roundtrip_wb.sheets[0].table[[0, 0]].value
    assert_equal 999, roundtrip_wb.sheets[0].table[[0, 1]].value
    assert_equal "Another", roundtrip_wb.sheets[1].table[[0, 0]].value
  end

  def test_array_formula_serialization_and_to_xlsxrb
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("ArrayFormula")
    ws.write_array_formula(0, 0, 0, 2, "SUM(B1:B10*C1:C10)", nil, 100)

    xlsxrb_ws = ws.to_xlsxrb
    c0 = xlsxrb_ws.rows.first.cells[0]
    assert_instance_of Xlsxrb::Elements::Formula, c0.formula
    assert_equal :array, c0.formula.type
    assert_equal "A1:C1", c0.formula.ref
    assert_equal "SUM(B1:B10*C1:C10)", c0.formula.expression
    assert_equal 100, c0.value

    with_tempfile do |filepath|
      wb_file = Xlsxrb::Adapters::WriteXLSX.new(filepath)
      ws_file = wb_file.add_worksheet("Sheet1")
      ws_file.write_array_formula(0, 0, 0, 2, "SUM(B1:B10*C1:C10)", nil, 100)
      wb_file.close

      entries = Xlsxrb::Ooxml::ZipReader.open(filepath, &:read_all)
      sheet_xml = entries["xl/worksheets/sheet1.xml"]
      assert_match(%r{<f t="array" ref="A1:C1">SUM\(B1:B10\*C1:C10\)</f>}, sheet_xml)
    end
  end

  def test_column_style_index_keyword
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("Cols")
    fmt = wb.add_format(bold: 1, color: "red")
    ws.set_column("A:A", 25, fmt)

    xlsxrb_ws = ws.to_xlsxrb
    col = xlsxrb_ws.columns.first
    assert_not_nil col.style_index
    assert_equal 25, col.width
  end

  def test_sparkline_groups_and_serialization
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("Sparklines")
    ws.write_row(0, 0, [10, 20, 30, 40])
    ws.add_sparkline(location: "E1", range: "A1:D1", type: "win_loss", markers: 1, high_point: 1)

    xlsxrb_ws = ws.to_xlsxrb
    assert_equal 1, xlsxrb_ws.sparkline_groups.size
    sg = xlsxrb_ws.sparkline_groups.first.to_h
    assert_equal :stacked, sg[:type]
    assert_equal true, sg[:markers]
    assert_equal true, sg[:high]
    assert_equal [{ sqref: "E1", formula: "'Sparklines'!A1:D1" }], sg[:sparklines]

    with_tempfile do |filepath|
      wb_file = Xlsxrb::Adapters::WriteXLSX.new(filepath)
      ws_file = wb_file.add_worksheet("Sparklines")
      ws_file.write_row(0, 0, [10, 20, 30, 40])
      ws_file.add_sparkline(location: "E1", range: "A1:D1", type: "win_loss", markers: 1, high_point: 1)
      wb_file.close

      entries = Xlsxrb::Ooxml::ZipReader.open(filepath, &:read_all)
      sheet_xml = entries["xl/worksheets/sheet1.xml"]
      assert_match(/x14:sparklineGroup[^>]*type="stacked"/, sheet_xml)
      assert_match(/high="1"/, sheet_xml)
      assert_match(/markers="1"/, sheet_xml)
      assert_match(%r{<xm:sqref>E1</xm:sqref>}, sheet_xml)
    end
  end

  def test_print_area_and_repeat_titles_auto_generation
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("Printing")
    ws.print_area("A1:H50")
    ws.repeat_rows(0, 1)
    ws.repeat_columns(0, 1)

    xlsxrb_ws = ws.to_xlsxrb
    assert_equal "A1:H50", xlsxrb_ws.print_area
    assert_equal "1:2", xlsxrb_ws.print_titles.rows
    assert_equal "A:B", xlsxrb_ws.print_titles.columns

    with_tempfile do |filepath|
      wb_file = Xlsxrb::Adapters::WriteXLSX.new(filepath)
      ws_file = wb_file.add_worksheet("Printing")
      ws_file.write(0, 0, "Top Left")
      ws_file.print_area("A1:H50")
      ws_file.repeat_rows(0, 1)
      ws_file.repeat_columns(0, 1)
      wb_file.close

      entries = Xlsxrb::Ooxml::ZipReader.open(filepath, &:read_all)
      wb_xml = entries["xl/workbook.xml"]
      assert_match(/_xlnm\.Print_Area/, wb_xml)
      assert_match(/_xlnm\.Print_Titles/, wb_xml)
      assert_match(/(?:'|&apos;)Printing(?:'|&apos;)!\$A\$1:\$H\$50/, wb_xml)
      assert_match(/(?:'|&apos;)Printing(?:'|&apos;)!\$A:\$B,(?:'|&apos;)Printing(?:'|&apos;)!\$1:\$2/, wb_xml)
    end
  end

  def test_rich_text_with_to_font_hash
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("RichText")
    fmt_bold = wb.add_format(bold: 1)
    fmt_red = wb.add_format(color: "red")

    assert_respond_to fmt_bold, :to_font_hash
    assert_equal({ name: "Calibri", size: 11, bold: true }, fmt_bold.to_font_hash)

    ws.write_rich_string(0, 0, fmt_bold, "Bold ", fmt_red, "Red")

    xlsxrb_ws = ws.to_xlsxrb
    c0 = xlsxrb_ws.rows.first.cells[0]
    assert_instance_of Xlsxrb::Elements::RichText, c0.value
    assert_equal "Bold Red", c0.value.to_s
    assert_equal 2, c0.value.runs.size
    assert_equal true, c0.value.runs[0].font.bold?
    assert_equal "FFFF0000", c0.value.runs[1].font.color.rgb
  end

  def test_hyperlink_screentip_and_cell_tooltip
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("Links")
    ws.write_url(0, 0, "https://github.com", nil, "GitHub", "Visit repository")

    xlsxrb_ws = ws.to_xlsxrb
    hl = xlsxrb_ws.hyperlink("A1")
    assert_equal "https://github.com", hl.to_h[:url]
    assert_equal "GitHub", hl.to_h[:display]
    assert_equal "Visit repository", hl.to_h[:tooltip]

    with_tempfile do |filepath|
      wb_file = Xlsxrb::Adapters::WriteXLSX.new(filepath)
      ws_file = wb_file.add_worksheet("Links")
      ws_file.write_url(0, 0, "https://github.com", nil, "GitHub", "Visit repository")
      wb_file.close

      entries = Xlsxrb::Ooxml::ZipReader.open(filepath, &:read_all)
      sheet_xml = entries["xl/worksheets/sheet1.xml"]
      assert_match(/tooltip="Visit repository"/, sheet_xml)
      assert_match(/display="GitHub"/, sheet_xml)
    end
  end

  def test_delete_tempdir_removes_directory_tree
    Dir.mktmpdir do |dir|
      target = File.join(dir, "to_delete")
      FileUtils.mkdir_p(File.join(target, "sub"))
      File.write(File.join(target, "file"), "x")

      wb = Xlsxrb::Adapters::WriteXLSX::Workbook.new(StringIO.new)
      wb.send(:delete_tempdir, target)

      assert_false File.exist?(target)
    end
  end

  def test_extended_worksheet_and_chart_methods
    wb = Xlsxrb::Adapters::WriteXLSX.new(StringIO.new)
    ws = wb.add_worksheet("Ext")

    # Worksheet settings
    ws.set_selection("B2:D5")
    ws.set_selection(1, 1, 3, 3)
    ws.zoom = 150
    assert_equal 150, ws.zoom
    ws.set_zoom(200)
    assert_equal 200, ws.zoom
    ws.set_default_row(30, true)
    ws.show_comments(true)
    ws.comments_author = "Alice"
    ws.ignore_errors(number_stored_as_text: "A1:C10")
    ws.autofit(120)
    ws.set_column_pixels("E:E", 100)
    ws.set_vba_name("CustomSheet")
    ws.insert_button("B2", caption: "Click me")

    ws.update_format_with_params("A1", bold: 1)
    ws.update_range_format_with_params("A2:B3", bold: 1)
    assert_not_nil ws.table[[0, 0]]

    # Workbook settings
    shape = wb.add_shape(type: "rect")
    assert_not_nil shape
    ws.insert_shape(shape)
    wb.add_vba_project("dummy.bin")
    wb.set_vba_name("MyWorkbook")
    wb.read_only_recommended

    # Chart extensions
    chart = wb.add_chart(type: "line")
    chart.add_series(
      categories: ["Ext", 1, 4, 0, 0],
      values: ["Ext", 1, 4, 1, 1]
    )
    chart.combine(wb.add_chart(type: "column"))
    chart.set_x2_axis(name: "X2 Axis")
    chart.set_y2_axis(name: "Y2 Axis")
    chart.set_table(show_keys: true)
    chart.set_up_down_bars
    chart.set_rotation(45)
    chart.set_high_low_lines
    chart.set_drop_lines
    chart.set_hole_size(50)
    chart.set_chartarea(color: "red")

    opts = chart.to_chart_options
    assert_equal "Ext!$A$2:$A$5", opts[:series].first[:categories]
    assert_equal "Ext!$B$2:$B$5", opts[:series].first[:values]
  end

  def test_public_api_signatures_and_defaults
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("Defaults")

    # Margins with 1 argument sets all 4 margins
    ws.set_margins(0.5)
    margins = ws.instance_variable_get(:@page_margins)
    assert_equal 0.5, margins[:left]
    assert_equal 0.5, margins[:right]
    assert_equal 0.5, margins[:top]
    assert_equal 0.5, margins[:bottom]

    # Individual margin with defaults
    ws.set_margin_left
    assert_equal 0.7, margins[:left]

    # fit_to_pages defaults
    ws.fit_to_pages
    setup = ws.instance_variable_get(:@page_setup)
    assert_equal 0, setup[:fit_to_width]
    assert_equal 0, setup[:fit_to_height]

    # repeat rows/cols with defaults
    ws.repeat_rows(1)
    assert_equal [1, 1], ws.instance_variable_get(:@repeat_rows)
    ws.repeat_columns(2)
    assert_equal [2, 2], ws.instance_variable_get(:@repeat_cols)

    # filter_column_list with splat
    ws.autofilter("A1:C10")
    ws.filter_column_list(0, "Apple", "Banana", "Cherry")
    assert_equal %w[Apple Banana Cherry], ws.instance_variable_get(:@filter_columns)[0]

    # Format methods
    fmt = wb.add_format
    fmt.set_theme
    assert_equal 0, fmt.instance_variable_get(:@theme)
    assert_includes fmt.inspect, "Format"
    assert_equal 0x00, Xlsxrb::Adapters::WriteXLSX::Format.color("invalid")
    assert_equal 0x0C, Xlsxrb::Adapters::WriteXLSX::Format.color(:blue)

    # Chart defaults
    chart = wb.add_chart(type: "line")
    chart.set_x_axis
    chart.set_y_axis
    chart.set_style
    assert_equal 2, chart.instance_variable_get(:@style_id)
  end

  def test_selection_and_tab_selected_serialization
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("Sheet1")
      ws.select
      ws.set_selection("B2:D5")
      ws.write(0, 0, "Test")
      wb.close

      reread = Xlsxrb.load(path)
      sheet = reread.sheets.first
      assert_equal true, sheet.sheet_view.to_h[:tab_selected]
      assert_equal({ active_cell: "B2", sqref: "B2:D5" }, sheet.selections.first.to_h)
    end
  end

  def test_data_validation_show_drop_down_and_ime_mode
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("DV")
      ws.data_validation("A1:A5", validate: "list", value: %w[High Medium Low], dropdown: 0, ime_mode: "off")
      ws.write(0, 0, "High")
      wb.close

      reread = Xlsxrb.load(path)
      sheet = reread.sheets.first
      dv = sheet.data_validations.first
      assert_equal true, dv.hide_drop_down?
      assert_equal :off, dv.to_h[:ime_mode]
    end
  end

  def test_empty_cells_style_suppression_on_write
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("EmptyStyle")
      fmt = wb.add_format(bold: 1)
      ws.set_row(0, 20, fmt)
      ws.set_column("A:C", 15, fmt)
      ws.write(0, 2, "C1") # Only C1 has value
      wb.close

      xml = Xlsxrb::Ooxml::ZipReader.open(path) { |z| z.read_entry("xl/worksheets/sheet1.xml") }
      # A1 and B1 are empty and should NOT have s="..." emitted
      refute_match(/<c r="A1" s="/, xml)
      refute_match(/<c r="B1" s="/, xml)
      # C1 has value and should inherit style
      assert_match(/<c r="C1" s="/, xml)
    end
  end

  def test_sheet_properties_code_name_tab_color_and_fit_to_pages
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      wb.set_vba_name("WbVBA")
      ws = wb.add_worksheet("Props")
      ws.set_vba_name("SheetVBA")
      ws.set_tab_color("red")
      ws.fit_to_pages(1, 1)
      ws.write(0, 0, "Test")
      wb.close

      reread = Xlsxrb.load(path)
      assert_equal "WbVBA", reread.code_name
      sheet = reread.sheets.first
      assert_equal "SheetVBA", sheet.code_name
      assert_equal "FFFF0000", sheet.tab_color.rgb
      assert_equal true, sheet.fit_to_page?
    end
  end

  def test_ignore_errors
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("IE")
      ws.ignore_errors(number_stored_as_text: "A1:C10", eval_error: "D1:D5")
      ws.write(0, 0, "0123")
      wb.close

      reread = Xlsxrb.load(path)
      sheet = reread.sheets.first
      assert_equal 2, sheet.ignored_errors.size
      num_rule = sheet.ignored_errors.find { |r| r.to_h[:sqref] == "A1:C10" }
      assert_not_nil num_rule
      assert_equal true, num_rule.to_h[:number_stored_as_text]
      eval_rule = sheet.ignored_errors.find { |r| r.to_h[:sqref] == "D1:D5" }
      assert_not_nil eval_rule
      assert_equal true, eval_rule.to_h[:evaluation_error]
    end
  end

  def test_activate_and_tab_ratio
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      wb.set_tab_ratio(600)
      ws1 = wb.add_worksheet("First")
      ws2 = wb.add_worksheet("Second")
      ws2.activate
      ws1.write(0, 0, "S1")
      ws2.write(0, 0, "S2")
      wb.close

      reread = Xlsxrb.load(path)
      assert_equal 1, reread.active_sheet_index
      assert_equal 600, reread.tab_ratio
      assert_equal true, reread.sheets[1].sheet_view.to_h[:tab_selected]
    end
  end

  def test_background_image
    with_tempfile do |path|
      png_bytes = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\nIDATx\x9cc\x00\x01\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82".b
      with_tempfile("bg.png") do |img_path|
        File.binwrite(img_path, png_bytes)
        wb = Xlsxrb::Adapters::WriteXLSX.new(path)
        ws = wb.add_worksheet("BG")
        ws.set_background(img_path)
        ws.write(0, 0, "With Background")
        wb.close

        reread = Xlsxrb.load(path)
        sheet = reread.sheets.first
        assert_not_nil sheet.background_image
        assert_equal "png", sheet.background_image.extension
      end
    end
  end

  def test_write_rich_string_with_base_font_inheritance
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("RichBase")
      base_fmt = wb.add_format(font: "Arial", size: 14)
      red_fmt = wb.add_format(color: "red")
      ws.write_rich_string(0, 0, "Normal ", red_fmt, "Red", base_fmt)

      # Check in-memory to_xlsxrb representation
      xlsxrb_ws = ws.to_xlsxrb
      cell = xlsxrb_ws[0, 0]
      assert_instance_of Xlsxrb::Elements::RichText, cell.value
      runs = cell.value.runs
      assert_equal 2, runs.size
      assert_equal "Normal ", runs[0].text
      assert_equal "Arial", runs[0].font.name
      assert_equal 14.0, runs[0].font.size

      assert_equal "Red", runs[1].text
      assert_equal 14.0, runs[1].font.size
      assert_equal "FFFF0000", runs[1].font.color.rgb

      wb.close

      # Verify XML serialization contains sz and rFont in sharedStrings
      sst_xml = Xlsxrb::Ooxml::ZipReader.open(path).read_entry("xl/sharedStrings.xml")
      assert_includes sst_xml, 'val="14"'
      assert_includes sst_xml, 'val="Arial"'
    end
  end

  def test_data_validation_source_array_and_multiline_messages
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("DV_Array")
      ws.data_validation("A1:A5",
                         validate: "list",
                         source: %w[Alpha Beta Gamma],
                         input_title: "Choose Option",
                         input_message: "Line 1\nLine 2",
                         error_title: "Error Title",
                         error_message: "Invalid\nValue")
      ws.write(0, 0, "Alpha")
      wb.close

      reread = Xlsxrb.load(path)
      sheet = reread.sheets.first
      assert_equal 1, sheet.data_validations.size
      dv = sheet.data_validations.first
      assert_equal :list, dv.to_h[:type]
      assert_equal '"Alpha,Beta,Gamma"', dv.to_h[:formula1]
      assert_equal "Line 1\nLine 2", dv.to_h[:prompt]
      assert_equal "Invalid\nValue", dv.to_h[:error]
      assert_equal true, dv.to_h[:show_input_message]
      assert_equal true, dv.to_h[:show_error_message]
    end
  end

  def test_conditional_formatting_with_format_dxf
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("CondFmt")
      fmt = wb.add_format(bg_color: "#FFC7CE", font_color: "#9C0006", bold: 1, size: 12)
      ws.conditional_formatting("B2:B10",
                                type: "cell",
                                criteria: ">=",
                                value: 50,
                                format: fmt)
      ws.write(1, 1, 60)
      wb.close

      sheet = Xlsxrb.load(path).sheets.first
      assert_equal 1, sheet.conditional_formats.size
      cf = sheet.conditional_formats.first.to_h
      assert_equal "B2:B10", cf[:sqref]
      assert_equal :cell_is, cf[:type]
      assert_equal :greater_than_or_equal, cf[:operator]
      assert_equal ["50"], cf[:formulas]

      styles_xml = Xlsxrb::Ooxml::ZipReader.open(path).read_entry("xl/styles.xml")
      assert_includes styles_xml, "<dxfs"
      assert_includes styles_xml, "FFC7CE"
      assert_includes styles_xml, "9C0006"
    end
  end

  def test_local_sheet_defined_name
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws1 = wb.add_worksheet("Sheet1")
      ws2 = wb.add_worksheet("Sheet2")
      wb.define_name("Sheet2!MyScopedRate", "=0.08")
      wb.define_name("GlobalRate", "=0.05")
      ws1.write(0, 0, 100)
      ws2.write(0, 0, 200)
      wb.close

      reread = Xlsxrb.load(path)
      dns = reread.defined_names
      scoped = dns.find { |d| d.to_h[:name] == "MyScopedRate" }
      assert_not_nil scoped
      assert_equal 1, scoped.to_h[:local_sheet_id]

      global = dns.find { |d| d.to_h[:name] == "GlobalRate" }
      assert_not_nil global
      assert_nil global.to_h[:local_sheet_id]
    end
  end

  def test_non_finite_float_raises_argument_error
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("NonFinite")
      ws.write(0, 0, Float::INFINITY)
      assert_raises(ArgumentError) do
        wb.close
      end
    end

    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("NaN")
      ws.write(0, 0, Float::NAN)
      assert_raises(ArgumentError) do
        wb.close
      end
    end
  end

  def test_sheet_names
    wb = Xlsxrb::Adapters::WriteXLSX.new
    wb.add_worksheet("Sales")
    wb.add_worksheet("Inventory")
    assert_equal %w[Sales Inventory], wb.sheet_names
  end

  def test_format_underline_and_font_script
    wb = Xlsxrb::Adapters::WriteXLSX.new
    fmt1 = wb.add_format
    fmt1.set_underline(1)
    fmt1.set_font_script(1)
    assert_equal :single, fmt1.to_style_hash.dig(:font, :underline)
    assert_equal :superscript, fmt1.to_style_hash.dig(:font, :vertical_align)
    assert_equal :single, fmt1.to_font_hash[:underline]
    assert_equal :superscript, fmt1.to_font_hash[:vertical_align]

    fmt2 = wb.add_format
    fmt2.set_underline(2)
    fmt2.set_font_script(2)
    assert_equal :double, fmt2.to_style_hash.dig(:font, :underline)
    assert_equal :subscript, fmt2.to_style_hash.dig(:font, :vertical_align)

    fmt3 = wb.add_format
    fmt3.set_underline(33)
    assert_equal :single_accounting, fmt3.to_style_hash.dig(:font, :underline)

    fmt4 = wb.add_format
    fmt4.set_underline(34)
    assert_equal :double_accounting, fmt4.to_style_hash.dig(:font, :underline)
  end

  def test_combo_chart_and_secondary_axis
    wb = Xlsxrb::Adapters::WriteXLSX.new
    ws = wb.add_worksheet("ChartSheet")
    ws.write(0, 0, 10)
    ws.write(1, 0, 20)

    chart1 = wb.add_chart(type: "column")
    chart1.add_series(values: "=ChartSheet!$A$1:$A$2", name: "Primary Series")

    chart2 = wb.add_chart(type: "line")
    chart2.add_series(values: "=ChartSheet!$A$1:$A$2", name: "Secondary Series", y2_axis: 1)

    chart2.set_y2_axis(name: "Secondary Y Axis")
    chart1.combine(chart2)

    opts = chart1.to_chart_options
    assert_equal 2, opts[:series].size
    assert_equal true, opts[:series][1][:secondary_axis]
    assert_equal "Secondary Y Axis", opts.dig(:secondary_value_axis, :title)
  end

  def test_outline_settings_and_row_column_grouping
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("Outline")
      ws.outline_settings(1, 0, 0, 0)
      ws.set_row(0, 20, nil, 0, 1, 0)
      ws.set_row(1, 20, nil, 0, 1, 1)
      ws.set_column(0, 0, 15, nil, 0, 1, 1)
      ws.write(0, 0, "A1")
      ws.write(1, 0, "A2")

      ewb = wb.to_xlsxrb
      assert_equal 1, ewb.sheets.first.rows[0].outline_level
      assert_equal false, ewb.sheets.first.rows[0].collapsed?
      assert_equal 1, ewb.sheets.first.rows[1].outline_level
      assert_equal true, ewb.sheets.first.rows[1].collapsed?
      ewb_col = ewb.sheets.first.columns.first
      assert_equal 1, ewb_col.outline_level
      assert_equal true, ewb_col.collapsed?

      wb.close

      reread = Xlsxrb.load(path)
      sheet = reread.sheet(0)

      assert_equal false, sheet.sheet_properties.to_h[:summary_below]
      assert_equal false, sheet.sheet_properties.to_h[:summary_right]
      assert_equal 1, sheet.rows[0].outline_level
      assert_equal false, sheet.rows[0].collapsed?
      assert_equal 1, sheet.rows[1].outline_level
      assert_equal true, sheet.rows[1].collapsed?
      col = sheet.columns.first
      assert_equal 1, col.outline_level
      assert_equal true, col.collapsed?
    end
  end

  def test_extended_conditional_formatting_types
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("ExtendedCF")
      fmt = wb.add_format(bg_color: "yellow")
      ws.conditional_formatting("A1:A10", type: "above_average", equal_average: true, format: fmt)
      ws.conditional_formatting("B1:B10", type: "top", value: 5, percent: true, format: fmt)
      ws.conditional_formatting("C1:C10", type: "duplicate", format: fmt)
      ws.conditional_formatting("D1:D10", type: "time_period", criteria: "today", format: fmt)
      ws.conditional_formatting("E1:E10", type: "2_color_scale", min_color: "FF0000", max_color: "00FF00")
      ws.conditional_formatting("F1:F10", type: "icon_set", icon_style: "3_traffic_lights")
      ws.write(0, 0, 10)
      wb.close

      reread = Xlsxrb.load(path)
      sheet = reread.sheet(0)
      cfs = sheet.conditional_formats
      assert_equal 6, cfs.size

      types = cfs.map { |cf| cf.to_h[:type] }
      assert_includes types, :above_average
      assert_includes types, :top10
      assert_includes types, :duplicate_values
      assert_includes types, :time_period
      assert_includes types, :color_scale
      assert_includes types, :icon_set
    end
  end

  def test_tables_have_the_names_of_their_header_cells
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("T")
      ws.add_table("A1:C4", name: "Sales", style: "Table Style Light 11", total_row: 1, banded_rows: 0, first_column: 1,
                            columns: [{ header: "Region", total_string: "Total" }, { header: "Amount", total_function: "sum" }])
      ws.add_table("E1:F3", header_row: 0, autofilter: 0)
      wb.close

      sheet = Xlsxrb.load(path).sheet(0)
      table, headless = sheet.tables
      assert_equal %w[Region Amount Column3], table.columns.map(&:name)
      assert_equal %w[Region Amount Column3], sheet.rows[0].cells.first(3).map(&:value)
      assert_equal 1, table.totals_row_count
      assert_equal "TableStyleLight11", table.style_info.name
      assert_equal true, table.style_info.to_h[:show_first_column]
      assert_equal false, table.style_info.to_h[:show_row_stripes]
      assert_equal 0, headless.header_row_count
      assert_nil headless.auto_filter
    end
  end

  def test_split_panes_match_write_xlsx
    with_tempfile do |path|
      panes = [::WriteXLSX, Xlsxrb::Adapters::WriteXLSX].map do |klass|
        wb = klass.new(path)
        wb.add_worksheet("P").split_panes(15, 8.43)
        wb.close
        Zip::File.open(path) { |zip| zip.read("xl/worksheets/sheet1.xml")[/<pane [^>]*>/].scan(/([xy]Split)="([^"]+)"/).to_h }
      end
      assert_equal({ "xSplit" => "1350", "ySplit" => "600" }, panes[0])
      assert_equal panes[0], panes[1]
    end
  end

  def test_scales_bars_and_icons_of_conditional_formats
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      ws = wb.add_worksheet("CF")
      ws.conditional_formatting("A1:A9", type: "2_color_scale")
      ws.conditional_formatting("B1:B9", type: "3_color_scale", min_color: "red", mid_color: "yellow", max_color: "green")
      ws.conditional_formatting("C1:C9", type: "data_bar", bar_color: "red")
      ws.conditional_formatting("D1:D9", type: "icon_set", icon_style: "3_arrows")
      ws.conditional_formatting("E1:E9", type: "cell", criteria: "between", minimum: 1, maximum: 5)
      wb.close

      two, three, bar, icons, between = Xlsxrb.load(path).sheet(0).conditional_formats.map(&:to_h)
      assert_equal(%w[FFFF7128 FFFFEF9C], two.dig(:color_scale, :colors).map { |c| c.to_h[:rgb] || c })
      assert_equal(%i[min percentile max], three.dig(:color_scale, :thresholds).map { |t| t.to_h[:type] })
      assert_equal :data_bar, bar[:type]
      assert_equal :three_arrows, icons.dig(:icon_set, :icon_style)
      assert_equal %w[1 5], between[:formulas]
    end
  end

  def test_chart_legend_line_and_fill
    wb = Xlsxrb::Adapters::WriteXLSX.new
    chart = wb.add_chart(type: "bar")
    chart.add_series(values: "=S!$A$1:$A$3", line: { color: "red", width: 2, dash_type: "long_dash" }, fill: { color: "blue" })
    assert_nil chart.to_chart_options[:legend]

    chart.set_legend(position: "overlay_right")
    opts = chart.to_chart_options
    assert_equal :bar, opts[:type]
    assert_equal({ position: :right, overlay: true }, opts[:legend])
    assert_equal :large_dash, opts[:series][0][:line][:dash]
    assert_equal %i[color], opts[:series][0][:fill].keys

    chart.set_legend(position: "none")
    assert_equal false, chart.to_chart_options[:legend]
    assert_nothing_raised { Xlsxrb::Elements::Chart.new(**chart.to_chart_options) }
  end

  def test_sparkline_axis_of_a_group_matches_write_xlsx
    with_tempfile do |path|
      groups = [::WriteXLSX, Xlsxrb::Adapters::WriteXLSX].map do |klass|
        wb = klass.new(path)
        ws = wb.add_worksheet("S")
        ws.write_row("A1", [1, 2, 3])
        ws.add_sparkline(location: "D1", range: "S!A1:C1", min: "group", max: 5, weight: 1.5)
        wb.close
        Zip::File.open(path) { |zip| zip.read("xl/worksheets/sheet1.xml")[/<x14:sparklineGroup [^>]*>/] }.scan(/ (m\w+|lineWeight)="([^"]+)"/).sort.to_h
      end
      assert_equal "group", groups[0]["minAxisType"]
      assert_equal groups[0].except("maxAxisType"), groups[1].except("maxAxisType")
    end
  end

  def test_total_functions_of_a_table_match_write_xlsx
    with_tempfile do |path|
      functions = %w[average count_nums std_dev var sum]
      written = [::WriteXLSX, Xlsxrb::Adapters::WriteXLSX].map do |klass|
        wb = klass.new(path)
        ws = wb.add_worksheet("S")
        ws.add_table("A1:E4", total_row: 1, columns: functions.map { |function| { header: function, total_function: function } })
        wb.close
        Zip::File.open(path) { |zip| zip.read("xl/tables/table1.xml") }.scan(/totalsRowFunction="([^"]+)"/).flatten
      end
      assert_equal %w[average countNums stdDev var sum], written[0]
      assert_equal written[0], written[1]
    end
  end

  def test_settings_take_the_values_of_write_xlsx
    with_tempfile do |path|
      wb = Xlsxrb::Adapters::WriteXLSX.new(path)
      wb.set_tab_ratio(75.5)
      ws = wb.add_worksheet("S")
      ws.print_across
      ws.set_margins("1.5")
      ws.freeze_panes(0, 0)
      ws.conditional_formatting("A1:A5", type: "cell", criteria: ">", value: 1, dxf: { border: { top: { style: :thin } } })
      assert_equal 75, wb.to_xlsxrb.workbook_view.tab_ratio
      wb.close

      sheet = Xlsxrb.load(path).sheet(0)
      assert_equal :over_then_down, sheet.page_setup.to_h[:page_order]
      assert_equal 1.5, sheet.page_margins.to_h[:left]
      assert_nil sheet.freeze_pane
      assert_not_nil sheet.conditional_formats.first.to_h[:differential_format_id]
    end
  end
end
