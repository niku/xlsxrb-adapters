# frozen_string_literal: true

require "test_helper"
require "rexml/document"

# Compares what the adapter writes with what write_xlsx writes for the same calls.
class XlsxrbAdaptersWriteXLSXCellRulesTest < Test::Unit::TestCase
  PNG = ["89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489" \
         "0000000d49444154789c6360000002000001e221bc330000000049454e44ae426082"].pack("H*").freeze
  CRITERIA = ["between", "not between", "equal to", "=", "==", "not equal to", "!=", "<>", "greater than", ">", "less than", "<",
              "greater than or equal to", ">=", "less than or equal to", "<="].freeze

  def test_rules_on_cells_and_dates
    CRITERIA.each do |criteria|
      range = criteria.include?("between")
      numbers = range ? { minimum: 1, maximum: 5 } : { value: 3 }
      dates = range ? { minimum: "2026-01-01T", maximum: "2026-02-01T" } : { value: "2026-01-01T" }
      assert_same_rule("A1:A5", { type: "cell", criteria: criteria, **numbers })
      assert_same_rule("A1:A5", { type: "date", criteria: criteria, **dates })
      assert_same_validation("A1", { validate: "integer", criteria: criteria, **numbers })
      assert_same_validation("A1:B5", { validate: "date", criteria: criteria, **dates })
    end
    assert_same_rule("A1", { type: "time", criteria: ">", value: "T12:00" })
  end

  def test_values_that_are_texts_are_quoted
    ["foo", '"foo"', "$B$1", "B1", "1.5", 1.5, -3, "a b"].each { |value| assert_same_rule("A1:A5", { type: "cell", criteria: "==", value: value }) }
    assert_equal ["\"a\"\"b\""], written_rules("A1", { type: "cell", criteria: "==", value: 'a"b' })[0][:formulas]
    assert_equal ["SUM(B1:B2)"], written_rules("A1", { type: "cell", criteria: "==", value: "=SUM(B1:B2)" })[0][:formulas]
  end

  def test_rules_on_texts
    { "containing" => ['NOT(ISERROR(SEARCH("foo",B2)))', :contains_text], "not containing" => ['ISERROR(SEARCH("foo",B2))', :not_contains_text],
      "begins with" => ['LEFT(B2,LEN("foo"))="foo"', :begins_with], "ends with" => ['RIGHT(B2,LEN("foo"))="foo"', :ends_with] }.each do |criteria, (formula, type)|
      rule = written_rules("B2:D9", { type: "text", criteria: criteria, value: "foo" })[0]
      assert_equal [type, "foo", [formula]], rule.values_at(:type, :text, :formulas)
    end
    assert_raise(Xlsxrb::Adapters::WriteXLSX::WriteXLSXOptionParameterError) { written_rules("A1", { type: "text", criteria: "like", value: "foo" }) }
  end

  def test_rules_on_periods
    ["yesterday", "today", "last 7 days", "last week", "this week", "next week", "this month"].each do |period|
      assert_same_rule("C3:C5", { type: "time_period", criteria: period })
    end
    # The formulas of write_xlsx for these two miss the turn of the year.
    assert_equal ["AND(MONTH(C3)=MONTH(EDATE(TODAY(),0-1)),YEAR(C3)=YEAR(EDATE(TODAY(),0-1)))"], written_rules("C3:C5", { type: "time_period", criteria: "last month" })[0][:formulas]
    assert_equal :next_month, written_rules("C3:C5", { type: "time_period", criteria: "Next Month" })[0][:time_period]
  end

  def test_other_rules
    [{ type: "formula", criteria: "=$A$1>5" }, { type: "top" }, { type: "bottom", value: 5, criteria: "%" }, { type: "average", criteria: "2 std dev below" },
     { type: "blanks" }, { type: "no_errors" }, { type: "duplicate" }, { type: "cell", criteria: ">", value: 1, stop_if_true: 1 },
     { type: "2_color_scale", min_type: "num", min_value: 1, max_type: "percentile", max_value: 90 },
     { type: "data_bar", bar_only: 1, min_type: "num", min_value: 1, max_type: "formula", max_value: "=$A$1" },
     { type: "icon_set", icon_style: "3_symbols" }, { type: "icon_set", icon_style: "3_symbols_circled" },
     { type: "icon_set", icon_style: "4_arrows", icons_only: 1, reverse_icons: 1 },
     { type: "icon_set", icon_style: "3_flags", icons: [{ criteria: ">", type: "number", value: 10 }, { type: "percentile", value: 5 }] }].each do |options|
      assert_same_rule("A1:A5", options)
    end
    assert_nil written_rules("A1", { type: "cell", criteria: ">", value: 1, stop_if_true: 0 })[0][:stop_if_true]
  end

  def test_ranges_of_rules
    text = { type: "text", criteria: "containing", value: "x" }
    assert_same_rule("B3:K6,$B$9:$K$12", text)
    assert_same_rule(2, 1, text)
    assert_same_rule(2, 1, 5, 3, text)
    assert_same_rule(5, 3, 2, 1, text)
    assert_raise(Xlsxrb::Adapters::WriteXLSX::WriteXLSXInsufficientArgumentError) { written_rules("A1") }

    integer = { validate: "integer", criteria: ">", value: 1 }
    assert_same_validation(2, 1, integer)
    assert_same_validation(4, 3, 2, 1, integer)
    assert_same_validation("A1", { **integer, other_cells: [[4, 5, 6, 7]] })
  end

  def test_formats_of_rules
    [{ bold: 1, italic: 1, font_strikeout: 1, color: "red" }, { underline: 2 }, { num_format: "0.000" }, { num_format: "0.00" }, { bg_color: "red", fg_color: "blue", pattern: 4 }].each do |properties|
      parts = both { |book, sheet| sheet.conditional_formatting("A1", { type: "cell", criteria: ">", value: 1, format: book.add_format(**properties) }) }
      assert_equal(*parts.map { |part| elements(part["xl/styles.xml"], "dxfs") }, properties.inspect)
    end

    format = written { |book, sheet| sheet.conditional_formatting("A1", { type: "cell", criteria: ">", value: 1, format: book.add_format(border: 1, border_color: "red", size: 20) }) }.styles.differential_formats[0]
    assert_equal %i[thin thin], [format.border.left.style, format.border.top.style]
    assert_nil format.font
  end

  def test_types_and_options_of_validations
    ["any value", "whole number", "whole", "decimal", "text length", "length"].each do |type|
      options = { validate: type, criteria: ">", value: 1, input_title: "t", input_message: "m", error_title: "et", error_message: "em", error_type: "warning" }
      assert_same_validation("A1", options)
    end
    assert_same_validation("A1", { validate: "any" })
    assert_same_validation("A1", { validate: "custom", value: "=ISODD(A1)" })
    assert_same_validation("A1", { validate: "time", criteria: ">", value: "T12:00" })
    assert_same_validation("A1", { validate: "list", source: "=$A$1:$A$3" })
    %i[ignore_blank dropdown show_input show_error].product([0, 1]) { |option, value| assert_same_validation("A1", { validate: "list", source: %w[a b], option => value }) }
  end

  def test_page_views_and_zoom
    [0, 1, 2].product([nil, 75]) do |view, zoom|
      assert_same_element("sheetViews") do |_, sheet|
        sheet.set_page_view(view)
        sheet.zoom = zoom if zoom
      end
    end
    assert_same_element("sheetViews") { |_, sheet| sheet.set_pagebreak_view }
  end

  def test_options_and_images_of_headers_and_footers
    assert_same_element("headerFooter") { |_, sheet| sheet.set_header("&Lx", 0.4, { scale_with_doc: 0 }) }
    assert_same_element("headerFooter") { |_, sheet| sheet.set_footer("&Lx", 0.4, { align_with_margins: 0 }) }

    Tempfile.create(["logo", ".png"]) do |image|
      image.binmode
      image.write(PNG)
      image.flush
      sheet = written do |_, ws|
        ws.set_header("&L&G", nil, { image_left: image.path })
        ws.set_header("&C&[Picture]", nil, { image_center: image.path })
        ws.set_footer("&R&G", nil, { image_right: image.path })
      end.sheet(0)
      assert_equal "&C&G", sheet.header_footer.to_h[:odd_header]
      assert_equal %i[center_header right_footer], sheet.header_footer_images.map(&:position)
      assert_equal [PNG], sheet.header_footer_images.map(&:data).uniq
    end
  end

  def test_row_settings
    [[1, 20], [1, "20"], [1, nil], [1, 0], [1, nil, nil, 1], [1, 20, nil, 0, 3, 1], [1, 20, nil, 0, 9], [1, 20, nil, 0, -1]].each do |arguments|
      assert_same_element("sheetData", arguments.inspect) { |_, sheet| sheet.set_row(*arguments) }
    end
  end

  def test_types_of_custom_properties
    [%w[s text], ["12", "text"], ["2026-01-02T03:04:05Z", "date"], [1.5, "number"], ["1.5", "number"], [3, "number_int"], [true, "bool"], [nil, "bool"], ["12"], ["1.5"], ["s"]].each do |value, type|
      original, adapter = both { |book, _| book.set_custom_property("p", value, type) }.map { |parts| parts["docProps/custom.xml"][%r{<vt:(\w+)>([^<]*)</}, 0] }
      assert_equal original, adapter, [value, type].inspect
    end
  end

  def test_numbers_given_as_strings
    book = written do |wb, sheet|
      sheet.write(0, 0, 1, wb.add_format(size: "10"))
      sheet.write_rich_string(1, 0, "a", wb.add_format(size: "10"), "b")
      sheet.fit_to_pages("1", "0")
      sheet.paper = "9"
    end
    assert_equal [1, 0, 9], book.sheet(0).page_setup.to_h.values_at(:fit_to_width, :fit_to_height, :paper_size)
    assert_include book.styles.fonts.map(&:size), 10
  end

  private

  def assert_same_rule(*)
    original, adapter = both { |_, sheet| sheet.conditional_formatting(*) }.map { |parts| elements(parts["xl/worksheets/sheet1.xml"], "conditionalFormatting") }
    assert_equal original, adapter
  end

  def assert_same_validation(*)
    assert_same_element("dataValidations") { |_, sheet| sheet.data_validation(*) }
  end

  def assert_same_element(name, message = nil, &)
    assert_equal(*both(&).map { |parts| elements(parts["xl/worksheets/sheet1.xml"], name) }, message)
  end

  def written_rules(*)
    written { |_, sheet| sheet.conditional_formatting(*) }.sheet(0).conditional_formats.map(&:to_h)
  end

  def written(&)
    with_tempfile do |path|
      write(Xlsxrb::Adapters::WriteXLSX, path, &)
      Xlsxrb.load(path)
    end
  end

  # Returns the parts of the file that write_xlsx writes, and of the one that the adapter writes.
  def both(&)
    [::WriteXLSX, Xlsxrb::Adapters::WriteXLSX].map do |library|
      with_tempfile do |path|
        write(library, path, &)
        Zip::File.open(path) { |zip| zip.reject(&:directory?).to_h { |entry| [entry.name, zip.read(entry.name)] } }
      end
    end
  end

  def write(library, path)
    book = library.new(path)
    sheet = book.add_worksheet("S")
    sheet.write(0, 0, 1)
    sheet.write(1, 0, 2)
    yield book, sheet
    book.close
  end

  # Returns the elements as Arrays, without the order of attributes and without those that say what is meant anyway.
  def elements(xml, name)
    REXML::Document.new(xml).root.elements.to_a("*").select { |element| element.name == name }.map { |element| element_array(element) }
  end

  def element_array(element)
    attributes = element.attributes.to_a.to_h { |attribute| [attribute.name, number_or_text(attribute.value)] }
    attributes.delete("spans")
    attributes.delete("type") if attributes["type"] == "none"
    attributes.delete("operator") if attributes["operator"] == "between" && element.name == "dataValidation"
    children = element.elements.map { |child| element_array(child) }
    [element.name, attributes.sort, children.empty? ? number_or_text(element.text.to_s) : children]
  end

  def number_or_text(text)
    Float(text, exception: false) || text
  end
end
