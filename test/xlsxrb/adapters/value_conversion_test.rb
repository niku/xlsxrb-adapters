# frozen_string_literal: true

require "test_helper"

class XlsxrbAdaptersValueConversionTest < Test::Unit::TestCase
  Conversion = Xlsxrb::Adapters::ValueConversion

  def test_symbol
    { "greaterThan" => :greater_than, :cellIs => :cell_is, "3TrafficLights1" => :three_traffic_lights1, "5Arrows" => :five_arrows,
      :bottom_left => :bottom_left, nil => nil }.each { |word, symbol| assert_equal symbol, Conversion.symbol(word), word.inspect }
  end

  def test_flag
    [true, 1, "1", "true", :true].each { |value| assert_same true, Conversion.flag(value), value.inspect } # rubocop:disable Lint/BooleanSymbol
    [false, 0, "0", "false", :false].each { |value| assert_same false, Conversion.flag(value), value.inspect } # rubocop:disable Lint/BooleanSymbol
    assert_nil Conversion.flag(nil)
    assert_equal "yes", Conversion.flag("yes")
  end

  def test_number
    assert_equal([5, 1.5, 7, nil, "wide"], ["5", "1.5", 7, nil, "wide"].map { |value| Conversion.number(value) })
  end

  def test_merged_ranges
    assert_equal %w[A1:B1 $A$2:$A$3], Conversion.merged_ranges(%w[A1:B1 C1 C1:C1 $D$1:d1 $A$2:$A$3])
    assert_nil Conversion.merged_ranges(nil)
  end

  def test_freeze_pane
    [nil, {}, { state: :frozen }, { row: 0, column: 0 }].each { |pane| assert_nil Conversion.freeze_pane(pane) }
    [{ row: 1 }, { row: 0, column: 2 }].each { |pane| assert_equal pane, Conversion.freeze_pane(pane) }
  end
end
