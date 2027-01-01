# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    # Converts the values that peer gems accept into the ones that the xlsxrb value objects accept.
    #
    # The peer gems write most options into the file as they are given, so they take the words of the file and several
    # spellings of a flag or a number. The xlsxrb value objects take a Symbol, true or false, and a number.
    module ValueConversion
      TRUE_VALUES = [true, 1, "1", "true", :true].freeze # rubocop:disable Lint/BooleanSymbol
      FALSE_VALUES = [false, 0, "0", "false", :false].freeze # rubocop:disable Lint/BooleanSymbol
      # The words of the icon sets start with a digit, such as "3Arrows".
      DIGIT_NAMES = { "3" => "three", "4" => "four", "5" => "five" }.freeze
      private_constant :TRUE_VALUES, :FALSE_VALUES, :DIGIT_NAMES

      # @param word [String, Symbol, nil] A word of the file, such as "greaterThan".
      # @return [Symbol, nil] The Symbol of xlsxrb, such as :greater_than.
      #: ((String | Symbol)? word) -> Symbol?
      def self.symbol(word)
        return nil if word.nil?

        word.to_s.sub(/\A[345](?=[A-Z])/, DIGIT_NAMES).gsub(/([a-z\d])([A-Z])/, '\1_\2').downcase.to_sym
      end

      # @param value [Object] A flag, such as true, 1, or "0".
      # @return [Object] true or false, or the value itself if it is no flag.
      #: (untyped value) -> untyped
      def self.flag(value)
        return true if TRUE_VALUES.include?(value)
        return false if FALSE_VALUES.include?(value)

        value
      end

      # @param value [Object] A number, or a String with one.
      # @return [Object] The number, or the value itself if it is no number.
      #: (untyped value) -> untyped
      def self.number(value)
        return value unless value.is_a?(String)

        Integer(value, 10, exception: false) || Float(value, exception: false) || value
      end

      # Leaves out the ranges of a single cell, which merge nothing.
      #
      # @param ranges [Array<String>, nil]
      # @return [Array<String>, nil]
      #: (Array[String]? ranges) -> Array[String]?
      def self.merged_ranges(ranges)
        ranges&.reject { |range| single_cell?(range) }
      end

      # @param range [String]
      # @return [Boolean]
      #: (String range) -> bool
      def self.single_cell?(range)
        range.delete("$").upcase.split(":").uniq.one?
      end

      # @param pane [Hash, Xlsxrb::Elements::FreezePane, nil] Position of a frozen pane.
      # @return [Hash, Xlsxrb::Elements::FreezePane, nil] nil if it freezes neither rows nor columns.
      #: (untyped pane) -> untyped
      def self.freeze_pane(pane)
        row, column = pane.is_a?(Hash) ? pane.values_at(:row, :column) : [pane&.row, pane&.column]
        pane if row.to_i.positive? || column.to_i.positive?
      end
    end
  end
end
