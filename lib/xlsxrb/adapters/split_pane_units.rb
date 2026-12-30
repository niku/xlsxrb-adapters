# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    # Converts the split positions of libxlsxwriter-style APIs into the points that xlsxrb expects.
    #
    # Excel::Writer::XLSX, write_xlsx, and libxlsxwriter take the vertical position in points (row height units) and
    # the horizontal position in character units (column width units), and add the size of the row and column headers.
    module SplitPaneUnits
      ROW_HEADER_POINTS = 19.5
      COLUMN_HEADER_POINTS = 15.0
      MAX_DIGIT_WIDTH = 7
      PADDING = 5

      # @param height [Numeric, nil] Distance from the top in row height units.
      # @return [Float, nil] Distance from the top in points, or nil without a horizontal split.
      #: (Numeric? height) -> Float?
      def self.vertical_points(height)
        return nil unless height&.positive?

        ((20 * height) + (20 * COLUMN_HEADER_POINTS)).to_i / 20.0
      end

      # @param width [Numeric, nil] Distance from the left in column width units.
      # @return [Float, nil] Distance from the left in points, or nil without a vertical split.
      #: (Numeric? width) -> Float?
      def self.horizontal_points(width)
        return nil unless width&.positive?

        pixels = width < 1 ? ((width * 12) + 0.5).to_i : ((width * MAX_DIGIT_WIDTH) + 0.5).to_i + PADDING
        (pixels * 3 / 4) + ROW_HEADER_POINTS
      end
    end
  end
end
