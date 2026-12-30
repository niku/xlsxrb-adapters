# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    module Writexlsx
      # Represents a chart object in WriteXLSX
      class Chart
        include Utility::CellReference

        # @return [Object]
        attr_accessor :workbook

        # @return [String, Symbol]
        attr_accessor :type

        # @return [String, Symbol, nil]
        attr_accessor :subtype

        # @return [Array<Hash{Symbol => untyped}>]
        attr_accessor :series

        # @return [Hash{Symbol => untyped}]
        attr_accessor :title

        # @return [Hash{Symbol => untyped}]
        attr_accessor :x_axis

        # @return [Hash{Symbol => untyped}]
        attr_accessor :y_axis

        # @return [Hash{Symbol => untyped}]
        attr_accessor :legend

        # @return [Integer, nil]
        attr_accessor :style_id

        # @return [Numeric, nil]
        attr_accessor :width

        # @return [Numeric, nil]
        attr_accessor :height

        # @return [Numeric, nil]
        attr_accessor :x_scale

        # @return [Numeric, nil]
        attr_accessor :y_scale

        # @return [Object, nil]
        attr_accessor :palette

        # @return [String, nil]
        attr_accessor :name

        # @return [Integer, nil]
        attr_accessor :index

        # @return [Boolean, nil]
        attr_accessor :embedded

        # @param workbook_or_subtype [Object, nil]
        # @param options [Hash{Symbol => untyped}]
        #: (?untyped workbook_or_subtype, ?Hash[Symbol, untyped] options) -> void
        def initialize(workbook_or_subtype = nil, options = {})
          if workbook_or_subtype.is_a?(Hash)
            options = workbook_or_subtype
            @workbook = nil
            @subtype = options[:subtype]
          elsif workbook_or_subtype.is_a?(String) || workbook_or_subtype.is_a?(Symbol)
            @subtype = workbook_or_subtype
            @workbook = nil
          else
            @workbook = workbook_or_subtype
            @subtype = options[:subtype]
          end

          @type = options[:type] || default_chart_type
          @series = []
          @title = {}
          @x_axis = {}
          @y_axis = {}
          @legend = {}
          @style_id = 2
          @width = 480
          @height = 288
          @x_scale = 1
          @y_scale = 1
        end

        def default_chart_type
          :column
        end

        # Adds a data series to the chart
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
        def add_series(options = {})
          s = {
            categories: aref_to_formula(options[:categories]),
            values: aref_to_formula(options[:values]),
            name: aref_to_formula(options[:name])
          }.compact
          s[:line] = options[:line] if options[:line]
          s[:fill] = options[:fill] if options[:fill]
          s[:y2_axis] = options[:y2_axis] if options[:y2_axis]
          s[:axis] = options[:axis] if options[:axis]
          @series << s
          s
        end

        # Combines another chart into this chart
        #
        # @param chart [Chart]
        # @return [Chart]
        #: (Chart chart) -> Chart
        def combine(chart)
          @combined_charts ||= []
          @combined_charts << chart
          chart
        end

        # Sets the secondary X axis options
        #
        # @param options [Hash{Symbol => untyped}, String]
        # @return [Hash{Symbol => untyped}]
        #: (?untyped options) -> Hash[Symbol, untyped]
        def set_x2_axis(options = {})
          opts = options.is_a?(Hash) ? options : { name: options.to_s }
          @x2_axis = opts
        end

        # Sets the secondary Y axis options
        #
        # @param options [Hash{Symbol => untyped}, String]
        # @return [Hash{Symbol => untyped}]
        #: (?untyped options) -> Hash[Symbol, untyped]
        def set_y2_axis(options = {})
          opts = options.is_a?(Hash) ? options : { name: options.to_s }
          @y2_axis = opts
        end

        # Sets the data table options
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
        def set_table(options = {})
          @table = options
        end

        # Sets up/down bars
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
        def set_up_down_bars(options = {})
          @up_down_bars = options
        end

        # Sets rotation
        #
        # @param rotation [Integer]
        # @return [Integer]
        #: (Integer rotation) -> Integer
        def set_rotation(rotation)
          @rotation = rotation
        end

        # Sets high-low lines
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
        def set_high_low_lines(options = {})
          @high_low_lines = options
        end

        # Sets drop lines
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
        def set_drop_lines(options = {})
          @drop_lines = options
        end

        # Sets hole size for doughnut charts
        #
        # @param size [Integer]
        # @return [Integer]
        #: (Integer size) -> Integer
        def set_hole_size(size)
          @hole_size = size
        end

        # Sets chart area options
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
        def set_chartarea(options = {})
          @chartarea = options
        end

        # Sets the chart title options
        #
        # @param options [Hash{Symbol => untyped}, String]
        # @return [Hash{Symbol => untyped}]
        #: (?untyped options) -> Hash[Symbol, untyped]
        def set_title(options = {})
          opts = options.is_a?(Hash) ? options : { name: options.to_s }
          @title = opts
        end

        # Sets the X axis options
        #
        # @param options [Hash{Symbol => untyped}, String]
        # @return [Hash{Symbol => untyped}]
        #: (?untyped options) -> Hash[Symbol, untyped]
        def set_x_axis(options = {})
          opts = options.is_a?(Hash) ? options : { name: options.to_s }
          @x_axis = opts
        end

        # Sets the Y axis options
        #
        # @param options [Hash{Symbol => untyped}, String]
        # @return [Hash{Symbol => untyped}]
        #: (?untyped options) -> Hash[Symbol, untyped]
        def set_y_axis(options = {})
          opts = options.is_a?(Hash) ? options : { name: options.to_s }
          @y_axis = opts
        end

        # Sets the legend options
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
        def set_legend(options = {})
          @legend = options
        end

        # Sets the chart style preset ID
        #
        # @param style_id [Integer]
        # @return [Integer]
        #: (?Integer style_id) -> Integer
        def set_style(style_id = 2)
          @style_id = style_id
        end

        # Sets the dimensions / scaling of the chart
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (Hash[Symbol, untyped] options) -> void
        def set_size(options = {})
          @width = options[:width] if options[:width]
          @height = options[:height] if options[:height]
          @x_scale = options[:x_scale] if options[:x_scale]
          @y_scale = options[:y_scale] if options[:y_scale]
        end

        # Compiles this chart into an options hash for xlsxrb
        #
        # @return [Hash{Symbol => untyped}]
        #: () -> Hash[Symbol, untyped]
        def to_chart_options
          chart_type = case @type.to_s.downcase
                       when "col", "column" then :column
                       when "bar" then :bar
                       when "line" then :line
                       when "pie" then :pie
                       when "scatter" then :scatter
                       when "area" then :area
                       when "radar" then :radar
                       when "doughnut" then :doughnut
                       else @type.to_sym
                       end

          title_str = @title[:name] || @title[:title]
          cat_title = @x_axis[:name] || @x_axis[:title]
          val_title = @y_axis[:name] || @y_axis[:title]

          mapped_series = @series.map { |s| series_for_xlsxrb(s) }
          @combined_charts&.each do |comb|
            mapped_series.concat(comb.series.map { |s| series_for_xlsxrb(s, type: comb.default_chart_type) })
          end

          sec_axis = @y2_axis || @combined_charts&.filter_map { |c| c.instance_variable_get(:@y2_axis) }&.first

          {
            type: chart_type,
            title: title_str,
            series: mapped_series,
            category_axis: ({ title: cat_title } if cat_title),
            value_axis: ({ title: val_title } if val_title),
            secondary_value_axis: ({ title: sec_axis[:name] || sec_axis[:title] }.compact if sec_axis && !sec_axis.empty?),
            legend: legend_for_xlsxrb,
            style: @style_id
          }.compact
        end

        # Factory method to create appropriate Chart subclass instance
        #
        # @param type [String, Symbol]
        # @param subtype [String, Symbol, nil]
        # @return [Chart]
        #: (untyped type, ?untyped subtype) -> Chart
        def self.factory(type, subtype = nil)
          t = type.to_s.sub(/^Chart::/i, "").capitalize
          klass = case t
                  when "Area" then Area
                  when "Bar" then Bar
                  when "Column", "Col" then Column
                  when "Line" then Line
                  when "Pie" then Pie
                  when "Scatter" then Scatter
                  when "Radar" then Radar
                  when "Doughnut" then Doughnut
                  when "Stock" then Stock
                  else Chart
                  end
          chart = klass.allocate
          chart.send(:initialize, nil, type: type, subtype: subtype)
          chart
        end

        private

        LEGEND_POSITIONS = {
          "b" => :bottom, "bottom" => :bottom, "l" => :left, "left" => :left, "r" => :right, "right" => :right,
          "t" => :top, "top" => :top, "tr" => :top_right, "top_right" => :top_right
        }.freeze
        private_constant :LEGEND_POSITIONS

        # Maps write_xlsx dash types to canonical xlsxrb Symbols; the other names are the same.
        DASH_TYPES = {
          round_dot: :system_dot, square_dot: :system_dash, long_dash: :large_dash, long_dash_dot: :large_dash_dot, long_dash_dot_dot: :large_dash_dot_dot
        }.freeze
        private_constant :DASH_TYPES

        # @return [Hash, false, nil] Legend attributes, false for a chart without a legend, or nil for the default one.
        #: () -> (Hash[Symbol, untyped] | false | nil)
        def legend_for_xlsxrb
          return nil if @legend.nil? || @legend.empty?

          position = (@legend.is_a?(Hash) ? @legend[:position] || "right" : @legend).to_s
          return false if position == "none"

          overlay = position.start_with?("overlay_") || nil
          { position: LEGEND_POSITIONS.fetch(position.delete_prefix("overlay_"), :right), overlay: overlay }.compact
        end

        # @param series [Hash] Series options stored by #add_series.
        # @param type [Symbol, nil] Type of the series in a combined chart.
        # @return [Hash]
        #: (Hash[Symbol, untyped] series, ?type: Symbol?) -> Hash[Symbol, untyped]
        def series_for_xlsxrb(series, type: nil)
          secondary = [1, true].include?(series[:y2_axis]) || [2, :secondary].include?(series[:axis]) || series[:secondary_axis]
          {
            name: series[:name],
            categories: reference_for_xlsxrb(series[:categories] || series[:cat_ref]),
            values: reference_for_xlsxrb(series[:values] || series[:val_ref]),
            type: series[:type] || type,
            secondary_axis: secondary ? true : nil,
            line: line_for_xlsxrb(series[:line]),
            fill: fill_for_xlsxrb(series[:fill])
          }.compact
        end

        #: (untyped reference) -> untyped
        def reference_for_xlsxrb(reference)
          reference.is_a?(String) ? reference.delete_prefix("=") : reference
        end

        # @param line [Hash, nil]
        # @return [Hash, nil]
        #: (Hash[Symbol, untyped]? line) -> Hash[Symbol, untyped]?
        def line_for_xlsxrb(line)
          return nil unless line
          return { none: true } if [1, true].include?(line[:none])

          dash = line[:dash_type]&.to_sym
          { color: Colors.to_hex(line[:color]), width: line[:width], dash: DASH_TYPES.fetch(dash, dash) }.compact
        end

        # @param fill [Hash, nil]
        # @return [Hash, nil]
        #: (Hash[Symbol, untyped]? fill) -> Hash[Symbol, untyped]?
        def fill_for_xlsxrb(fill)
          return nil unless fill
          return { none: true } if [1, true].include?(fill[:none])

          { color: Colors.to_hex(fill[:color]) }.compact
        end

        #: (untyped data) -> untyped
        def aref_to_formula(data)
          return data unless data.is_a?(Array)

          if data.size == 5
            xl_range_formula(data[0].to_s, data[1].to_i, data[2].to_i, data[3].to_i, data[4].to_i)
          elsif data.size == 3
            sheet = quote_sheetname(data[0].to_s)
            cell = xl_rowcol_to_cell(data[1].to_i, data[2].to_i, true, true)
            "=#{sheet}!#{cell}"
          else
            data
          end
        end

        # Subclasses for WriteXLSX chart types
        class Area < Chart
          def default_chart_type = :area
        end

        class Bar < Chart
          def default_chart_type = :bar
        end

        class Column < Chart
          def default_chart_type = :column
        end

        class Line < Chart
          def default_chart_type = :line
        end

        class Pie < Chart
          def default_chart_type = :pie
        end

        class Scatter < Chart
          def default_chart_type = :scatter
        end

        class Radar < Chart
          def default_chart_type = :radar
        end

        class Doughnut < Chart
          def default_chart_type = :doughnut
        end

        class Stock < Chart
          def default_chart_type = :stock
        end
      end
    end
  end
end
