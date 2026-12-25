# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    module Writexlsx
      # Legend value that preserves string equality while supporting Hash #dig for xlsxrb
      class LegendValue < String
        # @param position [String]
        # @param options [Hash{Symbol => untyped}]
        #: (?String position, ?Hash[Symbol, untyped] options) -> void
        def initialize(position = "r", options = {})
          super(position.to_s)
          @options = options
        end

        # @param key [Symbol, String]
        # @param rest [Array<untyped>]
        # @return [untyped]
        #: (Symbol | String key, *untyped rest) -> untyped
        def dig(key, *rest)
          case key
          when :position then to_s
          else
            @options.dig(key, *rest)
          end
        end

        # @param key [Symbol, String]
        # @return [untyped]
        #: (Symbol | String key) -> untyped
        def [](key)
          case key
          when :position then to_s
          else
            @options[key]
          end
        end
      end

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
                       when "col", "column" then :col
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

          mapped_series = @series.map do |s|
            series_hash = s.dup
            series_hash[:categories] ||= series_hash.delete(:cat_ref) if series_hash.key?(:cat_ref)
            series_hash[:values] ||= series_hash.delete(:val_ref) if series_hash.key?(:val_ref)
            series_hash[:secondary_axis] = true if s[:y2_axis] == 1 || s[:y2_axis] == true || s[:axis] == 2 || s[:axis] == :secondary || s[:secondary_axis]
            series_hash
          end

          if @combined_charts && !@combined_charts.empty?
            @combined_charts.each do |comb|
              comb_type = comb.default_chart_type
              comb.series.each do |s|
                series_hash = s.dup
                series_hash[:categories] ||= series_hash.delete(:cat_ref) if series_hash.key?(:cat_ref)
                series_hash[:values] ||= series_hash.delete(:val_ref) if series_hash.key?(:val_ref)
                series_hash[:type] ||= comb_type
                series_hash[:secondary_axis] = true if s[:y2_axis] == 1 || s[:y2_axis] == true || s[:axis] == 2 || s[:axis] == :secondary || s[:secondary_axis]
                mapped_series << series_hash
              end
            end
          end

          legend_val = if @legend.empty?
                         nil
                       else
                         pos = if @legend.is_a?(Hash)
                                 @legend[:position] || "r"
                               else
                                 @legend.to_s
                               end
                         opts = @legend.is_a?(Hash) ? @legend : { position: pos }
                         LegendValue.new(pos, opts)
                       end

          res = {
            type: chart_type,
            title: title_str,
            series: mapped_series,
            cat_axis_title: cat_title,
            val_axis_title: val_title,
            legend: legend_val,
            style: @style_id
          }

          sec_axis = @y2_axis || @combined_charts&.map { |c| c.instance_variable_get(:@y2_axis) }&.compact&.first
          if sec_axis && !sec_axis.empty?
            val2_title = sec_axis[:name] || sec_axis[:title]
            res[:secondary_value_axis] = { title: val2_title, name: val2_title }.compact.merge(sec_axis)
          end

          res.compact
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
