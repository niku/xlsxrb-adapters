# frozen_string_literal: true

# rbs_inline: enabled

require "tempfile"
require "fileutils"
require_relative "styles"

module Xlsxrb
  module Adapters
    module Caxlsx
      # Subclass of StreamWriter that resolves integer style IDs to themselves
      # and supports custom style definitions from Caxlsx::Styles.
      class CaxlsxStreamWriter < Xlsxrb::StreamWriter
        # @return [Hash{Symbol => untyped}, nil]
        attr_accessor :custom_styles_hash

        # Initializes writer with integer style ID pass-through.
        #
        # @param target [String, IO, StringIO] Destination target.
        # @param opts [Hash{Symbol => untyped}] Writer options.
        def initialize(target, **opts)
          super
          @style_name_to_id.default_proc = ->(_h, k) { k.is_a?(Integer) ? k : (Integer(k, exception: false) || nil) }
        end

        # Closes the writer, injecting custom styles if configured.
        #
        # @return [void]
        def close
          return if @closed

          if @custom_styles_hash
            flush_current_sheet
            @style_writer = StyleTable.from_hash(@custom_styles_hash)
            @differential_formats = @custom_styles_hash[:differential_formats] || []
          end
          super
        end

        # Style tables of Caxlsx::Styles under the names that Xlsxrb::StreamWriter#close reads.
        StyleTable = Struct.new(:fonts, :fills, :borders, :xf_entries, :number_formats, :cell_style_formats, :cell_style_names) do
          def self.from_hash(styles)
            new(
              fonts: styles.fetch(:fonts),
              fills: styles.fetch(:fills),
              borders: styles.fetch(:borders),
              xf_entries: styles.fetch(:cell_formats),
              number_formats: styles.fetch(:number_formats),
              cell_style_formats: [],
              cell_style_names: []
            )
          end
        end
        private_constant :StyleTable
      end

      # High-performance streaming worksheet providing Caxlsx DSL ergonomics
      # while streaming row data directly into zip output with O(1) memory.
      class StreamingWorksheet
        # Maps Caxlsx conditional formatting options to the names that xlsxrb takes.
        CONDITIONAL_FORMAT_KEYS = {
          formula: :formulas, dxfId: :differential_format_id, stopIfTrue: :stop_if_true, aboveAverage: :above_average,
          equalAverage: :equal_average, stdDev: :standard_deviation, timePeriod: :time_period
        }.freeze
        CONDITIONAL_FORMAT_FLAGS = %i[stop_if_true above_average equal_average percent bottom].freeze
        private_constant :CONDITIONAL_FORMAT_KEYS, :CONDITIONAL_FORMAT_FLAGS

        # @return [StreamingWorkbook]
        attr_reader :workbook

        # @return [String]
        attr_reader :name

        # @return [Integer]
        attr_reader :row_count

        # @param workbook [StreamingWorkbook]
        # @param name [String]
        # @param stream_writer [CaxlsxStreamWriter]
        def initialize(workbook, name, stream_writer)
          @workbook = workbook
          @name = name
          @stream_writer = stream_writer
          @row_count = 0
          @auto_filter_proxy = nil
          @sheet_view_proxy = nil
        end

        # Appends a row of cells to the active sheet in constant memory.
        #
        # @param values [Array<Object>] Row cell values.
        # @param options [Hash{Symbol => untyped}] Row options (e.g. :style, :height, :offset).
        # @return [self]
        def add_row(values = [], options = {})
          offset = options[:offset]
          if offset&.positive?
            values = Array.new(offset, nil) + values
            options[:style] = Array.new(offset, nil) + options[:style] if options[:style].is_a?(Array)
          end

          style = options[:style]
          style = nil if style.is_a?(Array) && style.compact.empty?

          @stream_writer.row(
            values,
            cell_styles: style,
            height: options[:height],
            hidden: ValueConversion.flag(options[:hidden]) || false,
            custom_height: options[:custom_height] || !options[:height].nil?,
            collapsed: ValueConversion.flag(options[:collapsed]) || false,
            outline_level: options[:outline_level]
          )
          @row_count += 1
          self
        end
        alias << add_row

        # Rows list compatibility stub (streaming worksheets do not retain rows in memory).
        #
        # @return [Array]
        def rows
          []
        end

        # Merges a range of cells.
        #
        # @param range [String, Array<String, Cell>] Cell range or start/end cells.
        # @return [void]
        def merge_cells(range)
          ref = if range.is_a?(Array)
                  r1 = range.first.respond_to?(:r) ? range.first.r : range.first.to_s
                  r2 = range.last.respond_to?(:r) ? range.last.r : range.last.to_s
                  "#{r1}:#{r2}"
                else
                  range.to_s
                end
          @stream_writer.merge(ref) unless ValueConversion.single_cell?(ref)
        end

        # Sets column widths for successive columns.
        #
        # @param widths [Array<Numeric, nil>] Widths in character units.
        # @return [void]
        def column_widths(*widths)
          widths.flatten.each_with_index do |w, idx|
            @stream_writer.column(idx, width: w) if w
          end
        end

        # Sets or returns the auto filter range.
        #
        # @param range [String, nil]
        # @return [String, Object]
        def auto_filter=(range)
          @stream_writer.auto_filter = range.to_s
        end

        # @return [Object] Auto-filter proxy supporting `.range = ...`
        def auto_filter
          @auto_filter ||= Class.new do
            def initialize(writer)
              @writer = writer
            end

            def range=(val)
              @writer.auto_filter = val.to_s
            end
          end.new(@stream_writer)
        end

        # Adds a conditional formatting rule.
        #
        # @param cells [String] Cell range (e.g. "A1:A10").
        # @param rules [Array<Hash>, Hash] Formatting rules.
        # @return [void]
        def add_conditional_formatting(cells, rules)
          rule_list = rules.is_a?(Array) ? rules : [rules]
          rule_list.each do |rule|
            opts = rule.is_a?(Hash) ? rule.transform_keys(CONDITIONAL_FORMAT_KEYS) : {}
            %i[type operator time_period].each { |key| opts[key] = ValueConversion.symbol(opts[key]) if opts.key?(key) }
            CONDITIONAL_FORMAT_FLAGS.each { |key| opts[key] = ValueConversion.flag(opts[key]) if opts.key?(key) }
            %i[color_scale data_bar icon_set].each { |key| opts[key] = opts[key].to_xlsxrb_hash if opts[key].respond_to?(:to_xlsxrb_hash) }
            # A rule that draws a scale, a bar, or icons has neither formulas nor an operator.
            opts = opts.except(:formulas, :operator) if %i[color_scale data_bar icon_set].include?(opts[:type])
            @stream_writer.conditional_format(cells, **opts)
          end
        end

        # Adds a data validation rule.
        #
        # @param cells [String] Cell range.
        # @param data_validation [Hash{Symbol => untyped}]
        # @return [void]
        def add_data_validation(cells, data_validation)
          opts = data_validation.dup
          opts[:allow_blank] = opts.delete(:allowBlank) if opts.key?(:allowBlank)
          opts[:show_input_message] = opts.delete(:showInputMessage) if opts.key?(:showInputMessage)
          opts[:show_error_message] = opts.delete(:showErrorMessage) if opts.key?(:showErrorMessage)
          opts[:hide_drop_down] = opts.delete(:showDropDown) if opts.key?(:showDropDown)
          opts[:hide_drop_down] = opts.delete(:hideDropDown) if opts.key?(:hideDropDown)
          opts[:error_style] = opts.delete(:errorStyle) if opts.key?(:errorStyle)
          opts[:error_title] = opts.delete(:errorTitle) if opts.key?(:errorTitle)
          opts[:prompt_title] = opts.delete(:promptTitle) if opts.key?(:promptTitle)
          opts[:ime_mode] = opts.delete(:imeMode) if opts.key?(:imeMode)
          %i[type operator error_style ime_mode].each do |k|
            opts[k] = ValueConversion.symbol(opts[k]) if opts.key?(k)
          end
          %i[allow_blank show_input_message show_error_message hide_drop_down].each do |k|
            opts[k] = ValueConversion.flag(opts[k]) if opts.key?(k)
          end
          @stream_writer.data_validation(cells, **opts)
        end

        # Configures sheet view and freeze panes.
        #
        # @yield [pane]
        # @return [Object]
        def sheet_view
          @sheet_view ||= Class.new do
            def initialize(writer)
              @writer = writer
            end

            def pane
              pane_obj = Struct.new(:top_left_cell, :state, :x_split, :y_split, :active_pane).new
              yield pane_obj if block_given?
              position = ValueConversion.freeze_pane({ row: pane_obj.y_split, column: pane_obj.x_split })
              @writer.freeze_pane(**position) if position
              pane_obj
            end
          end.new(@stream_writer)
        end
      end

      # High-performance streaming workbook managing worksheets and styles.
      class StreamingWorkbook
        # @return [StreamingPackage]
        attr_reader :package

        # @return [Styles]
        attr_reader :styles

        # @return [Array<StreamingWorksheet>]
        attr_reader :worksheets

        # @return [Boolean]
        attr_reader :date1904

        # @param package [StreamingPackage]
        # @param stream_writer [CaxlsxStreamWriter]
        def initialize(package, stream_writer)
          @package = package
          @stream_writer = stream_writer
          @styles = Styles.new
          @worksheets = []
          @date1904 = false
        end

        # @param v [Boolean]
        def date1904=(v)
          Caxlsx.validate_boolean(v)
          @date1904 = v
          @stream_writer.workbook_properties = { date1904: ValueConversion.flag(v) }
        end

        # Adds a new streaming worksheet to the workbook.
        #
        # @param options [Hash{Symbol => untyped}] Worksheet options.
        # @yield [worksheet]
        # @yieldparam worksheet [StreamingWorksheet]
        # @return [StreamingWorksheet]
        def add_worksheet(options = {}, &)
          name = options[:name] || "Sheet#{@worksheets.size + 1}"
          streaming_sheet = nil

          if block_given?
            @stream_writer.sheet(name) do |proxy|
              streaming_sheet = StreamingWorksheet.new(self, name, proxy)
              @worksheets << streaming_sheet
              yield streaming_sheet
            end
          else
            @stream_writer.sheet(name)
            streaming_sheet = StreamingWorksheet.new(self, name, @stream_writer[name])
            @worksheets << streaming_sheet
          end

          streaming_sheet
        end
      end

      # High-performance streaming package that provides Caxlsx DSL ergonomics
      # while streaming row data directly into zip output with O(1) memory.
      class StreamingPackage
        # @return [StreamingWorkbook]
        attr_reader :workbook

        # Opens a streaming package with block syntax and automatic close.
        #
        # @example
        #   StreamingPackage.open("large.xlsx") do |pkg|
        #     pkg.workbook.add_worksheet(name: "Data") do |sheet|
        #       1_000_000.times { |i| sheet.add_row [i, "Row #{i}"] }
        #     end
        #   end
        #
        # @param target [String, IO, StringIO, nil] File path or writable IO.
        # @param options [Hash{Symbol => untyped}]
        # @yield [package]
        # @return [StreamingPackage, void]
        def self.open(target = nil, **)
          pkg = new(target, **)
          if block_given?
            begin
              yield pkg
            ensure
              pkg.close
            end
          else
            pkg
          end
        end

        # Initializes a streaming package.
        #
        # @param target [String, IO, StringIO, nil] File path or writable IO.
        # @param options [Hash{Symbol => untyped}]
        def initialize(target = nil, **_options)
          if target
            @target = target
            @owns_tempfile = false
            @tempfile = nil
          else
            @tempfile = Tempfile.new(["xlsxrb_stream", ".xlsx"], binmode: true)
            @target = @tempfile.path
            @owns_tempfile = true
          end

          @stream_writer = CaxlsxStreamWriter.new(@target)
          @workbook = StreamingWorkbook.new(self, @stream_writer)
          @closed = false

          return unless block_given?

          begin
            yield self
          ensure
            close
          end
        end

        # Serializes the streaming package to disk.
        #
        # @param output_path [String, nil] Destination file path.
        # @param _options [Hash, Boolean]
        # @param _secondary_options [Hash, nil]
        # @return [Boolean]
        def serialize(output_path = nil, _options = {}, _secondary_options = nil)
          close
          FileUtils.cp(@target, output_path) if output_path && output_path != @target
          true
        end

        # Serializes the workbook to a StringIO instance.
        #
        # @param _old_confirm_valid [Boolean, nil]
        # @param _confirm_valid [Boolean]
        # @param _password [String, nil]
        # @return [StringIO]
        def to_stream(_old_confirm_valid = nil, _confirm_valid: false, _password: nil)
          close
          content = File.binread(@target)
          StringIO.new(content)
        end

        # Finalizes and closes streaming output.
        #
        # @return [void]
        def close
          return if @closed

          styles_hash = @workbook.styles.to_xlsxrb_hash
          @stream_writer.custom_styles_hash = styles_hash if styles_hash
          @stream_writer.close
          @closed = true
        ensure
          if @owns_tempfile && @tempfile && @closed
            begin
              @tempfile.close
            rescue StandardError
              nil
            end
          end
        end
      end
    end
  end
end
