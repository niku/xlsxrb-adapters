# frozen_string_literal: true

# rbs_inline: enabled

require "fileutils"
require "stringio"
require "xlsxrb"
require_relative "constants"
require_relative "colors"
require_relative "utility"
require_relative "format"
require_relative "worksheet"
require_relative "chart"

module Xlsxrb
  module Adapters
    module Writexlsx
      # Represents a shape object in WriteXLSX
      class Shape
        attr_accessor :properties, :id, :element, :row_start, :column_start,
                      :text, :start, :end, :adjustments, :name, :align, :valign

        # @param properties [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] properties) -> void
        def initialize(properties = {})
          @properties = properties.dup
          properties.each do |k, v|
            instance_variable_set(:"@#{k}", v)
          end
        end

        # @return [Symbol, String]
        #: () -> (Symbol | String)
        def type
          @type || @properties[:type] || :rect
        end

        # @param v [Symbol, String]
        # @return [Symbol, String]
        #: (Symbol | String v) -> (Symbol | String)
        def type=(v)
          @type = v
          @properties[:type] = v
        end

        def method_missing(name, *args)
          if name.to_s.end_with?("=")
            key = name.to_s.chomp("=").to_sym
            @properties[key] = args.first
            instance_variable_set(:"@#{key}", args.first)
          else
            @properties[name]
          end
        end

        def respond_to_missing?(_name, _include_private = false)
          true
        end
      end

      # Represents a workbook in WriteXLSX
      class Workbook
        include Utility::Common
        include Utility::CellReference
        include Utility::DateTime

        # Maps the type names of #set_custom_property to xlsxrb Symbols.
        CUSTOM_PROPERTY_TYPES = {
          "text" => :string, "date" => :date, "number" => :float, "number_int" => :integer, "bool" => :boolean
        }.freeze #: Hash[String, Symbol]

        # Built-in OpenXML number format mappings
        BUILTIN_NUM_FMTS = {
          "0" => 1,
          "0.00" => 2,
          "#,##0" => 3,
          "#,##0.00" => 4,
          "0%" => 9,
          "0.00%" => 10,
          "0.00E+00" => 11,
          "mm-dd-yy" => 14,
          "d-mmm-yy" => 15,
          "d-mmm" => 16,
          "mmm-yy" => 17,
          "h:mm AM/PM" => 18,
          "h:mm:ss AM/PM" => 19,
          "h:mm" => 20,
          "h:mm:ss" => 21,
          "m/d/yy h:mm" => 22
        }.freeze

        # @return [Object]
        attr_reader :file

        # @return [Array<Worksheet>]
        attr_reader :worksheets
        alias sheets worksheets

        # @return [Array<Format>]
        attr_reader :formats

        # @return [Array<Chart>]
        attr_reader :charts

        # @return [Colors]
        attr_reader :palette

        # @return [Format]
        attr_reader :default_url_format

        # @return [Boolean]
        attr_accessor :strings_to_urls

        # @return [Hash{Symbol => untyped}]
        attr_reader :doc_properties

        # @return [Array<Hash{Symbol => untyped}>]
        attr_reader :custom_properties

        # @return [Array<Hash{Symbol => untyped}>]
        attr_reader :defined_names

        # @return [String]
        attr_accessor :comments_author

        # @return [Integer, nil]
        attr_accessor :activesheet

        # @return [Integer, nil]
        attr_accessor :firstsheet

        # @return [Integer, nil]
        attr_accessor :tab_ratio

        # @param file [String, Pathname, IO, StringIO, nil]
        # @param options [Hash{Symbol => untyped}]
        #: (?untyped file, ?Hash[Symbol, untyped] options) -> void
        def initialize(file = nil, options = {})
          @file = file
          @options = options.dup
          @date_1904 = options[:date_1904] ? true : false
          @strings_to_urls = options[:strings_to_urls].nil? || options[:strings_to_urls]
          @tempdir = options[:tempdir]

          @worksheets = []
          @formats = []
          @charts = []
          @defined_names = []
          @doc_properties = {}
          @custom_properties = []
          @palette = Colors.new
          @fileclosed = false
          @comments_author = ""

          @default_url_format = add_format(color: "blue", underline: 1)
        end

        # Sets default comments author
        #
        # @param author [String]
        # @return [String]
        #: (String author) -> String
        def set_comments_author(author)
          @comments_author = author
        end

        # Returns whether 1904 date system is active
        #
        # @return [Boolean]
        #: () -> bool
        def date_1904?
          @date_1904
        end

        # Sets whether 1904 date system is active
        #
        # @param val [Boolean]
        # @return [Boolean]
        #: (?bool val) -> bool
        def set_1904(val = true)
          @date_1904 = [true, 1].include?(val)
        end

        # Adds a new worksheet to the workbook
        #
        # @param name [String, nil]
        # @yield [worksheet]
        # @return [Worksheet]
        #: (?String? name) ?{ (Worksheet) -> void } -> Worksheet
        def add_worksheet(name = nil)
          target_name = if name.nil? || name.to_s.empty?
                          "Sheet#{@worksheets.size + 1}"
                        else
                          name.to_s
                        end

          ws = Worksheet.new(self, target_name, @worksheets.size)
          @worksheets << ws
          yield ws if block_given?
          ws
        end

        # Returns the names of all worksheets in the workbook.
        #
        # @return [Array<String>]
        #: () -> Array[String]
        def sheet_names
          @worksheets.map(&:name)
        end

        # Adds a new format to the workbook
        #
        # @param properties [Hash{Symbol => untyped}]
        # @return [Format]
        #: (?Hash[Symbol, untyped] properties) -> Format
        def add_format(properties = {})
          fmt = Format.new(self, properties)
          @formats << fmt
          fmt
        end

        # Adds a chart to the workbook
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [Chart]
        #: (?Hash[Symbol, untyped] options) -> Chart
        def add_chart(options = {})
          ch = Chart.factory(options[:type] || :column, options[:subtype])
          ch.instance_variable_set(:@workbook, self)
          ch.palette = @palette
          @charts << ch
          ch
        end

        # Adds a chartsheet to the workbook
        #
        # @param name [String, nil]
        # @return [Worksheet]
        def add_chartsheet(name = nil)
          add_worksheet(name)
        end

        # Defines a global or local defined name / named range
        #
        # @param name [String]
        # @param formula [String]
        # @return [void]
        #: (String name, String formula) -> void
        def define_name(name, formula)
          name_str = name.to_s
          val_str = formula.to_s
          local_sheet = nil
          if name_str.include?("!")
            parts = name_str.split("!", 2)
            local_sheet = parts[0].delete("'")
            name_str = parts[1]
          end
          entry = { name: name_str, value: val_str }
          entry[:local_sheet_name] = local_sheet if local_sheet
          @defined_names << entry
        end

        # Sets document properties
        #
        # @param properties [Hash{Symbol => untyped}]
        # @return [void]
        def set_properties(properties)
          return unless properties.is_a?(Hash)

          @doc_properties.merge!(properties)
        end

        # Sets a custom document property
        #
        # @param name [String]
        # @param value [Object]
        # @param type [Symbol, String, nil]
        # @return [void]
        def set_custom_property(name, value, type = nil)
          type ||= custom_property_type(value)
          value = case type.to_s
                  when "number", "number_int" then ValueConversion.number(value)
                  when "bool" then Utility.ptrue?(value)
                  else value
                  end
          @custom_properties << { name: name.to_s, value: value, type: CUSTOM_PROPERTY_TYPES.fetch(type.to_s, type) }
        end

        # Sets window size
        def set_size(width, height)
          @window_width = width
          @window_height = height
        end

        # Creates a new shape
        #
        # @param properties [Hash{Symbol => untyped}]
        # @return [Shape]
        #: (?Hash[Symbol, untyped] properties) -> Shape
        def add_shape(properties = {})
          shape = Shape.new(properties)
          @shapes ||= []
          @shapes << shape
          shape
        end

        # Sets tab ratio
        def set_tab_ratio(ratio)
          @tab_ratio = ratio
        end

        # Sets calculation mode
        def set_calc_mode(mode)
          @calc_mode = mode
        end

        # Adds a VBA project binary
        #
        # @param vba_project [String]
        # @return [String]
        #: (String vba_project) -> String
        def add_vba_project(vba_project)
          @vba_project = vba_project
        end

        # Sets VBA code name for the workbook
        #
        # @param vba_codename [String, nil]
        # @return [String]
        #: (?String? vba_codename) -> String
        def set_vba_name(vba_codename = nil)
          @vba_codename = vba_codename || "ThisWorkbook"
        end

        # Sets the Excel read-only recommended save option
        #
        # @return [Integer]
        #: () -> Integer
        def read_only_recommended
          @read_only = 2
        end

        # Looks up worksheet by name
        #
        # @param name [String, nil]
        # @return [Worksheet, nil]
        #: (?String? name) -> Worksheet?
        def worksheet_by_name(name = nil)
          return nil if name.nil?

          @worksheets.find { |ws| ws.name == name }
        end
        alias get_worksheet_by_name worksheet_by_name

        # Closes the workbook and serializes contents
        #
        # @return [void]
        #: () -> void
        def close
          return if @fileclosed

          raise "'' must be valid filename String of IO object." if @file.nil?

          @fileclosed = true
          add_default_worksheet
          elements_wb = to_xlsxrb

          if @file.is_a?(String) || (defined?(Pathname) && @file.is_a?(Pathname))
            fn = @file.to_s
            FileUtils.mkdir_p(File.dirname(fn))
            Xlsxrb.write(fn, elements_wb)
          else
            Xlsxrb.write(@file, elements_wb)
          end
        end

        # Finalizes workbook and returns binary content string
        #
        # @return [String]
        #: () -> String
        def read_string
          if @file.nil?
            add_default_worksheet
            elements_wb = to_xlsxrb
            sio = StringIO.new
            Xlsxrb.write(sio, elements_wb)
            return sio.string
          end

          close unless @fileclosed

          if @file.respond_to?(:string)
            @file.string
          elsif @file.is_a?(String) || (defined?(Pathname) && @file.is_a?(Pathname))
            File.binread(@file.to_s)
          elsif @file.respond_to?(:rewind) && @file.respond_to?(:read)
            @file.rewind
            @file.read
          else
            ""
          end
        end

        # Converts mutable workbook into an immutable Xlsxrb::Elements::Workbook
        #
        # @return [Xlsxrb::Elements::Workbook]
        #: () -> Xlsxrb::Elements::Workbook
        def to_xlsxrb
          styles_def, style_map = compile_styles

          elements_sheets = @worksheets.map { |ws| ws.to_xlsxrb(style_map) }

          core_props = {
            title: @doc_properties[:title],
            creator: @doc_properties[:author],
            subject: @doc_properties[:subject],
            category: @doc_properties[:category],
            keywords: @doc_properties[:keywords],
            description: @doc_properties[:comments],
            content_status: @doc_properties[:status]
          }.compact

          app_props = {
            company: @doc_properties[:company],
            manager: @doc_properties[:manager]
          }.compact

          active_idx = @worksheets.index { |ws| ws.instance_variable_get(:@active) } || @activesheet
          wb_props = {}
          wb_props[:date1904] = true if @date_1904
          wb_props[:code_name] = @vba_codename if @vba_codename
          wb_view = {}
          wb_view[:active_sheet_index] = active_idx if active_idx
          wb_view[:tab_ratio] = @tab_ratio.to_i if @tab_ratio
          wb_view[:first_sheet_index] = @firstsheet if @firstsheet

          Xlsxrb::Elements::Workbook.new(
            sheets: elements_sheets,
            styles: styles_def,
            defined_names: @defined_names.empty? ? nil : @defined_names,
            core_properties: core_props.empty? ? nil : core_props,
            app_properties: app_props.empty? ? nil : app_props,
            custom_properties: @custom_properties.empty? ? nil : @custom_properties,
            workbook_properties: wb_props.empty? ? nil : wb_props,
            workbook_view: wb_view.empty? ? nil : wb_view,
            date1904: @date_1904 ? true : false
          )
        end

        # Builds a WriteXLSX::Workbook instance from an Xlsxrb::Elements::Workbook
        #
        # @param xlsxrb_workbook [Xlsxrb::Elements::Workbook]
        # @param file [Object, nil]
        # @param options [Hash{Symbol => untyped}]
        # @return [Workbook]
        def self.from_xlsxrb(xlsxrb_workbook, file = nil, options = {})
          wb = xlsxrb_workbook
          target_file = file || StringIO.new
          adapter = new(target_file, options)

          wb.sheets.each do |sheet|
            ws = adapter.add_worksheet(sheet.name)
            sheet.rows.each do |row|
              row.cells.each do |cell|
                next if cell.nil? || (cell.value.nil? && cell.formula.nil?)

                if cell.formula
                  ws.write_formula(cell.row_index, cell.column_index, cell.formula.expression)
                else
                  ws.write(cell.row_index, cell.column_index, cell.value)
                end
              end
            end
          end

          adapter
        end

        private

        # write_xlsx adds a default worksheet when none were added.
        #: () -> void
        def add_default_worksheet
          add_worksheet if @worksheets.empty?
        end

        def compile_styles
          default_font = { name: "Calibri", size: 11, family: 2 }
          fonts_list = [default_font]
          fills_list = [{ pattern_type: "none" }, { pattern_type: "gray125" }]
          borders_list = [{}]
          num_fmts_list = []
          xf_entries_list = [{ number_format_id: 0, font_id: 0, fill_id: 0, border_id: 0 }]
          style_map = {}

          custom_num_fmt_id = 165
          num_fmt_cache = {}

          all_formats = @formats.dup
          @worksheets.each do |ws|
            # Gather formats from worksheet if not already registered
            formats_used = ws.instance_variable_get(:@formats_used)
            formats_used = ws.instance_variable_get(:@table).values.map(&:format).compact if formats_used.nil? || formats_used.empty?
            row_formats = ws.instance_variable_get(:@set_rows).values.map { |r| r[:format] }.compact
            col_formats = ws.instance_variable_get(:@col_info).values.map { |c| c[:format] }.compact
            all_formats.concat(formats_used)
            all_formats.concat(row_formats)
            all_formats.concat(col_formats)
          end
          all_formats.uniq!

          all_formats.each do |fmt|
            next if style_map.key?(fmt)

            # Font
            font_key = compile_font_key(fmt)
            font_id = fonts_list.index(font_key) || (fonts_list << font_key
                                                     fonts_list.size - 1)

            # Fill
            fill_key = compile_fill_key(fmt)
            fill_id = if fill_key
                        fills_list.index(fill_key) || (fills_list << fill_key
                                                       fills_list.size - 1)
                      else
                        0
                      end

            # Border
            border_key = compile_border_key(fmt)
            border_id = if border_key
                          borders_list.index(border_key) || (borders_list << border_key
                                                             borders_list.size - 1)
                        else
                          0
                        end

            # Number Format
            num_fmt_id = resolve_num_fmt(fmt, num_fmt_cache, num_fmts_list, custom_num_fmt_id)
            custom_num_fmt_id += 1 if num_fmt_id >= custom_num_fmt_id

            # Alignment
            alignment_hash = compile_alignment(fmt)

            xf = {
              number_format_id: num_fmt_id,
              font_id: font_id,
              fill_id: fill_id,
              border_id: border_id,
              alignment: alignment_hash
            }.compact

            xf_id = xf_entries_list.size
            xf_entries_list << xf
            style_map[fmt] = xf_id
            fmt.xf_index = xf_id
          end

          styles_hash = {
            fonts: fonts_list,
            fills: fills_list,
            borders: borders_list,
            number_formats: num_fmts_list,
            cell_formats: xf_entries_list
          }

          [styles_hash, style_map]
        end

        # Returns the type that write_xlsx gives a custom property without one.
        #
        #: (untyped value) -> String?
        def custom_property_type(value)
          return nil unless value.is_a?(String)

          case value
          when /\A\d+\z/ then "number_int"
          when /\A[+-]?(?=\d|\.\d)\d*(?:\.\d*)?(?:[Ee][+-]?\d+)?\z/ then "number"
          end
        end

        def compile_font_key(fmt)
          sz = fmt.size&.positive? ? fmt.size : 11
          u_val = if fmt.underline?
                    fmt.underline == 2 ? "double" : true
                  end

          color_hex = Colors.to_hex(fmt.font_color)

          {
            name: fmt.font || "Calibri",
            size: sz,
            bold: fmt.bold? || nil,
            italic: fmt.italic? || nil,
            underline: u_val,
            strike: fmt.strikeout? || nil,
            outline: fmt.outline? || nil,
            shadow: fmt.shadow? || nil,
            color: color_hex
          }.compact
        end

        def compile_fill_key(fmt)
          return nil unless fmt.has_fill?

          pattern = fmt.pattern ? fmt.pattern.to_s : "solid"
          pattern = "solid" if pattern == "1"
          fg = Colors.to_hex(fmt.fg_color)
          bg = Colors.to_hex(fmt.bg_color)

          {
            pattern_type: pattern,
            foreground_color: fg || bg,
            background_color: bg || fg
          }.compact
        end

        def compile_border_key(fmt)
          return nil unless fmt.has_border?

          res = {}
          res[:bottom] = { style: fmt.bottom, color: Colors.to_hex(fmt.bottom_color) }.compact if fmt.bottom
          res[:top] = { style: fmt.top, color: Colors.to_hex(fmt.top_color) }.compact if fmt.top
          res[:left] = { style: fmt.left, color: Colors.to_hex(fmt.left_color) }.compact if fmt.left
          res[:right] = { style: fmt.right, color: Colors.to_hex(fmt.right_color) }.compact if fmt.right
          res[:diagonal] = { style: fmt.diag_border, color: Colors.to_hex(fmt.diag_color) }.compact if fmt.diag_border
          res.empty? ? nil : res
        end

        def resolve_num_fmt(fmt, cache, num_fmts_list, current_custom_id)
          return fmt.num_format_index if fmt.num_format_index

          code = fmt.num_format
          return 0 if code.nil? || code.empty?

          return BUILTIN_NUM_FMTS[code] if BUILTIN_NUM_FMTS.key?(code)

          if cache.key?(code)
            cache[code]
          else
            new_id = current_custom_id
            num_fmts_list << { number_format_id: new_id, format_code: code }
            cache[code] = new_id
            new_id
          end
        end

        def compile_alignment(fmt)
          h_align = case fmt.text_h_align
                    when 1 then "left"
                    when 2 then "center"
                    when 3 then "right"
                    when 4 then "fill"
                    when 5 then "justify"
                    when 6 then "centerContinuous"
                    when 7 then "distributed"
                    end

          v_align = case fmt.text_v_align
                    when 1 then "top"
                    when 2 then "center"
                    when 3 then "bottom"
                    when 4 then "justify"
                    when 5 then "distributed"
                    end

          {
            horizontal: h_align,
            vertical: v_align,
            wrap_text: [1, true].include?(fmt.text_wrap) || nil,
            text_rotation: fmt.rotation,
            indent: fmt.indent,
            shrink_to_fit: [1, true].include?(fmt.shrink) || nil
          }.compact
        end

        #: (String? dir_path) -> void
        def delete_tempdir(dir_path)
          FileUtils.rm_rf(dir_path) if dir_path
        end

        #: (Array[Array[untyped]] names) -> Array[Array[untyped]]
        def sort_defined_names(names)
          names.sort do |a, b|
            name_a  = normalise_defined_name(a[0].to_s)
            name_b  = normalise_defined_name(b[0].to_s)
            sheet_a = normalise_sheet_name(a[2].to_s)
            sheet_b = normalise_sheet_name(b[2].to_s)
            cmp = name_a <=> name_b
            if cmp&.zero?
              sheet_a >= sheet_b ? 1 : -1
            else
              cmp || 0
            end
          end
        end

        #: (String name) -> String
        def normalise_defined_name(name)
          name.sub(/^_xlnm\./, "").downcase
        end

        #: (String name) -> String
        def normalise_sheet_name(name)
          name.sub(/^'/, "").downcase
        end

        #: (Array[Array[untyped]] defined_names) -> Array[String]
        def extract_named_ranges(defined_names)
          named_ranges = []

          defined_names.each do |defined_name|
            name, index, range = defined_name

            next if name == "_xlnm._FilterDatabase"
            next unless range.to_s =~ /^([^!]+)!/

            sheet_name = ::Regexp.last_match(1)

            if name.to_s =~ /^_xlnm\.(.*)$/
              xlnm_type = ::Regexp.last_match(1)
              name = "#{sheet_name}!#{xlnm_type}"
            elsif index != -1
              name = "#{sheet_name}!#{name}"
            end

            named_ranges << name.to_s
          end

          named_ranges
        end
      end
    end
  end
end
