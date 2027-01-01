# frozen_string_literal: true

# rbs_inline: enabled

require "date"
require "time"
require "xlsxrb"
require_relative "constants"
require_relative "colors"
require_relative "utility"
require_relative "format"
require_relative "chart"
require_relative "../split_pane_units"

module Xlsxrb
  module Adapters
    module Writexlsx
      # Represents a worksheet in WriteXLSX
      class Worksheet
        include Utility::Common
        include Utility::CellReference
        include Utility::DateTime

        # Data validation keys that xlsxrb accepts; other write_xlsx options are translated, not passed through.
        XLSXRB_DATA_VALIDATION_KEYS = %i[
          type operator formula1 formula2 list allow_blank show_input_message show_error_message
          hide_drop_down ime_mode prompt_title prompt error_title error error_style
        ].freeze #: Array[Symbol]

        # Conditional format keys that xlsxrb accepts; other write_xlsx options are translated, not passed through.
        XLSXRB_CONDITIONAL_FORMAT_KEYS = %i[
          sqref columns rows except_rows type operator formulas priority differential_format differential_format_id
          font fill fill_color font_color bold italic underline font_name font_size stop_if_true
          above_average equal_average standard_deviation rank percent bottom text time_period
          color_scale data_bar icon_set pivot
        ].freeze #: Array[Symbol]

        # Maps the functions of a total row whose names differ to xlsxrb Symbols.
        TOTAL_FUNCTIONS = {
          "countnums" => :count_numbers, "stddev" => :standard_deviation, "var" => :variance
        }.freeze #: Hash[String, Symbol]

        # Maps write_xlsx icon set names to canonical xlsxrb Symbols.
        ICON_STYLE_MAP = {
          "3_arrows" => :three_arrows,
          "3_arrows_gray" => :three_arrows_gray,
          "3_flags" => :three_flags,
          "3_traffic_lights" => :three_traffic_lights1,
          "3_traffic_lights1" => :three_traffic_lights1,
          "3_traffic_lights_rimmed" => :three_traffic_lights2,
          "3_traffic_lights2" => :three_traffic_lights2,
          "3_signs" => :three_signs,
          "3_symbols_circled" => :three_symbols,
          "3_symbols" => :three_symbols,
          "3_symbols_uncircled" => :three_symbols2,
          "3_symbols2" => :three_symbols2,
          "4_arrows" => :four_arrows,
          "4_arrows_gray" => :four_arrows_gray,
          "4_red_to_black" => :four_red_to_black,
          "4_ratings" => :four_rating,
          "4_rating" => :four_rating,
          "4_traffic_lights" => :four_traffic_lights,
          "5_arrows" => :five_arrows,
          "5_arrows_gray" => :five_arrows_gray,
          "5_ratings" => :five_rating,
          "5_rating" => :five_rating,
          "5_quarters" => :five_quarters
        }.freeze #: Hash[String, Symbol]

        # Record representing a single cell entry in the worksheet
        CellRecord = Struct.new(
          :value,
          :format,
          :formula,
          :cached_value,
          :url,
          :comment,
          :rich_text,
          :array_formula,
          :boolean
        )

        # @return [Object]
        attr_accessor :workbook

        # @return [String]
        attr_accessor :name

        # @return [Integer]
        attr_accessor :index

        # @return [Numeric]
        attr_accessor :default_row_height

        # @return [Integer, nil]
        attr_reader :zoom

        # @return [String, nil]
        attr_writer :comments_author

        # @return [Hash{Array<Integer> => CellRecord}]
        attr_reader :table

        # @param workbook [Object]
        # @param name [String]
        # @param index [Integer]
        #: (untyped workbook, String name, ?Integer index) -> void
        def initialize(workbook, name, index = 0)
          @workbook = workbook
          @name = name
          @index = index

          @table = {}
          @rows = {}
          @formats_used = []
          @set_rows = {}
          @col_info = {}
          @merge = []
          @autofilter_ref = nil
          @filter_columns = {}
          @filter_cells = {}
          @panes = nil
          @top_left_cell = nil
          @comments = []
          @hyperlinks = []
          @images = []
          @charts = []
          @tables = []
          @sparklines = []
          @data_validations = []
          @cond_formats = []

          @page_setup = {}
          @page_margins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
          @header_footer = {}
          @print_options = {}
          @print_area = nil
          @clean_print_area = nil
          @repeat_rows = nil
          @repeat_cols = nil
          @h_breaks = []
          @v_breaks = []

          @hidden = false
          @active = false
          @selected = false
          @right_to_left = false
          @hide_gridlines = false
          @hide_row_col_headers = false
          @hide_zero = false
          @tab_color = nil
          @zoom = nil
          @default_row_height = 15.0
          @leading_zeros = false

          @dim_rowmin = nil
          @dim_rowmax = nil
          @dim_colmin = nil
          @dim_colmax = nil
        end

        attr_reader :dim_rowmin, :dim_rowmax, :dim_colmin, :dim_colmax, :tab_color, :sparklines, :clean_print_area

        # Returns dimensions of used area
        #
        # @return [Hash{Symbol => Integer}]
        #: () -> Hash[Symbol, Integer]
        def dimension
          {
            row_min: @dim_rowmin || 0,
            row_max: @dim_rowmax || 0,
            col_min: @dim_colmin || 0,
            col_max: @dim_colmax || 0
          }
        end

        # Primary cell write dispatcher supporting A1 and (row, col) notation
        #
        # @param row [Integer, String]
        # @param col [Integer, Object]
        # @param token [Object, nil]
        # @param format [Format, nil]
        # @param value1 [Object, nil]
        # @param value2 [Object, nil]
        # @return [Object]
        def write(row, col = nil, token = nil, format = nil, value1 = nil, value2 = nil)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            t = col
            fmt = token
            v1 = format
            v2 = value1
          else
            r = row
            c = col
            t = token
            fmt = format
            v1 = value1
            v2 = value2
          end

          return if r.nil? || c.nil?

          return write_string(r, c, t, fmt) if fmt.respond_to?(:force_text_format?) && fmt.force_text_format?

          return write_row(r, c, t, fmt, v1, v2) if t.respond_to?(:to_ary)

          return write_number(r, c, t, fmt) if t.is_a?(Numeric)

          return write_boolean(r, c, t, fmt) if t.is_a?(TrueClass) || t.is_a?(FalseClass)

          return write_date_time(r, c, t, fmt) if t.is_a?(Time) || t.is_a?(Date)

          if t.is_a?(String)
            return write_string(r, c, t, fmt) if @leading_zeros && t =~ /^0\d+$/

            return write_number(r, c, t, fmt) if t =~ /\A([+-]?)(?=\d|\.\d)\d*(\.\d*)?([Ee]([+-]?\d+))?\Z/ && !t.empty? && t != "."

            return write_formula(r, c, t, fmt, v1) if t.start_with?("=")

            return write_formula(r, c, t, fmt, v1) if t =~ /^\{=.*\}$/

            return write_blank(r, c, fmt) if t.empty?

            if @workbook.respond_to?(:strings_to_urls) && @workbook.strings_to_urls &&
               t =~ %r{\A(?:(?:https?|ftp)://|mailto:|(?:in|ex)ternal:)}
              return write_url(r, c, t, fmt, v1, v2)
            end

            return write_string(r, c, t, fmt)
          end

          return write_blank(r, c, fmt) if t.nil?

          write_string(r, c, t.to_s, fmt)
        end

        # Writes a row of values starting at (row, col)
        #
        # @param row [Integer, String]
        # @param col [Integer, Object]
        # @param tokens [Array<Object>, nil]
        # @param options [Array<Object>]
        # @return [void]
        def write_row(row, col = nil, tokens = nil, *options)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            t = col
            opts = [tokens] + options
          else
            r = row
            c = col
            t = tokens
            opts = options
          end

          raise WriteXLSXInsufficientArgumentError, "Tokens must be array in write_row" unless t.respond_to?(:to_ary)

          cur_col = c
          t.each do |item|
            if item.respond_to?(:to_ary)
              write_col(r, cur_col, item, *opts)
            else
              write(r, cur_col, item, *opts)
            end
            cur_col += 1
          end
        end

        # Writes a column of values starting at (row, col)
        #
        # @param row [Integer, String]
        # @param col [Integer, Object]
        # @param tokens [Array<Object>, nil]
        # @param options [Array<Object>]
        # @return [void]
        def write_col(row, col = nil, tokens = nil, *options)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            t = col
            opts = tokens.nil? ? options : [tokens] + options
          else
            r = row
            c = col
            t = tokens
            opts = options
          end

          raise WriteXLSXInsufficientArgumentError, "Tokens must be enumerable in write_col" unless t.respond_to?(:each)

          cur_row = r
          t.each do |item|
            if item.respond_to?(:to_ary)
              write_row(cur_row, c, item, *opts)
            else
              write(cur_row, c, item, *opts)
            end
            cur_row += 1
          end
        end

        # Writes a string to a cell
        #
        # @param row [Integer, String]
        # @param col [Integer, Object]
        # @param str [Object, nil]
        # @param format [Format, nil]
        # @return [void]
        def write_string(row, col = nil, str = nil, format = nil)
          r, c, s, fmt = normalize_cell_args(row, col, str, format)
          update_dimensions(r, c)
          record = CellRecord.new(s.to_s, fmt, nil, nil, nil, nil, nil, nil, nil)
          store_cell_record(r, c, record)
        end

        # Writes a numeric value to a cell
        #
        # @param row [Integer, String]
        # @param col [Integer, Object]
        # @param num [Numeric, String, nil]
        # @param format [Format, nil]
        # @return [void]
        def write_number(row, col = nil, num = nil, format = nil)
          r, c, n, fmt = normalize_cell_args(row, col, num, format)
          update_dimensions(r, c)

          parsed_num = if n.is_a?(Numeric)
                         n
                       elsif n.to_s =~ /^[+-]?\d+$/
                         n.to_i
                       else
                         n.to_f
                       end

          record = CellRecord.new(parsed_num, fmt, nil, nil, nil, nil, nil, nil, nil)
          store_cell_record(r, c, record)
        end

        # Writes a blank formatted cell
        #
        # @param row [Integer, String]
        # @param col [Integer, Object]
        # @param format [Format, nil]
        # @return [void]
        def write_blank(row, col = nil, format = nil)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            fmt = col
          else
            r = row
            c = col
            fmt = format
          end
          update_dimensions(r, c)
          record = CellRecord.new(nil, fmt, nil, nil, nil, nil, nil, nil, nil)
          store_cell_record(r, c, record)
        end

        # Writes a formula to a cell
        #
        # @param row [Integer, String]
        # @param col [Integer, Object]
        # @param formula [String]
        # @param format [Format, nil]
        # @param value [Object, nil]
        # @return [void]
        def write_formula(row, col = nil, formula = nil, format = nil, value = nil)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            fml = col
            fmt = formula
            val = format
          else
            r = row
            c = col
            fml = formula
            fmt = format
            val = value
          end

          update_dimensions(r, c)
          clean_fml = fml.to_s
          clean_fml = clean_fml.sub(/^\{/, "").sub(/\}$/, "") if clean_fml =~ /^\{=.*\}$/

          cached_val = val.nil? ? 0 : val
          record = CellRecord.new(cached_val, fmt, clean_fml, cached_val, nil, nil, nil, nil, nil)
          store_cell_record(r, c, record)
        end

        # Writes an array formula to a cell or cell range
        def write_array_formula(*args)
          first = args.first
          if (m = /\A([A-Za-z]+[0-9]+)\z/.match(first.to_s))
            cell_ref = m[1]
            range = "#{cell_ref}:#{cell_ref}"
            args = [range] + args[1..]
          end

          if (row_col_array = row_col_notation(args.first))
            r1, c1, r2, c2 = row_col_array
            fml, fmt, val = args[1..]
          else
            r1, c1, r2, c2, fml, fmt, val = args
          end

          r1, r2 = r2, r1 if r1 > r2
          c1, c2 = c2, c1 if c1 > c2

          update_dimensions(r1, c1)
          update_dimensions(r2, c2)

          range_ref = xl_range(r1, r2, c1, c2)
          clean_fml = fml.to_s.sub(/^\{/, "").sub(/\}$/, "")

          (r1..r2).each do |r|
            (c1..c2).each do |c|
              is_top_left = r == r1 && c == c1
              f_expr = is_top_left ? clean_fml : nil
              cached_val = val.nil? ? 0 : val
              record = CellRecord.new(cached_val, fmt, f_expr, cached_val, nil, nil, nil, range_ref, nil)
              store_cell_record(r, c, record)
            end
          end
        end

        alias write_dynamic_array_formula write_array_formula

        # Writes a hyperlink to a cell
        def write_url(row, col = nil, url = nil, format = nil, str = nil, tip = nil, _ignore = false)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            u = col
            fmt = url
            s = format
            t = str
          else
            r = row
            c = col
            u = url
            fmt = format
            s = str
            t = tip
          end

          fmt, s = s, fmt if s.is_a?(Format) || (fmt && !fmt.is_a?(Format))

          update_dimensions(r, c)
          display = s || u
          fmt ||= @workbook.respond_to?(:default_url_format) ? @workbook.default_url_format : nil

          cell_ref = xl_rowcol_to_cell(r, c)
          @hyperlinks << { ref: cell_ref, url: u.to_s, display: display.to_s, tooltip: t }

          record = CellRecord.new(display, fmt, nil, nil, u.to_s, nil, nil, nil, nil)
          store_cell_record(r, c, record)
        end

        # Writes a date or time to a cell
        def write_date_time(row, col = nil, str = nil, format = nil)
          r, c, val, fmt = normalize_cell_args(row, col, str, format)
          update_dimensions(r, c)

          serial = convert_date_time(val)

          record = if serial
                     CellRecord.new(serial, fmt, nil, nil, nil, nil, nil, nil, nil)
                   else
                     CellRecord.new(val.to_s, fmt, nil, nil, nil, nil, nil, nil, nil)
                   end
          store_cell_record(r, c, record)
        end

        def date_1904?
          @workbook.respond_to?(:date_1904?) && @workbook.date_1904?
        end

        def convert_date_time(val)
          Utility.convert_date_time(val, date_1904?)
        end

        # Writes a boolean to a cell
        def write_boolean(row, col = nil, val = true, format = nil)
          r, c, v, fmt = normalize_cell_args(row, col, val, format)
          update_dimensions(r, c)
          bool_val = [true, 1].include?(v)
          record = CellRecord.new(bool_val, fmt, nil, nil, nil, nil, nil, nil, true)
          store_cell_record(r, c, record)
        end

        # Writes a rich text formatted string to a cell
        def write_rich_string(row, col = nil, *fragments)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            frags = [col] + fragments
          else
            r = row
            c = col
            frags = fragments
          end

          update_dimensions(r, c)

          fmt = frags.last.is_a?(Format) ? frags.pop : nil
          normalized_frags = if fmt
                               frags.map { |f| f.is_a?(Format) ? f.explicit_font_hash : f }
                             else
                               frags
                             end
          rich_text_obj = Xlsxrb.rich_text(*normalized_frags, base_font: fmt)
          record = CellRecord.new(rich_text_obj, fmt, nil, nil, nil, nil, rich_text_obj, nil, nil)
          store_cell_record(r, c, record)
        end

        # Writes a comment to a cell
        def write_comment(row, col = nil, string = nil, options = nil)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            s = col
            opts = string
          else
            r = row
            c = col
            s = string
            opts = options
          end

          update_dimensions(r, c)
          opts_hash = opts.is_a?(Hash) ? opts : {}
          cell_ref = xl_rowcol_to_cell(r, c)

          author_val = opts_hash[:author] || (@workbook.respond_to?(:comments_author) ? @workbook.comments_author : nil) || "Author"
          cmt = {
            ref: cell_ref,
            text: s.to_s,
            author: author_val,
            visible: opts_hash[:visible] ? true : false
          }.compact

          @comments << cmt

          existing = (@rows[r] && @rows[r][c]) || @table[[r, c]]
          if existing
            existing.comment = cmt
          else
            store_cell_record(r, c, CellRecord.new(nil, nil, nil, nil, nil, cmt, nil, nil, nil))
          end
        end

        # Sets row properties (height, format, hidden, level, collapsed)
        def set_row(row, *args)
          return unless row

          height = args[0]
          format = args[1]
          hidden = args[2] || 0
          level = args[3] || 0
          collapsed = args[4] || 0

          update_dimensions(row, 0)
          h = height || @default_row_height
          is_hidden = hidden == 1 || height&.zero?
          @formats_used << format if format
          @set_rows[row] = {
            height: h,
            format: format,
            hidden: is_hidden,
            level: [level.to_i, 7].min,
            collapsed: collapsed == 1
          }
        end

        def set_row_pixels(*data)
          data[1] = pixels_to_height(data[1]) if data[1]
          set_row(*data)
        end

        # Controls the appearance of outlines in Excel.
        #
        # @param visible [Integer, Boolean] Whether outline symbols are visible.
        # @param symbols_below [Integer, Boolean] Whether summary rows are below the detail.
        # @param symbols_right [Integer, Boolean] Whether summary columns are to the right of detail.
        # @param auto_style [Integer, Boolean] Whether to apply styles automatically.
        # @return [void]
        #: (?untyped visible, ?untyped symbols_below, ?untyped symbols_right, ?untyped auto_style) -> void
        def outline_settings(visible = 1, symbols_below = 1, symbols_right = 1, auto_style = false)
          @outline_settings = {
            show_outline_symbols: [1, true].include?(visible),
            summary_below: [1, true].include?(symbols_below),
            summary_right: [1, true].include?(symbols_right),
            apply_styles: [1, true].include?(auto_style)
          }
        end

        # Sets column properties (width, format, hidden, level, collapsed)
        def set_column(*args)
          if args[0].respond_to?(:=~) && args[0].to_s =~ /^\D/
            _r1, firstcol, _r2, lastcol, *data = substitute_cellref(*args)
          else
            firstcol, lastcol, *data = args
          end

          return unless firstcol && lastcol && !data.empty?

          lastcol = firstcol unless ptrue?(lastcol)
          firstcol, lastcol = lastcol, firstcol if firstcol > lastcol

          width, format, hidden, level, collapsed = data
          update_dimensions(0, firstcol)
          update_dimensions(0, lastcol)
          @formats_used << format if format

          (firstcol..lastcol).each do |c|
            @col_info[c] = {
              width: width ? [width.to_f, 255.0].min : nil,
              format: format,
              hidden: hidden == 1,
              level: [level.to_i, 7].min,
              collapsed: collapsed == 1
            }
          end
        end

        def set_column_pixels(*data)
          cell = data[0]

          if cell.respond_to?(:=~) && cell =~ /^\D/
            data = substitute_cellref(*data)
            data.shift
            data.delete_at(1)
          end

          return if data.size < 3

          first_col, last_col, pixels, *rest = data
          width = pixels ? pixels_to_width(pixels) : nil
          set_column(first_col, last_col, width, *rest)
        end

        # Merges a range of cells with data in the first cell
        def merge_range(*args)
          if (row_col_array = row_col_notation(args.first))
            r1, c1, r2, c2 = row_col_array
            string, format = args[1..2]
          else
            r1, c1, r2, c2, string, format = args
          end

          raise WriteXLSXInsufficientArgumentError if [r1, c1, r2, c2, format].include?(nil)

          r1, r2 = r2, r1 if r1 > r2
          c1, c2 = c2, c1 if c1 > c2

          update_dimensions(r1, c1)
          update_dimensions(r2, c2)

          @merge << [r1, c1, r2, c2]

          write(r1, c1, string, format)

          (r1..r2).each do |r|
            (c1..c2).each do |c|
              next if r == r1 && c == c1

              write_blank(r, c, format)
            end
          end
        end

        def merge_range_type(_type, *)
          merge_range(*)
        end

        # Sets autofilter range on the sheet
        def autofilter(row1, col1 = nil, row2 = nil, col2 = nil)
          if (row_col_array = row_col_notation(row1))
            r1, c1, r2, c2 = row_col_array
          else
            r1 = row1
            c1 = col1
            r2 = row2
            c2 = col2
          end

          return if [r1, c1, r2, c2].include?(nil)

          r1, r2 = r2, r1 if r2 < r1
          c1, c2 = c2, c1 if c2 < c1

          @autofilter_ref = xl_range(r1, r2, c1, c2)
        end

        def filter_column(col, string)
          c = col.is_a?(String) ? xl_cell_to_rowcol("#{col}1")[1] : col
          @filter_columns[c] = string
        end

        def filter_column_list(col, *tokens)
          tokens.flatten!
          c = col.is_a?(String) ? xl_cell_to_rowcol("#{col}1")[1] : col
          @filter_columns[c] = tokens
        end

        # Freezes rows/columns panes
        def freeze_panes(*args)
          return if args.empty?

          if (row_col_array = row_col_notation(args.first))
            row, col, top_row, left_col = row_col_array
            type = args[1] || 0
          else
            row, col, top_row, left_col, type = args
          end

          col ||= 0
          top_row ||= row
          left_col ||= col
          type ||= 0

          @panes = [row, col, top_row, left_col, type]
        end

        # Splits worksheet panes
        def split_panes(*args)
          freeze_panes(args[0], args[1], args[2], args[3], 2)
        end

        def set_top_left_cell(row, col = nil)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
          else
            r = row
            c = col
          end
          @top_left_cell = xl_rowcol_to_cell(r, c)
        end

        # Adds an Excel table to the worksheet
        def add_table(*args)
          if (row_col_array = row_col_notation(args.first))
            r1, c1, r2, c2 = row_col_array
            options = args[1] || {}
          else
            r1, c1, r2, c2, options = args
            options ||= {}
          end

          r1, r2 = r2, r1 if r1 > r2
          c1, c2 = c2, c1 if c1 > c2

          tbl = options.dup
          tbl[:range] = xl_range(r1, r2, c1, c2)
          tbl[:name] ||= "Table#{@tables.size + 1}"
          @tables << tbl
          write_table_headers(tbl, r1, c1, c2) unless [0, false].include?(tbl[:header_row])
          tbl
        end

        # Adds sparklines to the worksheet
        #
        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (Hash[Symbol, untyped] options) -> void
        def add_sparkline(options)
          raise WriteXLSXInsufficientArgumentError, "Parameter ':location' is required in add_sparkline()" unless options[:location]
          raise WriteXLSXInsufficientArgumentError, "Parameter ':range' is required in add_sparkline()" unless options[:range]

          @sparklines << options
        end

        # Adds data validation rule
        def data_validation(*args)
          if (row_col_array = row_col_notation(args.first))
            if row_col_array.size == 4
              r1, c1, r2, c2 = row_col_array
              options = args[1]
            else
              r1, c1 = row_col_array
              r2, c2, options = args[1..3]
            end
          else
            r1, c1, r2, c2, options = args
          end

          opts = options || {}
          sqref = xl_range(r1, r2, c1, c2)
          dv = normalize_write_xlsx_data_validation(opts)
          if defined?(Xlsxrb::DslHelpers) && Xlsxrb::DslHelpers.respond_to?(:normalize_data_validation)
            normalized_rules = Xlsxrb::DslHelpers.normalize_data_validation(sqref, **dv)
            @data_validations.concat(normalized_rules)
          else
            dv[:sqref] = sqref
            @data_validations << dv
          end
        end

        # Adds conditional formatting rule
        def conditional_formatting(*args)
          if (row_col_array = row_col_notation(args.first))
            if row_col_array.size == 4
              r1, c1, r2, c2 = row_col_array
              options = args[1]
            else
              r1, c1 = row_col_array
              options = args[1]
              r2 = r1
              c2 = c1
            end
          else
            r1, c1, r2, c2, options = args
          end

          opts = options || {}
          sqref = xl_range(r1, r2, c1, c2)
          cf = normalize_write_xlsx_conditional_formatting(opts)
          if defined?(Xlsxrb::DslHelpers) && Xlsxrb::DslHelpers.respond_to?(:normalize_conditional_format)
            normalized_rules = Xlsxrb::DslHelpers.normalize_conditional_format(sqref, **cf)
            @cond_formats.concat(normalized_rules)
          else
            cf[:sqref] = sqref
            @cond_formats << cf
          end
        end

        # Inserts image into worksheet
        def insert_image(*args)
          if (row_col_array = row_col_notation(args.first))
            r, c = row_col_array
            img = args[1]
            x_off = args[2] || 0
            y_off = args[3] || 0
            s_x = args[4] || 1
            s_y = args[5] || 1
          else
            r = args[0]
            c = args[1]
            img = args[2]
            x_off = args[3] || 0
            y_off = args[4] || 0
            s_x = args[5] || 1
            s_y = args[6] || 1
          end

          @images << {
            row: r,
            col: c,
            image: img,
            x_offset: x_off,
            y_offset: y_off,
            scale_x: s_x,
            scale_y: s_y
          }
        end

        # Inserts chart into worksheet
        def insert_chart(*args)
          if (row_col_array = row_col_notation(args.first))
            r, c = row_col_array
            ch = args[1]
            x_off = args[2] || 0
            y_off = args[3] || 0
            s_x = args[4] || 1
            s_y = args[5] || 1
          else
            r = args[0]
            c = args[1]
            ch = args[2]
            x_off = args[3] || 0
            y_off = args[4] || 0
            s_x = args[5] || 1
            s_y = args[6] || 1
          end

          @charts << {
            chart: ch,
            row: r,
            col: c,
            x_offset: x_off,
            y_offset: y_off,
            scale_x: s_x,
            scale_y: s_y
          }
        end

        # Page setup & print option methods
        def set_landscape
          @page_setup[:orientation] = :landscape
        end

        def set_portrait
          @page_setup[:orientation] = :portrait
        end

        def set_paper(paper_size)
          @page_setup[:paper_size] = ValueConversion.number(paper_size)
        end

        def set_margins(left, right = nil, top = nil, bottom = nil)
          @page_margins[:left] = left
          if right.nil? && top.nil? && bottom.nil?
            @page_margins[:right] = left
            @page_margins[:top] = left
            @page_margins[:bottom] = left
          else
            @page_margins[:right] = right
            @page_margins[:top] = top
            @page_margins[:bottom] = bottom
          end
        end

        def set_margin_left(m = 0.7)
          @page_margins[:left] = m
        end

        def set_margin_right(m = 0.7)
          @page_margins[:right] = m
        end

        def set_margin_top(m = 0.75)
          @page_margins[:top] = m
        end

        def set_margin_bottom(m = 0.75)
          @page_margins[:bottom] = m
        end

        def set_margins_LR(m = 0.7)
          @page_margins[:left] = m
          @page_margins[:right] = m
        end

        def set_margins_TB(m = 0.75)
          @page_margins[:top] = m
          @page_margins[:bottom] = m
        end

        # @param string [String]
        # @param margin [Numeric, Hash{Symbol => untyped}, nil]
        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (String string, ?Numeric | Hash[Symbol, untyped] | nil margin, ?Hash[Symbol, untyped] options) -> void
        def set_header(string = "", margin = nil, options = {})
          if margin.is_a?(Hash)
            options = margin
            margin = nil
          end
          @header_footer[:odd_header] = string
          @page_margins[:header] = margin if margin
          @header_footer[:header_options] = options unless options.empty?
        end

        # @param string [String]
        # @param margin [Numeric, Hash{Symbol => untyped}, nil]
        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (String string, ?Numeric | Hash[Symbol, untyped] | nil margin, ?Hash[Symbol, untyped] options) -> void
        def set_footer(string = "", margin = nil, options = {})
          if margin.is_a?(Hash)
            options = margin
            margin = nil
          end
          @header_footer[:odd_footer] = string
          @page_margins[:footer] = margin if margin
          @header_footer[:footer_options] = options unless options.empty?
        end

        def print_area(*args)
          if (row_col_array = row_col_notation(args.first))
            r1, c1, r2, c2 = row_col_array
          else
            r1, c1, r2, c2 = args
          end
          @print_area = xl_range_formula(@name, r1, r2, c1, c2)
          @clean_print_area = "#{xl_rowcol_to_cell(r1, c1)}:#{xl_rowcol_to_cell(r2, c2)}"
        end

        def fit_to_pages(width = 0, height = 0)
          @page_setup[:fit_to_width] = width
          @page_setup[:fit_to_height] = height
          @page_setup[:fit_to_page] = true
        end

        def print_scale=(scale = 100)
          @page_setup[:scale] = ValueConversion.number(scale)
        end

        def set_print_scale(scale = 100)
          self.print_scale = scale
        end

        def repeat_rows(r1, r2 = nil)
          r2 ||= r1
          @repeat_rows = [r1, r2]
        end

        def repeat_columns(*args)
          tokens = args.flatten
          c1 = tokens[0]
          c2 = tokens[1] || c1
          @repeat_cols = [c1, c2]
        end

        def print_across(_val = true)
          @page_setup[:page_order] = :over_then_down
        end

        def print_row_col_headers(val = true)
          @print_options[:headings] = [true, 1].include?(val)
        end

        def print_black_and_white(val = true)
          @page_setup[:black_and_white] = [true, 1].include?(val)
        end

        def center_horizontally(val = true)
          @print_options[:horizontal_centered] = [true, 1].include?(val)
        end

        def center_vertically(val = true)
          @print_options[:vertical_centered] = [true, 1].include?(val)
        end

        def set_h_pagebreaks(*breaks)
          @h_breaks.concat(breaks.flatten)
        end

        def set_v_pagebreaks(*breaks)
          @v_breaks.concat(breaks.flatten)
        end

        def set_page_view(type = 1)
          @page_setup[:page_view] = type
        end

        # Worksheet state and display options
        def hide
          @hidden = true
        end

        def hidden?
          @hidden
        end

        def activate
          @active = true
          @workbook.activesheet = @index if @workbook.respond_to?(:activesheet=)
        end

        def select
          @selected = true
        end

        def hide_gridlines(option = 1)
          @hide_gridlines = option != 0
        end

        def hide_row_col_headers(option = 1)
          @hide_row_col_headers = option != 0
        end

        def hide_zero(option = 1)
          @hide_zero = option != 0
        end

        def right_to_left(option = true)
          @right_to_left = [true, 1].include?(option)
        end

        def right_to_left?
          @right_to_left
        end

        def set_tab_color(color)
          @tab_color = color
        end

        def keep_leading_zeros(option = true)
          @leading_zeros = [true, 1].include?(option)
        end

        # Converts mutable worksheet to an immutable Xlsxrb::Elements::Worksheet
        #
        # @param style_map [Hash{Format => Integer}, nil]
        # @return [Xlsxrb::Elements::Worksheet]
        def to_xlsxrb(style_map = nil)
          style_map ||= if @workbook.respond_to?(:compile_styles, true)
                          @workbook.send(:compile_styles)[1]
                        else
                          {}
                        end
          if @rows.empty? && !@table.empty?
            @table.each do |(r, c), rec|
              (@rows[r] ||= {})[c] = rec
            end
          end

          all_row_indices = (@rows.keys + @set_rows.keys).uniq.sort
          elements_rows = []

          all_row_indices.each do |r_idx|
            cells_hash = @rows[r_idx] || {}
            max_c_idx = cells_hash.keys.max || -1

            row_cells = []
            0.upto(max_c_idx) do |c_idx|
              rec = cells_hash[c_idx]
              if rec
                val = rec.value
                val = format_datetime_val(val) if val.is_a?(Time) || val.is_a?(Date)

                cached = rec.cached_value
                fml = if rec.array_formula && rec.formula
                        Xlsxrb.array_formula(rec.formula, ref: rec.array_formula, cached_value: cached)
                      elsif rec.formula
                        Xlsxrb.formula(rec.formula, cached_value: cached)
                      end

                fmt = rec.format || @col_info.dig(c_idx, :format) || @set_rows.dig(r_idx, :format)
                s_idx = fmt ? style_map[fmt] : nil

                cell_val = rec.formula ? cached : val

                row_cells << Xlsxrb::Elements::Cell.fast_create(
                  r_idx,
                  c_idx,
                  cell_val,
                  s_idx,
                  fml,
                  cell_val&.to_s
                )
              else
                row_cells << Xlsxrb::Elements::Cell.fast_create(r_idx, c_idx, nil, nil)
              end
            end

            row_setting = @set_rows[r_idx] || {}
            elements_rows << Xlsxrb::Elements::Row.new(
              index: r_idx,
              cells: row_cells,
              height: row_setting[:height],
              hidden: row_setting[:hidden] || false,
              collapsed: row_setting[:collapsed] || false,
              outline_level: row_setting[:level]
            )
          end

          cols_data = []
          all_col_indices = @col_info.keys.sort
          all_col_indices.each do |c_idx|
            info = @col_info[c_idx]
            fmt = info[:format]
            s_idx = fmt ? style_map[fmt] : nil
            col_unmapped = {}
            col_unmapped[:style_index] = s_idx if s_idx
            cols_data << Xlsxrb::Elements::Column.new(
              index: c_idx,
              width: info[:width],
              hidden: info[:hidden] || false,
              outline_level: info[:level],
              collapsed: info[:collapsed] || false,
              style_index: s_idx,
              unmapped_data: col_unmapped
            )
          end

          merged_cells_data = ValueConversion.merged_ranges(@merge.map { |m| "#{xl_rowcol_to_cell(m[0], m[1])}:#{xl_rowcol_to_cell(m[2], m[3])}" }) unless @merge.empty?
          auto_filter_data = @autofilter_ref
          page_margins_data = @page_margins.compact.transform_values { |margin| ValueConversion.number(margin) } unless @page_margins.empty?
          page_setup_data = @page_setup.compact.except(:fit_to_page) unless @page_setup.empty?
          header_footer_data = @header_footer.compact unless @header_footer.empty?
          print_options_data = @print_options.compact unless @print_options.empty?
          tables_data = @tables.map { |table| table_for_xlsxrb(table) } unless @tables.empty?

          hl_hash = {}
          @hyperlinks.each do |h|
            ref = h[:ref] || h[:cell]
            hl_hash[ref] = { url: h[:url], display: h[:display], tooltip: h[:tooltip], location: h[:location] }.compact
          end

          pt = nil
          if @repeat_rows || @repeat_cols
            pt = {}
            pt[:rows] = "#{@repeat_rows[0] + 1}:#{@repeat_rows[1] + 1}" if @repeat_rows
            if @repeat_cols
              c1_name = @repeat_cols[0].is_a?(Integer) ? xl_col_to_name(@repeat_cols[0]) : @repeat_cols[0].to_s
              c2_name = @repeat_cols[1].is_a?(Integer) ? xl_col_to_name(@repeat_cols[1]) : @repeat_cols[1].to_s
              pt[:columns] = "#{c1_name}:#{c2_name}"
            end
          end

          sparkline_groups_data = @sparklines.map do |param|
            type = param[:type]&.to_s || "line"
            type = "stacked" if type == "win_loss"

            locations = Array(param[:location]).map { |l| l.to_s.delete("$") }
            ranges = Array(param[:range]).map do |rng|
              r_str = rng.to_s.delete("$")
              r_str.include?("!") ? r_str : "'#{@name}'!#{r_str}"
            end

            sparklines = locations.zip(ranges).map do |loc, rng|
              { sqref: loc, formula: rng }
            end

            {
              type: type.to_sym,
              sparklines: sparklines,
              high: [true, 1].include?(param[:high_point] || param[:high]) || nil,
              low: [true, 1].include?(param[:low_point] || param[:low]) || nil,
              negative: [true, 1].include?(param[:negative_points] || param[:negative]) || nil,
              first: [true, 1].include?(param[:first_point] || param[:first]) || nil,
              last: [true, 1].include?(param[:last_point] || param[:last]) || nil,
              markers: [true, 1].include?(param[:markers]) || nil,
              **sparkline_axis_for_xlsxrb(param),
              line_weight: ValueConversion.number(param[:weight] || param[:line_weight]),
              color_series: Colors.to_hex(param[:series_color]),
              color_negative: Colors.to_hex(param[:negative_color]),
              color_markers: Colors.to_hex(param[:markers_color]),
              color_first: Colors.to_hex(param[:first_color]),
              color_last: Colors.to_hex(param[:last_color]),
              color_high: Colors.to_hex(param[:high_color]),
              color_low: Colors.to_hex(param[:low_color])
            }.compact
          end

          view_props = {}
          view_props[:show_grid_lines] = false if @hide_gridlines
          view_props[:show_row_column_headers] = false if @hide_row_col_headers
          view_props[:show_zeros] = false if @hide_zero
          view_props[:right_to_left] = true if @right_to_left
          view_props[:zoom_scale] = @zoom if @zoom
          view_props[:tab_selected] = true if @selected

          freeze_pane_data = nil
          split_pane_data = nil
          if @panes
            r, c, _tr, _lc, type = @panes
            if type == 2
              split_pane_data = {
                state: :split,
                x_split: SplitPaneUnits.horizontal_points(c),
                y_split: SplitPaneUnits.vertical_points(r),
                top_left_cell: @top_left_cell
              }.compact
            else
              freeze_pane_data = ValueConversion.freeze_pane({ state: :frozen, column: c, row: r, top_left_cell: @top_left_cell }.compact)
            end
          end

          selection_data = if @selections && !@selections.empty?
                             @selections.map do |pane, active_cell, sqref|
                               {
                                 pane: pane,
                                 active_cell: active_cell,
                                 sqref: sqref
                               }.compact
                             end
                           end

          sheet_view_props = view_props

          sheet_props = {}
          sheet_props[:code_name] = @vba_codename if @vba_codename
          sheet_props[:fit_to_page] = true if @page_setup[:fit_to_page]
          sheet_props.merge!(@outline_settings) if @outline_settings

          if @tab_color
            hex_color = Colors.to_hex(@tab_color)
            sheet_props[:tab_color] = hex_color if hex_color
          end

          ignored_errors_data = if @ignore_errors && !@ignore_errors.empty?
                                  key_mapping = {
                                    number_stored_as_text: :number_stored_as_text,
                                    eval_error: :evaluation_error,
                                    formula_differs: :formula,
                                    formula: :formula,
                                    formula_range: :formula_range,
                                    formula_unlocked: :unlocked_formula,
                                    unlocked_formula: :unlocked_formula,
                                    empty_cell_reference: :empty_cell_reference,
                                    list_data_validation: :list_data_validation,
                                    calculated_column: :calculated_column,
                                    two_digit_text_year: :two_digit_text_year
                                  }
                                  @ignore_errors.map do |k, sqref|
                                    rule_key = key_mapping[k.to_sym]
                                    { sqref: sqref.to_s, rule_key => true } if rule_key && sqref
                                  end.compact
                                end

          charts_data = @charts.map do |ch_entry|
            chart_obj = ch_entry[:chart]
            ch_opts = chart_obj.respond_to?(:to_chart_options) ? chart_obj.to_chart_options : {}
            ch_r = ch_entry[:row] || 0
            ch_c = ch_entry[:col] || 0
            sx = ch_entry[:scale_x] || 1
            sy = ch_entry[:scale_y] || 1
            w_cols = (15 * sx).round
            h_rows = (15 * sy).round
            ch_opts.merge(
              from_column: ch_c,
              from_row: ch_r,
              to_column: ch_c + w_cols,
              to_row: ch_r + h_rows
            )
          end

          Xlsxrb::Elements::Worksheet.new(
            name: @name,
            rows: elements_rows,
            columns: cols_data,
            charts: charts_data,
            tables: tables_data,
            conditional_formats: @cond_formats.empty? ? nil : @cond_formats,
            data_validations: @data_validations,
            merged_cells: merged_cells_data,
            auto_filter: auto_filter_data,
            page_margins: page_margins_data,
            page_setup: page_setup_data,
            header_footer: header_footer_data,
            print_options: print_options_data,
            state: @hidden ? :hidden : :visible,
            hyperlinks: hl_hash,
            print_area: @clean_print_area,
            print_titles: pt,
            sparkline_groups: sparkline_groups_data,
            sheet_view: sheet_view_props.empty? ? nil : sheet_view_props,
            freeze_pane: freeze_pane_data,
            split_pane: split_pane_data,
            selection: selection_data,
            sheet_properties: sheet_props.empty? ? nil : sheet_props,
            ignored_errors: ignored_errors_data || [],
            background_image: background_image_for_xlsxrb
          )
        end

        # Convert the height of a cell from pixels to character units.
        #
        # @param pixels [Numeric]
        # @return [Numeric]
        #: (Numeric pixels) -> Numeric
        def pixels_to_height(pixels)
          height = 0.75 * pixels
          height = height.to_i if (height - height.to_i).abs < 0.1
          height
        end

        # @param args [Array<untyped>]
        # @return [void]
        #: (*untyped args) -> void
        def set_selection(*args)
          return if args.empty?

          if (row_col_array = row_col_notation(args.first))
            row_first, col_first, row_last, col_last = row_col_array
          else
            row_first, col_first, row_last, col_last = args
          end

          active_cell = xl_rowcol_to_cell(row_first, col_first)
          if row_last
            row_first, row_last = row_last, row_first if row_first > row_last
            col_first, col_last = col_last, col_first if col_first > col_last
            sqref = xl_range(row_first, row_last, col_first, col_last)
          else
            sqref = active_cell
          end

          return if sqref == "A1"

          @selections = [[nil, active_cell, sqref]]
        end

        # @param scale [Numeric]
        # @return [Integer]
        #: (Numeric scale) -> Integer
        def zoom=(scale)
          @zoom = if scale < 10 || scale > 400
                    100
                  else
                    scale.to_i
                  end
        end

        # @param scale [Numeric]
        # @return [Numeric]
        #: (Numeric scale) -> Numeric
        def set_zoom(scale)
          self.zoom = scale
        end

        # @param height [Numeric, nil]
        # @param zero_height [Numeric, nil]
        # @return [void]
        #: (?Numeric? height, ?Numeric? zero_height) -> void
        def set_default_row(height = nil, zero_height = nil)
          @default_row_height = height if height
          @default_row_zeroed = zero_height ? 1 : 0
        end

        # @param visible [Boolean]
        # @return [void]
        #: (?bool visible) -> void
        def show_comments(visible = true)
          @comments_visible = visible ? 1 : 0
        end

        # @param ignores [Hash{Symbol => untyped}]
        # @return [Hash{Symbol => untyped}]
        #: (Hash[Symbol, untyped] ignores) -> Hash[Symbol, untyped]
        def ignore_errors(ignores)
          @ignore_errors = ignores
        end

        # Inserts a button control
        #
        # @param row [Integer, String]
        # @param col [Integer, Hash{Symbol => untyped}, nil]
        # @param properties [Hash{Symbol => untyped}, nil]
        # @return [void]
        #: (Integer | String row, ?untyped col, ?Hash[Symbol, untyped]? properties) -> void
        def insert_button(row, col = nil, properties = nil)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            p = col
          else
            r = row
            c = col
            p = properties
          end
          @buttons ||= []
          @buttons << { row: r, col: c, properties: p }
        end

        # @param vba_codename [String, nil]
        # @return [String]
        #: (?String? vba_codename) -> String
        def set_vba_name(vba_codename = nil)
          @vba_codename = vba_codename || @name
        end

        # @param image [String]
        # @return [void]
        #: (String image) -> void
        def set_background(image)
          raise "Couldn't locate #{image}: $!" unless File.exist?(image)

          @background_image = image
        end

        # @param max_width [Numeric]
        # @return [void]
        #: (?Numeric max_width) -> void
        def autofit(max_width = 255.0)
          @autofit = true
          @autofit_max_width = max_width
        end

        # @param password [String, nil]
        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (?String? password, ?Hash[Symbol, untyped] options) -> void
        def protect(password = nil, options = {})
          @protect = { sheet: true }.merge(options)
          @protect[:password] = encode_password(password) if password && !password.empty?
        end

        # @param args [Array<untyped>]
        # @return [Shape]
        #: (*untyped args) -> Shape
        def insert_shape(*args)
          shape = args.find { |a| a.is_a?(Shape) } || Shape.new
          @shapes ||= []
          @shapes << shape
          shape
        end

        # @param row_first [untyped]
        # @param col_first [untyped, nil]
        # @param row_last [untyped, nil]
        # @param col_last [untyped, nil]
        # @param params [untyped, nil]
        # @return [void]
        #: (untyped row_first, ?untyped col_first, ?untyped row_last, ?untyped col_last, ?untyped params) -> void
        def update_range_format_with_params(row_first, col_first = nil, row_last = nil, col_last = nil, params = nil)
          if (row_col_array = row_col_notation(row_first))
            r1, c1, r2, c2 = row_col_array
            p = col_first
          else
            r1 = row_first
            c1 = col_first
            r2 = row_last
            c2 = col_last
            p = params
          end

          return unless r1 && c1 && r2 && c2 && p

          r1, r2 = r2, r1 if r1 > r2
          c1, c2 = c2, c1 if c1 > c2

          (r1..r2).each do |r|
            (c1..c2).each do |c|
              update_format_with_params(r, c, p)
            end
          end
        end

        # @param row [untyped]
        # @param col [untyped, nil]
        # @param params [untyped, nil]
        # @return [void]
        #: (untyped row, ?untyped col, ?untyped params) -> void
        def update_format_with_params(row, col = nil, params = nil)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            p = col
          else
            r = row
            c = col
            p = params
          end

          return unless r && c && p

          fmt = @workbook.add_format(p)
          existing = (@rows[r] && @rows[r][c]) || @table[[r, c]]
          if existing
            existing.format = fmt
          else
            write_blank(r, c, fmt)
          end
        end

        private

        # Builds the xlsxrb background image attributes from the image path set by #set_background.
        #
        # @return [Hash, nil]
        #: () -> Hash[Symbol, untyped]?
        def background_image_for_xlsxrb
          return nil unless @background_image

          {
            filename: File.basename(@background_image),
            data: File.binread(@background_image),
            extension: File.extname(@background_image).delete_prefix(".").downcase
          }
        end

        # Excel repairs a file whose header cells differ from the column names of the table.
        #
        #: (Hash[Symbol, untyped] table, Integer row, Integer first_col, Integer last_col) -> void
        def write_table_headers(table, row, first_col, last_col)
          (first_col..last_col).each_with_index do |col, idx|
            option = table[:columns]&.[](idx)
            header = option.is_a?(Hash) ? option[:header] : option
            header ||= "Column#{idx + 1}" if @rows.dig(row, col)&.value.nil?
            write_string(row, col, header.to_s) if header
          end
        end

        # Builds the xlsxrb table attributes from the options given to #add_table.
        #
        # @param table [Hash]
        # @return [Hash]
        #: (Hash[Symbol, untyped] table) -> Hash[Symbol, untyped]
        def table_for_xlsxrb(table)
          off = [0, false]
          header_row = !off.include?(table[:header_row])
          {
            ref: table[:range],
            name: table[:name],
            display_name: table[:name],
            columns: table_columns_for_xlsxrb(table, header_row),
            header_row_count: header_row ? nil : 0,
            totals_row_count: [nil, *off].include?(table[:total_row]) ? nil : 1,
            auto_filter: header_row && !off.include?(table[:autofilter]),
            style_info: {
              name: (table[:style] || "TableStyleMedium9").to_s.delete(" "),
              show_first_column: [1, true].include?(table[:first_column]),
              show_last_column: [1, true].include?(table[:last_column]),
              show_row_stripes: !off.include?(table[:banded_rows]),
              show_column_stripes: [1, true].include?(table[:banded_columns])
            }
          }.compact
        end

        # @param param [Hash] Options of add_sparkline, where :min and :max are a number or "group".
        # @return [Hash]
        #: (Hash[Symbol, untyped] param) -> Hash[Symbol, untyped]
        def sparkline_axis_for_xlsxrb(param)
          %i[min max].each_with_object({}) do |bound, axis|
            value = param[bound]
            if value.to_s == "group"
              axis[:"#{bound}_axis_type"] = :group
            else
              axis[:"manual_#{bound}"] = ValueConversion.number(value)
            end
          end
        end

        # @param table [Hash]
        # @param header_row [Boolean]
        # @return [Array<Hash>]
        #: (Hash[Symbol, untyped] table, bool header_row) -> Array[Hash[Symbol, untyped]]
        def table_columns_for_xlsxrb(table, header_row)
          first, last = table[:range].split(":").map { |ref| xl_cell_to_rowcol(ref) }
          (first[1]..last[1]).each_with_index.map do |col, idx|
            option = table[:columns]&.[](idx)
            option = { header: option } unless option.nil? || option.is_a?(Hash)
            option ||= {}
            header_cell = @rows.dig(first[0], col)&.value if header_row
            total_function = option[:total_function].to_s.delete("_ ").downcase
            {
              name: (header_cell || option[:header] || "Column#{idx + 1}").to_s,
              totals_row_label: option[:total_string],
              totals_row_function: total_function.empty? ? nil : TOTAL_FUNCTIONS.fetch(total_function, total_function.to_sym),
              calculated_column_formula: option[:formula]&.to_s&.delete_prefix("=")
            }.compact
          end
        end

        # @param opts [Hash]
        # @param defaults [Hash{Symbol => String}] Default color of each option.
        # @return [Array<String>]
        #: (Hash[Symbol, untyped] opts, **String defaults) -> Array[String]
        def color_scale_colors(opts, **defaults)
          return opts[:colors].map { |color| Colors.to_hex(color) || color } if opts[:colors]

          defaults.map { |key, default| Colors.to_hex(opts[key]) || opts[key] || default }
        end

        def normalize_cell_args(row, col, value, format)
          if (row_col_array = row_col_notation(row))
            r, c = row_col_array
            val = col
            fmt = value
          else
            r = row
            c = col
            val = value
            fmt = format
          end
          [r, c, val, fmt]
        end

        def update_dimensions(row, col)
          @dim_rowmin = row if @dim_rowmin.nil? || row < @dim_rowmin
          @dim_rowmax = row if @dim_rowmax.nil? || row > @dim_rowmax
          @dim_colmin = col if @dim_colmin.nil? || col < @dim_colmin
          @dim_colmax = col if @dim_colmax.nil? || col > @dim_colmax
        end

        def format_datetime_val(val)
          convert_date_time(val)
        end

        def store_cell_record(row, col, record)
          @table[[row, col]] = record
          (@rows[row] ||= {})[col] = record
          @formats_used << record.format if record.format
        end

        # Hash a worksheet password according to ECMA-376
        #
        # @param password [String]
        # @return [String]
        #: (String password) -> String
        def encode_password(password)
          hash = 0

          password.reverse.each_char do |char|
            hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff)
            hash ^= char.ord
          end

          hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff)
          hash ^= password.length
          hash ^= 0xCE4B

          format("%X", hash)
        end

        # Convert the width of a cell from pixels to character units.
        #
        # @param pixels [Numeric]
        # @return [Numeric]
        #: (Numeric pixels) -> Numeric
        def pixels_to_width(pixels)
          max_digit_width = 7.0
          padding         = 5.0

          if pixels <= 12
            pixels / (max_digit_width + padding)
          else
            (pixels - padding) / max_digit_width
          end
        end

        # @param opts [Hash]
        # @return [Hash]
        #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
        def normalize_write_xlsx_data_validation(opts)
          dv = opts.slice(*XLSXRB_DATA_VALIDATION_KEYS)

          type_map = {
            "integer" => :whole,
            "length" => :text_length,
            "list" => :list,
            "decimal" => :decimal,
            "date" => :date,
            "time" => :time,
            "custom" => :custom,
            "any" => :none
          }
          if opts[:validate]
            val_type = opts[:validate].to_s.downcase
            dv[:type] = type_map[val_type] || ValueConversion.symbol(opts[:validate])
          end

          op_map = {
            "between" => :between,
            "not between" => :not_between,
            "equal to" => :equal,
            "==" => :equal,
            "=" => :equal,
            "not equal to" => :not_equal,
            "!=" => :not_equal,
            "greater than" => :greater_than,
            ">" => :greater_than,
            "less than" => :less_than,
            "<" => :less_than,
            "greater than or equal to" => :greater_than_or_equal,
            ">=" => :greater_than_or_equal,
            "less than or equal to" => :less_than_or_equal,
            "<=" => :less_than_or_equal
          }
          if opts[:criteria]
            op_key = opts[:criteria].to_s.downcase
            dv[:operator] = op_map[op_key] || ValueConversion.symbol(opts[:criteria])
          end

          vals = opts[:value] || opts[:source]
          if vals.is_a?(Array)
            dv[:list] = vals
          elsif !vals.nil? && !dv[:formula1]
            dv[:formula1] = vals.to_s
          end

          dv[:formula1] = opts[:minimum].to_s if opts[:minimum] && !dv[:formula1]
          dv[:formula2] = opts[:maximum].to_s if opts[:maximum] && !dv[:formula2]
          dv[:allow_blank] = [1, true].include?(opts[:ignore_blank]) unless opts[:ignore_blank].nil?
          dv[:hide_drop_down] = true if [0, false].include?(opts[:dropdown]) || opts[:show_drop_down] || opts[:show_dropdown] || opts[:hide_drop_down]
          dv[:ime_mode] = ValueConversion.symbol(opts[:ime_mode] || opts[:imeMode]) if opts[:ime_mode] || opts[:imeMode]
          dv[:prompt_title] = opts[:input_title].to_s if opts[:input_title] && !dv[:prompt_title]
          dv[:prompt] = opts[:input_message].to_s if opts[:input_message] && !dv[:prompt]
          dv[:error_title] = opts[:error_title].to_s if opts[:error_title] && !dv[:error_title]
          dv[:error] = opts[:error_message].to_s if opts[:error_message] && !dv[:error]
          dv[:error_style] = ValueConversion.symbol(opts[:error_type]) if opts[:error_type] && !dv[:error_style]

          dv
        end

        # @param val [Object]
        # @return [Symbol, nil]
        #: (untyped val) -> Symbol?
        def normalize_icon_style(val)
          return nil if val.nil?

          key = val.to_s.gsub(/([a-z\d])([A-Z])/, '\1_\2').downcase
          ICON_STYLE_MAP[key] || key.to_sym
        end

        # @param opts [Hash]
        # @return [Hash]
        #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
        def normalize_write_xlsx_conditional_formatting(opts)
          cf = opts.dup
          cf[:differential_format] = opts[:dxf] if opts[:dxf]

          type_str = opts[:type]&.to_s
          if opts[:type]
            case type_str
            when "cell" then cf[:type] = :cell_is
            when "time_period"
              cf[:type] = :time_period
              cf[:time_period] = ValueConversion.symbol(opts[:criteria]) if opts[:criteria]
            when "duplicate" then cf[:type] = :duplicate_values
            when "unique" then cf[:type] = :unique_values
            when "top", "bottom"
              cf[:type] = :top10
              cf[:bottom] = true if type_str == "bottom"
              cf[:rank] = opts[:value].to_i if opts[:value]
              cf[:percent] = true if opts[:criteria].to_s.include?("%")
            when "average"
              cf[:type] = :above_average
              crit = opts[:criteria].to_s.downcase
              if crit.include?("below")
                cf[:above_average] = false
              elsif crit.include?("above")
                cf[:above_average] = true
              end
              cf[:equal_average] = true if crit.include?("equal")
              cf[:standard_deviation] = ::Regexp.last_match(1).to_i if crit =~ /(\d+)\s*std\s*dev/
            when "blanks" then cf[:type] = :contains_blanks
            when "no_blanks" then cf[:type] = :not_contains_blanks
            when "errors" then cf[:type] = :contains_errors
            when "no_errors" then cf[:type] = :not_contains_errors
            when "2_color_scale"
              cf[:type] = :color_scale
              cf[:color_scale] = { colors: color_scale_colors(opts, min_color: "FF7128", max_color: "FFEF9C") }
            when "3_color_scale"
              cf[:type] = :color_scale
              cf[:color_scale] = {
                thresholds: [{ type: :min }, { type: :percentile, value: 50 }, { type: :max }],
                colors: color_scale_colors(opts, min_color: "F8696B", mid_color: "FFEB84", max_color: "63BE7B")
              }
            when "icon_set"
              cf[:type] = :icon_set
              cf[:icon_set] = { icon_style: normalize_icon_style(opts[:icon_style]) }.compact
            when "data_bar"
              cf[:type] = :data_bar
              cf[:data_bar] ||= { color: Colors.to_hex(opts[:bar_color] || opts[:color]) || "638EC6" }
            else
              cf[:type] = ValueConversion.symbol(opts[:type])
            end
          end

          op_map = {
            "between" => :between,
            "not between" => :not_between,
            "equal to" => :equal,
            "==" => :equal,
            "=" => :equal,
            "not equal to" => :not_equal,
            "!=" => :not_equal,
            "greater than" => :greater_than,
            ">" => :greater_than,
            "less than" => :less_than,
            "<" => :less_than,
            "greater than or equal to" => :greater_than_or_equal,
            ">=" => :greater_than_or_equal,
            "less than or equal to" => :less_than_or_equal,
            "<=" => :less_than_or_equal
          }
          if opts[:criteria] && !%w[time_period top bottom average].include?(type_str)
            op_key = opts[:criteria].to_s.downcase
            cf[:operator] = op_map[op_key] || ValueConversion.symbol(opts[:criteria])
          end

          first_formula = opts[:formula] || opts[:value] || opts[:minimum]
          cf[:formulas] ||= [first_formula, opts[:formula2] || opts[:maximum]].compact.map(&:to_s) if first_formula

          fmt = opts[:format]
          if fmt
            font_color = fmt.font_color ? Colors.to_hex(fmt.font_color) : nil
            cf[:font_color] = font_color if font_color
            fill_color = Colors.to_hex(fmt.bg_color || fmt.fg_color)
            cf[:fill_color] = fill_color if fill_color
            cf[:bold] = true if fmt.bold?
            cf[:italic] = true if fmt.italic?
            cf[:underline] = true if fmt.underline?
            cf[:font_size] = fmt.size if fmt.size
          end

          cf.slice(*XLSXRB_CONDITIONAL_FORMAT_KEYS)
        end
      end
    end
  end
end
