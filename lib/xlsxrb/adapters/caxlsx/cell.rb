# frozen_string_literal: true

# rbs_inline: enabled

require "date"
require "time"
require "cgi/escape"
require_relative "constants"
require_relative "util"
require_relative "color"
require_relative "rich_text"

module Xlsxrb
  module Adapters
    module Caxlsx
      # A single cell in a worksheet
      class Cell
        include OptionsParser

        attr_reader :row #: untyped
        attr_reader :value #: untyped
        attr_accessor :formula_value #: untyped
        attr_accessor :raw_style #: Hash[Symbol, untyped]?
        attr_reader :ssti #: Integer?
        attr_reader :name #: String?

        # Inline style accessors
        attr_reader :font_name #: String?
        attr_reader :charset #: Integer?
        attr_reader :family #: Integer?
        attr_reader :b #: bool?
        attr_reader :i #: bool?
        attr_reader :strike #: bool?
        attr_reader :outline #: bool?
        attr_reader :shadow #: bool?
        attr_reader :condense #: bool?
        attr_reader :extend #: bool?
        attr_reader :u #: Symbol?
        attr_reader :color #: Color?
        attr_reader :sz #: Integer?
        attr_reader :vertAlign #: Symbol?
        attr_reader :scheme #: Symbol?

        INLINE_STYLES = %i[
          value type font_name charset family b i strike outline
          shadow condense extend u vertAlign sz color scheme
        ].freeze

        CELL_TYPES = %i[date time float integer richtext string boolean iso_8601 text].freeze
        CELL_REFERENCE_REGEX = /([A-Z]+)([0-9]+)/

        # @param row [Row]
        # @param value [Object, nil]
        # @param options [Hash]
        #: (untyped row, ?untyped value, ?Hash[Symbol, untyped] options) -> void
        def initialize(row, value = nil, options = {})
          @row = row
          type = options.delete(:type) || cell_type_from_value(value)
          self.type = type unless type == :string

          val = options.delete(:style)
          self.style = val unless val.nil? || val.zero?

          val = options.delete(:formula_value)
          self.formula_value = val unless val.nil?

          val = options.delete(:escape_formulas)
          self.escape_formulas = val unless val.nil?

          val = options.delete(:secure_formulas)
          self.secure_formulas = val unless val.nil?

          parse_options(options) unless options.empty?

          self.value = value
          @value.cell = self if contains_rich_text? && @value.respond_to?(:cell=)
        end

        #: () -> Integer
        def style
          defined?(@style) && @style ? @style : 0
        end

        #: (untyped v) -> void
        def style=(v)
          Caxlsx.validate_unsigned_int(v)
          count = styles.cellXfs.size
          raise ArgumentError, "Invalid cellXfs id" unless v < count

          @style = v.to_i
        end

        #: () -> Integer
        def effective_style_index
          if needs_quote_prefix?
            styles.quote_prefix_style_for(style)
          else
            style
          end
        end

        #: () -> String
        def style_str
          effective_style_index.to_s
        end

        # Merges an additional style definition into this cell
        # @param style [Hash]
        #: (Hash[Symbol, untyped] style) -> void
        def add_style(style)
          self.raw_style ||= {}
          new_style = Caxlsx.hash_deep_merge(@raw_style || {}, style)

          all_edges = %i[top right bottom left]
          if @raw_style && @raw_style[:border] && style[:border]
            border_at = ((@raw_style[:border][:edges] || all_edges) + (style[:border][:edges] || all_edges)).uniq.sort
            new_style[:border][:edges] = border_at
          elsif style[:border]
            new_style[:border] = style[:border]
          end

          self.raw_style = new_style
          wb = @row.worksheet.workbook
          wb.styled_cells << self
        end

        #: () -> Symbol
        def type
          defined?(@type) && @type ? @type : :string
        end

        #: (untyped v) -> void
        def type=(v)
          RestrictionValidator.validate :cell_type, CELL_TYPES, v
          @type = v.to_sym
          self.value = @value if defined?(@value) && !@value.nil?
        end

        #: () -> untyped
        def escape_formulas
          defined?(@escape_formulas) && !@escape_formulas.nil? ? @escape_formulas : @row.worksheet.escape_formulas
        end

        #: (untyped v) -> void
        def escape_formulas=(v)
          Caxlsx.validate_boolean(v)
          @escape_formulas = v
        end

        #: () -> untyped
        def secure_formulas
          defined?(@secure_formulas) && !@secure_formulas.nil? ? @secure_formulas : @row.worksheet.secure_formulas
        end

        #: (untyped v) -> void
        def secure_formulas=(v)
          Caxlsx.validate_boolean(v)
          @secure_formulas = v
        end

        #: () -> bool
        def needs_quote_prefix?
          return false unless truthy_flag?(secure_formulas)
          return false unless %i[string text].include?(type)
          return false if @value.nil? || @value.empty?

          stripped = @value.lstrip
          return false if safe_negative?(stripped)

          stripped.start_with?(FORMULA_PREFIX, *SECONDARY_FORMULA_PREFIXES)
        end

        #: (untyped v) -> void
        def value=(v)
          @value = cast_value(v)
        end

        #: () -> bool
        def is_text_run?
          defined?(@is_text_run) && @is_text_run && !contains_rich_text?
        end

        #: () -> bool
        def contains_rich_text?
          type == :richtext
        end

        #: () -> bool
        def plain_string?
          %i[string text].include?(type) &&
            !value.nil? &&
            !value.to_s.empty? &&
            !is_text_run? &&
            !is_formula? &&
            !is_array_formula?
        end

        #: () -> bool
        def is_formula?
          return false if truthy_flag?(escape_formulas) || truthy_flag?(secure_formulas)

          type == :string && @value.to_s.start_with?(FORMULA_PREFIX)
        end

        #: () -> bool
        def is_array_formula?
          return false if truthy_flag?(escape_formulas) || truthy_flag?(secure_formulas)

          type == :string && @value.to_s.start_with?(ARRAY_FORMULA_PREFIX) && @value.to_s.end_with?(ARRAY_FORMULA_SUFFIX)
        end

        #: () -> Integer
        def index
          @row.cells.index(self) || 0
        end

        #: () -> String
        def r
          Caxlsx.cell_r(index, @row.row_index)
        end

        #: () -> String
        def r_abs
          m = CELL_REFERENCE_REGEX.match(r)
          m ? "$#{m[1]}$#{m[2]}" : "$A$1"
        end

        # @param absolute [Boolean]
        # @return [String]
        #: (?bool absolute) -> String
        def reference(absolute = true)
          absolute ? r_abs : r
        end

        #: () -> Array[Integer]
        def pos
          [index, @row.row_index]
        end

        #: (String label) -> void
        def name=(label)
          @row.worksheet.workbook.add_defined_name "#{@row.worksheet.name}!#{r_abs}", name: label
          @name = label
        end

        #: (untyped target) -> void
        def merge(target)
          start_ref, stop_ref = if target.is_a?(String)
                                  [r, target]
                                elsif target.is_a?(Cell)
                                  Caxlsx.sort_cells([self, target]).map(&:r)
                                end
          @row.worksheet.merge_cells("#{start_ref}:#{stop_ref}") unless stop_ref.nil?
        end

        #: () -> Float?
        def autowidth
          return nil if @value.nil? || is_formula?

          if contains_rich_text?
            string_width("", font_size) + @value.autowidth
          elsif @style && !@style.zero? && styles.cellXfs[@style]&.alignment&.wrapText
            max_w = 0.0
            @value.to_s.split(/\r?\n/).each do |line|
              w = string_width(line, font_size)
              max_w = w if w > max_w
            end
            max_w
          else
            string_width(@value, font_size)
          end
        end

        #: () -> String
        def clean_value
          if %i[string text].include?(type) && !Caxlsx.trust_input
            Caxlsx.sanitize(::CGI.escapeHTML(@value.to_s))
          else
            @value.to_s
          end
        end

        # Inline style setters
        #: (untyped v) -> void
        def font_name=(v)
          set_run_style :validate_string, :font_name, v
        end

        #: (untyped v) -> void
        def charset=(v)
          set_run_style :validate_unsigned_int, :charset, v
        end

        #: (untyped v) -> void
        def family=(v)
          set_run_style :validate_family, :family, v
        end

        #: (untyped v) -> void
        def b=(v)
          set_run_style :validate_boolean, :b, v
        end

        #: (untyped v) -> void
        def i=(v)
          set_run_style :validate_boolean, :i, v
        end

        #: (untyped v) -> void
        def strike=(v)
          set_run_style :validate_boolean, :strike, v
        end

        #: (untyped v) -> void
        def outline=(v)
          set_run_style :validate_boolean, :outline, v
        end

        #: (untyped v) -> void
        def shadow=(v)
          set_run_style :validate_boolean, :shadow, v
        end

        #: (untyped v) -> void
        def condense=(v)
          set_run_style :validate_boolean, :condense, v
        end

        #: (untyped v) -> void
        def extend=(v)
          set_run_style :validate_boolean, :extend, v
        end

        #: (untyped v) -> void
        def u=(v)
          v = :single if [true, 1, "true"].include?(v) || (v.is_a?(Symbol) && v.to_s == "true")
          v = :none if [false, 0, "false"].include?(v) || (v.is_a?(Symbol) && v.to_s == "false")
          set_run_style :validate_cell_u, :u, v
        end

        #: (untyped v) -> void
        def color=(v)
          @color = v.is_a?(Color) ? v : Color.new(rgb: v)
          @is_text_run = true
        end

        #: (untyped v) -> void
        def sz=(v)
          set_run_style :validate_unsigned_int, :sz, v
        end

        #: (untyped v) -> void
        def vertAlign=(v)
          RestrictionValidator.validate :cell_vertAlign, %i[baseline subscript superscript], v
          set_run_style nil, :vertAlign, v
        end

        #: (untyped v) -> void
        def scheme=(v)
          RestrictionValidator.validate :cell_scheme, %i[none major minor], v
          set_run_style nil, :scheme, v
        end

        #: (untyped v) -> void
        def ssti=(v)
          Caxlsx.validate_unsigned_int(v)
          @ssti = v.to_i
        end

        #: (Integer r_index, Integer c_index, ?String str) -> String
        def to_xml_string(r_index, c_index, str = +"")
          CellSerializer.to_xml_string(r_index, c_index, self, str)
        end

        # Converts adapter cell to native Xlsxrb::Elements::Cell
        # @param r_idx [Integer, nil]
        # @param c_idx [Integer, nil]
        # @return [Xlsxrb::Elements::Cell]
        #: (?Integer? r_idx, ?Integer? c_idx) -> Xlsxrb::Elements::Cell
        def to_xlsxrb(r_idx = nil, c_idx = nil)
          r_idx ||= @row.row_index
          c_idx ||= index

          cell_val = if is_formula?
                       # A formula cell holds its cached result; the expression itself goes into formula_obj below
                       @formula_value
                     elsif contains_rich_text?
                       @value.to_xlsxrb
                     elsif is_text_run?
                       font = {}
                       font[:bold] = @b unless @b.nil?
                       font[:italic] = @i unless @i.nil?
                       font[:strike] = @strike unless @strike.nil?
                       font[:underline] = @u unless @u.nil?
                       font[:vertical_align] = @vertAlign unless @vertAlign.nil?
                       font[:size] = @sz unless @sz.nil?
                       font[:color] = @color&.rgb unless @color.nil?
                       font[:name] = @font_name unless @font_name.nil?
                       font[:family] = @family unless @family.nil?
                       font[:scheme] = @scheme unless @scheme.nil?
                       font_h = font.compact
                       run = Xlsxrb::Elements::RichTextRun.new(text: @value.to_s, font: font_h.empty? ? nil : font_h)
                       Xlsxrb::Elements::RichText.new(runs: [run])
                     elsif type == :boolean
                       @value == 1
                     elsif (@value.is_a?(Date) || @value.is_a?(Time)) && styles.cellXfs[effective_style_index.to_i]&.numFmtId.to_i.zero?
                       # Caxlsx shows a date as its serial number when the style of the cell has no number format
                       date_serial(@value)
                     else
                       @value
                     end

          formula_obj = if is_formula?
                          expr = @value.to_s.delete_prefix("=")
                          Xlsxrb::Elements::Formula.new(expression: expr, cached_value: @formula_value)
                        end

          Xlsxrb::Elements::Cell.new(
            row_index: r_idx,
            column_index: c_idx,
            value: cell_val,
            formula: formula_obj,
            style_index: effective_style_index
          )
        end

        private

        #: (Date | Time value) -> Numeric
        def date_serial(value)
          date1904 = Workbook.date1904 ? true : false
          value.instance_of?(Date) ? Xlsxrb.date_to_serial(value, date1904: date1904) : Xlsxrb.time_to_serial(value, date1904: date1904)
        end

        def styles
          @row.worksheet.styles
        end

        def string_width(string, font_size)
          font_scale = font_size / @row.worksheet.workbook.font_scale_divisor
          (string.to_s.size + 3) * font_scale
        end

        def font_size
          return sz if sz

          font = styles.fonts[styles.cellXfs[style]&.fontId || 0] || styles.fonts.first
          sz_val = font&.sz || 11
          cell_bold = defined?(@b) ? @b : nil
          font&.b || truthy_flag?(cell_bold) ? (sz_val * @row.worksheet.workbook.bold_font_multiplier) : sz_val
        end

        def truthy_flag?(val)
          return false unless val

          ![0, "0", "false"].include?(val) && !(val.is_a?(Symbol) && val.to_s == "false")
        end

        def set_run_style(validator, attr, value)
          return unless INLINE_STYLES.include?(attr.to_sym)

          Caxlsx.send(validator, value) unless validator.nil?
          instance_variable_set(:"@#{attr}", value)
          @is_text_run = true
        end

        def safe_negative?(string)
          return false unless string.start_with?("-")
          return true if string.start_with?("- ")

          Float(string, exception: false) != nil
        end

        def cell_type_from_value(v)
          if v.is_a?(Date)
            :date
          elsif v.is_a?(Time)
            :time
          elsif v.is_a?(TrueClass) || v.is_a?(FalseClass)
            :boolean
          elsif v.respond_to?(:to_i) && Caxlsx::NUMERIC_REGEX.match?(v.to_s)
            :integer
          elsif v.respond_to?(:to_f) && (Caxlsx::SAFE_FLOAT_REGEX.match?(v.to_s) || ((matchdata = Caxlsx::MAYBE_FLOAT_REGEX.match(v.to_s)) && matchdata[:exp].to_i.between?(Float::MIN_10_EXP, Float::MAX_10_EXP)))
            :float
          elsif Caxlsx::ISO_8601_REGEX.match?(v.to_s)
            :iso_8601
          elsif v.is_a?(RichText) || (defined?(Xlsxrb::Elements::RichText) && v.is_a?(Xlsxrb::Elements::RichText))
            :richtext
          else
            :string
          end
        end

        def cast_value(v)
          return v if v.nil? || v.is_a?(RichText)
          return RichText.from_xlsxrb(v) if defined?(Xlsxrb::Elements::RichText) && v.is_a?(Xlsxrb::Elements::RichText)

          case type
          when :date
            self.style = STYLE_DATE if style.zero?
            if !v.is_a?(Date) && v.respond_to?(:to_date)
              v.to_date
            else
              v
            end
          when :time
            self.style = STYLE_DATE if style.zero?
            if !v.is_a?(Time) && v.respond_to?(:to_time)
              v.to_time
            else
              v
            end
          when :float
            v.to_f
          when :integer
            v.to_i
          when :boolean
            v ? 1 : 0
          when :iso_8601
            v
          else
            v.to_s
          end
        end
      end

      # CellSerializer helper
      class CellSerializer
        class << self
          # @param r_index [Integer]
          # @param c_index [Integer]
          # @param cell [Cell]
          # @param str [String]
          # @return [String]
          #: (Integer r_index, Integer c_index, Cell cell, ?String str) -> String
          def to_xml_string(r_index, c_index, cell, str = +"")
            str << '<c r="'
            str << Caxlsx.col_ref(c_index) << Caxlsx.row_ref(r_index)
            str << '" s="' << cell.style_str << '" '
            return str << "/>" if cell.value.nil?

            method = cell.type
            send(method, cell, str)
            str << "</c>"
          end

          # @param cell [Cell]
          # @param str [String]
          # @return [String]
          #: (Cell cell, ?String str) -> String
          def run_xml_string(cell, str = +"")
            if cell.respond_to?(:is_text_run?) && cell.is_text_run?
              valid = RichTextRun::INLINE_STYLES - %i[value type]
              data = Caxlsx.instance_values_for(cell).transform_keys(&:to_sym)
              data = data.select { |key, val| !val.nil? && valid.include?(key) }
              RichText.new(cell.value.to_s, data).to_xml_string(str)
            elsif cell.respond_to?(:contains_rich_text?) && cell.contains_rich_text?
              cell.value.to_xml_string(str)
            else
              clean = cell.respond_to?(:clean_value) ? cell.clean_value : cell.value.to_s
              str << "<t>" << clean.to_s << "</t>"
            end
            str
          end

          #: (Cell cell, ?String str) -> String
          def iso_8601(cell, str = +"")
            value_serialization("d", cell.value, str)
          end

          #: (Cell cell, ?String str) -> String
          def date(cell, str = +"")
            serial = Xlsxrb.date_to_serial(cell.value, date1904: cell.row.worksheet.workbook.date1904)
            value_serialization(false, serial.to_s, str)
          end

          #: (Cell cell, ?String str) -> String
          def time(cell, str = +"")
            serial = Xlsxrb.time_to_serial(cell.value, date1904: cell.row.worksheet.workbook.date1904)
            value_serialization(false, serial.to_s, str)
          end

          #: (Cell cell, ?String str) -> String
          def boolean(cell, str = +"")
            value_serialization("b", cell.value.to_s, str)
          end

          #: (Cell cell, ?String str) -> String
          def float(cell, str = +"")
            numeric(cell, str)
          end

          #: (Cell cell, ?String str) -> String
          def integer(cell, str = +"")
            numeric(cell, str)
          end

          #: (Cell cell, ?String str) -> String
          def formula_serialization(cell, str = +"")
            str << 't="str"><f>' << cell.clean_value.delete_prefix(FORMULA_PREFIX) << "</f>"
            str << "<v>" << cell.formula_value.to_s << "</v>" unless cell.formula_value.nil?
            str
          end

          #: (Cell cell, ?String str) -> String
          def array_formula_serialization(cell, str = +"")
            expr = cell.clean_value.delete_prefix(ARRAY_FORMULA_PREFIX).delete_suffix(ARRAY_FORMULA_SUFFIX)
            str << 't="str"><f t="array" ref="' << cell.r << '">' << expr << "</f>"
            str << "<v>" << cell.formula_value.to_s << "</v>" unless cell.formula_value.nil?
            str
          end

          #: (Cell cell, ?String str) -> String
          def inline_string_serialization(cell, str = +"")
            str << 't="inlineStr"><is>'
            run_xml_string(cell, str)
            str << "</is>"
          end

          #: (Cell cell, ?String str) -> String
          def string(cell, str = +"")
            if cell.is_array_formula?
              array_formula_serialization(cell, str)
            elsif cell.is_formula?
              formula_serialization(cell, str)
            elsif !cell.ssti.nil?
              value_serialization("s", cell.ssti, str)
            else
              inline_string_serialization(cell, str)
            end
          end

          #: (Cell cell, ?String str) -> String
          def richtext(cell, str = +"")
            if cell.ssti.nil?
              inline_string_serialization(cell, str)
            else
              value_serialization("s", cell.ssti, str)
            end
          end

          #: (Cell cell, ?String str) -> String
          def text(cell, str = +"")
            if cell.ssti.nil?
              inline_string_serialization(cell, str)
            else
              value_serialization("s", cell.ssti, str)
            end
          end

          private

          #: (Cell cell, ?String str) -> String
          def numeric(cell, str = +"")
            value_serialization("n", cell.value, str)
          end

          #: (String | false serialization_type, untyped serialization_value, ?String str) -> String
          def value_serialization(serialization_type, serialization_value, str = +"")
            str << 't="' << serialization_type.to_s << '"' if serialization_type
            str << "><v>" << serialization_value.to_s << "</v>"
          end
        end
      end
    end
  end
end
