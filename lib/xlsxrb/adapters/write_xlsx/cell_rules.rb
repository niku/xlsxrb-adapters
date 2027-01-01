# frozen_string_literal: true

# rbs_inline: enabled

require "xlsxrb"
require_relative "constants"
require_relative "colors"
require_relative "utility"
require_relative "format"
require_relative "../value_conversion"

module Xlsxrb
  module Adapters
    module Writexlsx
      # Converts the options of Worksheet#data_validation and Worksheet#conditional_formatting into the ones of xlsxrb.
      #
      # Options that already have the name that xlsxrb gives them are kept.
      module CellRules
        # Data validation keys that xlsxrb accepts; other write_xlsx options are translated, not passed through.
        DATA_VALIDATION_KEYS = %i[
          type operator formula1 formula2 list allow_blank show_input_message show_error_message
          hide_drop_down ime_mode prompt_title prompt error_title error error_style
        ].freeze #: Array[Symbol]

        # Conditional format keys that xlsxrb accepts; other write_xlsx options are translated, not passed through.
        CONDITIONAL_FORMAT_KEYS = %i[
          sqref columns rows except_rows type operator formulas priority differential_format differential_format_id
          font fill fill_color font_color bold italic underline font_name font_size stop_if_true
          above_average equal_average standard_deviation rank percent bottom text time_period
          color_scale data_bar icon_set pivot
        ].freeze #: Array[Symbol]

        # Maps the words and the signs of a comparison to xlsxrb Symbols.
        OPERATORS = {
          "between" => :between,
          "not between" => :not_between,
          "equal to" => :equal,
          "==" => :equal,
          "=" => :equal,
          "not equal to" => :not_equal,
          "!=" => :not_equal,
          "<>" => :not_equal,
          "greater than" => :greater_than,
          ">" => :greater_than,
          "less than" => :less_than,
          "<" => :less_than,
          "greater than or equal to" => :greater_than_or_equal,
          ">=" => :greater_than_or_equal,
          "less than or equal to" => :less_than_or_equal,
          "<=" => :less_than_or_equal
        }.freeze #: Hash[String, Symbol]

        # Maps the :validate words to xlsxrb Symbols.
        VALIDATION_TYPES = {
          "any" => :none,
          "any value" => :none,
          "whole number" => :whole,
          "whole" => :whole,
          "integer" => :whole,
          "decimal" => :decimal,
          "list" => :list,
          "date" => :date,
          "time" => :time,
          "text length" => :text_length,
          "length" => :text_length,
          "custom" => :custom
        }.freeze #: Hash[String, Symbol]

        # Maps the :criteria words of a rule on a text to its xlsxrb type.
        TEXT_RULES = {
          "containing" => :contains_text,
          "not containing" => :not_contains_text,
          "begins with" => :begins_with,
          "ends with" => :ends_with
        }.freeze #: Hash[String, Symbol]

        # Maps the :type words that need no other option to xlsxrb Symbols.
        PLAIN_RULES = {
          "duplicate" => :duplicate_values,
          "unique" => :unique_values,
          "blanks" => :contains_blanks,
          "no_blanks" => :not_contains_blanks,
          "errors" => :contains_errors,
          "no_errors" => :not_contains_errors
        }.freeze #: Hash[String, Symbol]

        # The formulas that Excel writes for the rules on a period.
        TIME_PERIOD_FORMULAS = {
          yesterday: "FLOOR(%<cell>s,1)=TODAY()-1",
          today: "FLOOR(%<cell>s,1)=TODAY()",
          tomorrow: "FLOOR(%<cell>s,1)=TODAY()+1",
          last7_days: "AND(TODAY()-FLOOR(%<cell>s,1)<=6,FLOOR(%<cell>s,1)<=TODAY())",
          last_week: "AND(TODAY()-ROUNDDOWN(%<cell>s,0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(%<cell>s,0)<(WEEKDAY(TODAY())+7))",
          this_week: "AND(TODAY()-ROUNDDOWN(%<cell>s,0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(%<cell>s,0)-TODAY()<=7-WEEKDAY(TODAY()))",
          next_week: "AND(ROUNDDOWN(%<cell>s,0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(%<cell>s,0)-TODAY()<(15-WEEKDAY(TODAY())))",
          last_month: "AND(MONTH(%<cell>s)=MONTH(EDATE(TODAY(),0-1)),YEAR(%<cell>s)=YEAR(EDATE(TODAY(),0-1)))",
          this_month: "AND(MONTH(%<cell>s)=MONTH(TODAY()),YEAR(%<cell>s)=YEAR(TODAY()))",
          next_month: "AND(MONTH(%<cell>s)=MONTH(EDATE(TODAY(),0+1)),YEAR(%<cell>s)=YEAR(EDATE(TODAY(),0+1)))"
        }.freeze #: Hash[Symbol, String]

        # Maps write_xlsx icon set names to canonical xlsxrb Symbols.
        ICON_STYLES = {
          "3_arrows" => :three_arrows,
          "3_arrows_gray" => :three_arrows_gray,
          "3_flags" => :three_flags,
          "3_traffic_lights" => :three_traffic_lights1,
          "3_traffic_lights1" => :three_traffic_lights1,
          "3_traffic_lights_rimmed" => :three_traffic_lights2,
          "3_traffic_lights2" => :three_traffic_lights2,
          "3_signs" => :three_signs,
          "3_symbols_circled" => :three_symbols,
          "3_symbols" => :three_symbols2,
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

        # The percentages where the icons of a set change, from the highest icon to the second lowest.
        ICON_LIMITS = { "three" => [67, 33], "four" => [75, 50, 25], "five" => [80, 60, 40, 20] }.freeze #: Hash[String, Array[Integer]]

        # Maps the numbers of the fill patterns to the words of xlsxrb. 1 is a solid fill.
        PATTERNS = %i[
          none solid medium_gray dark_gray light_gray dark_horizontal dark_vertical dark_down dark_up dark_grid
          dark_trellis light_horizontal light_vertical light_down light_up light_grid light_trellis gray125 gray0625
        ].freeze #: Array[Symbol]

        # Strings that Excel reads as a cell, as a number, or as a quoted text in the value of a rule on cells.
        UNQUOTED_VALUE = /\A(?:=|\$?[A-Z]{1,3}\$?\d+|[+-]?(?=\d|\.\d)\d*(?:\.\d*)?(?:[Ee][+-]?\d+)?\z|".*"\z)/m #: Regexp
        private_constant :ICON_LIMITS, :PATTERNS, :UNQUOTED_VALUE

        # @param opts [Hash] The options of Worksheet#data_validation.
        # @param date1904 [Boolean] Whether the dates of the workbook count from 1904.
        # @return [Hash, nil] The options of xlsxrb, or nil if the validation does nothing.
        #: (Hash[Symbol, untyped] opts, ?date1904: bool) -> Hash[Symbol, untyped]?
        def self.data_validation(opts, date1904: false)
          dv = opts.slice(*DATA_VALIDATION_KEYS)
          dv[:type] = VALIDATION_TYPES[opts[:validate].to_s.downcase] || ValueConversion.symbol(opts[:validate]) if opts[:validate]
          return nil if opts[:validate] && dv[:type] == :none && !(opts[:input_title] || opts[:input_message] || dv[:prompt] || dv[:prompt_title])

          dv[:operator] = operator(opts[:criteria]) if opts[:criteria]
          dv.delete(:operator) if %i[none list custom].include?(dv[:type])

          first = [opts[:minimum], opts[:source], opts[:value]].find { |value| !value.nil? }
          last = opts[:maximum] if [nil, :between, :not_between].include?(dv[:operator])
          first, last = [first, last].map { |value| serial(value, date1904) } if %i[date time].include?(dv[:type])
          last = nil if %i[list custom].include?(dv[:type])
          if first.is_a?(Array)
            dv[:list] = first
          elsif dv[:type] != :none
            dv[:formula1] ||= formula_text(first) unless first.nil?
            dv[:formula2] ||= formula_text(last) unless last.nil?
          end

          dv.merge!(validation_flags(opts, dv)).merge!(validation_messages(opts, dv))
        end

        # @param opts [Hash] The options of Worksheet#conditional_formatting.
        # @param start_cell [String] The first cell of the range, to which the formulas of a rule refer.
        # @param date1904 [Boolean] Whether the dates of the workbook count from 1904.
        # @return [Hash] The options of xlsxrb.
        #: (Hash[Symbol, untyped] opts, start_cell: String, ?date1904: bool) -> Hash[Symbol, untyped]
        def self.conditional_format(opts, start_cell:, date1904: false)
          cf = opts.slice(*CONDITIONAL_FORMAT_KEYS)
          cf[:differential_format] = opts[:dxf] if opts[:dxf]
          cf[:stop_if_true] = ValueConversion.flag(opts[:stop_if_true]) unless opts[:stop_if_true].nil?

          type = opts[:type].to_s.downcase
          cf.merge!(
            case type
            when "cell" then comparison(opts, :cell_is)
            when "date", "time" then comparison(opts.merge(rule_dates(opts, date1904)), :cell_is)
            when "formula", "expression" then { type: :expression, formulas: opts[:formulas] || [opts[:criteria] || opts[:formula] || opts[:value]].compact.map(&:to_s) }
            when "text" then text_rule(opts)
            when "time_period" then time_period_rule(opts, start_cell)
            when "top", "bottom" then top_rule(opts, type)
            when "average" then average_rule(opts)
            when "2_color_scale", "3_color_scale" then { type: :color_scale, color_scale: color_scale(opts, type) }
            when "data_bar" then { type: :data_bar, data_bar: opts[:data_bar] || data_bar(opts) }
            when "icon_set" then { type: :icon_set, icon_set: opts[:icon_set] || icon_set(opts) }
            when *PLAIN_RULES.keys then { type: PLAIN_RULES.fetch(type) }
            else comparison(opts, ValueConversion.symbol(opts[:type]), quote: false)
            end
          )
          # A color scale and a data bar take no format.
          cf.merge!(format_options(opts[:format], cf[:differential_format])) if opts[:format] && !%i[color_scale data_bar].include?(cf[:type])
          cf.compact
        end

        # @param name [String, Symbol, nil] Name of an icon set.
        # @return [Symbol, nil]
        #: (untyped name) -> Symbol?
        def self.icon_style(name)
          return nil if name.nil?
          # The words of the file differ from those of write_xlsx in this one.
          return :three_symbols if name.to_s == "3Symbols"

          key = name.to_s.gsub(/([a-z\d])([A-Z])/, '\1_\2').downcase
          ICON_STYLES[key] || key.to_sym
        end

        class << self
          private

          #: (untyped criteria) -> Symbol?
          def operator(criteria)
            OPERATORS[criteria.to_s.downcase] || ValueConversion.symbol(criteria)
          end

          # Returns the serial number of a date or a time. Like write_xlsx, it takes the Strings with a "T" only.
          #
          #: (untyped value, bool date1904) -> untyped
          def serial(value, date1904)
            return value unless value.is_a?(::Date) || value.is_a?(::Time) || (value.is_a?(String) && value.match?(/\dT|T\d/) && !value.match?(/[^0-9T:\-.Z\s]/))

            number = Utility.convert_date_time(value, date1904) || (return value)
            number == number.to_i ? number.to_i : number
          end

          #: (Hash[Symbol, untyped] opts, bool date1904) -> Hash[Symbol, untyped]
          def rule_dates(opts, date1904)
            opts.slice(:value, :minimum, :maximum).transform_values do |value|
              date = serial(value, date1904)
              raise WriteXLSXOptionParameterError, "Invalid date/time value '#{value}' in conditional_formatting()" if date.is_a?(String) && date.match?(/\dT|T\d/)

              date
            end
          end

          #: (untyped value) -> String
          def formula_text(value)
            value.to_s.delete_prefix("=")
          end

          # Returns the value of a rule on cells, where a text that is neither a cell nor a number is quoted.
          #
          #: (untyped value) -> untyped
          def cell_value(value)
            return value if !value.is_a?(String) || value.match?(UNQUOTED_VALUE)

            "\"#{value.gsub('"', '""')}\""
          end

          # @param quote [Boolean] Whether a value that is a text is quoted. The two ends of a range never are.
          #: (Hash[Symbol, untyped] opts, Symbol? type, ?quote: bool) -> Hash[Symbol, untyped]
          def comparison(opts, type, quote: true)
            rule = { type: type } #: Hash[Symbol, untyped]
            rule[:operator] = operator(opts[:criteria]) if opts[:criteria]
            return rule if opts[:formulas]

            value = opts[:formula] || opts[:value]
            formulas = if %i[between not_between].include?(rule[:operator]) || value.nil?
                         [opts[:minimum] || value, opts[:formula2] || opts[:maximum]]
                       else
                         [quote ? cell_value(value) : value, opts[:formula2]]
                       end
            formulas = formulas.compact.map(&:to_s)
            rule[:formulas] = formulas unless formulas.empty?
            rule
          end

          #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
          def text_rule(opts)
            criteria = opts[:criteria].to_s.downcase
            type = TEXT_RULES[criteria]
            raise WriteXLSXOptionParameterError, "Invalid text criteria '#{opts[:criteria]}' in conditional_formatting()" unless type

            { type: type, text: (opts[:text] || opts[:value]).to_s }
          end

          #: (Hash[Symbol, untyped] opts, String start_cell) -> Hash[Symbol, untyped]
          def time_period_rule(opts, start_cell)
            words = ValueConversion.symbol(opts[:criteria] || opts[:time_period]).to_s
            period = words.tr(" ", "_").sub("last_7", "last7").to_sym unless words.empty?
            formula = TIME_PERIOD_FORMULAS[period] if period
            rule = { type: :time_period, time_period: period } #: Hash[Symbol, untyped]
            rule[:formulas] = [format(formula, cell: start_cell)] if formula && opts[:formulas].nil?
            rule
          end

          #: (Hash[Symbol, untyped] opts, String type) -> Hash[Symbol, untyped]
          def top_rule(opts, type)
            rule = { type: :top10, rank: (opts[:rank] || opts[:value] || 10).to_i } #: Hash[Symbol, untyped]
            rule[:bottom] = true if type == "bottom"
            rule[:percent] = true if opts[:criteria].to_s.include?("%")
            rule
          end

          #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
          def average_rule(opts)
            criteria = opts[:criteria].to_s.downcase
            rule = { type: :above_average } #: Hash[Symbol, untyped]
            if criteria.include?("below")
              rule[:above_average] = false
            elsif criteria.include?("above")
              rule[:above_average] = true
            end
            rule[:equal_average] = true if criteria.include?("equal")
            deviations = criteria[/(\d+)\s*std\s*dev/, 1]
            rule[:standard_deviation] = deviations.to_i if deviations
            rule
          end

          #: (Hash[Symbol, untyped] opts, String type) -> Hash[Symbol, untyped]
          def color_scale(opts, type)
            return opts[:color_scale] if opts[:color_scale]

            defaults = if type == "2_color_scale"
                         { min: "FF7128", max: "FFEF9C" }
                       else
                         { min: "F8696B", mid: "FFEB84", max: "63BE7B" }
                       end
            colors = opts[:colors] || defaults.map { |point, color| opts[:"#{point}_color"] || color }
            scale = { colors: colors.map { |color| Colors.to_hex(color) || color } } #: Hash[Symbol, untyped]
            points = defaults.keys
            scale[:thresholds] = points.map { |point| threshold(opts, point) } if points.size == colors.size
            scale
          end

          #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
          def data_bar(opts)
            bar = {
              color: Colors.to_hex(opts[:bar_color] || opts[:color]) || "638EC6",
              thresholds: %i[min max].map { |point| threshold(opts, point) }
            } #: Hash[Symbol, untyped]
            bar[:show_value] = false if Utility.ptrue?(opts[:bar_only])
            bar
          end

          # Returns the point of a color scale or a data bar.
          #
          #: (Hash[Symbol, untyped] opts, Symbol point) -> Hash[Symbol, untyped]
          def threshold(opts, point)
            type = opts[:"#{point}_type"] || (point == :mid ? :percentile : point)
            type = threshold_type(type)
            return { type: type } if %i[min max].include?(type)

            value = opts[:"#{point}_value"]
            value = (point == :mid ? 50 : 0) if value.nil?
            { type: type, value: formula_text(value) }
          end

          #: (untyped type) -> Symbol?
          def threshold_type(type)
            type.to_s == "num" ? :number : ValueConversion.symbol(type)
          end

          #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
          def icon_set(opts)
            style = icon_style(opts[:icon_style])
            set = { icon_style: style } #: Hash[Symbol, untyped]
            set[:show_value] = false if Utility.ptrue?(opts[:icons_only])
            set[:reverse] = true if Utility.ptrue?(opts[:reverse_icons])
            set[:thresholds] = icon_thresholds(opts[:icons], style) if opts[:icons]
            set.compact
          end

          # write_xlsx lists the icons from the highest one. The lowest one has no limit.
          #
          #: (Array[Hash[Symbol, untyped]] icons, Symbol? style) -> Array[Hash[Symbol, untyped]]
          def icon_thresholds(icons, style)
            limits = ICON_LIMITS.fetch(style.to_s[/\A[a-z]+/].to_s, ICON_LIMITS.fetch("three"))
            upper = limits.each_with_index.map do |limit, index|
              icon = icons[index] || {}
              threshold = { type: threshold_type(icon[:type] || :percent), value: formula_text(icon[:value] || limit) } #: Hash[Symbol, untyped]
              threshold[:greater_than_or_equal] = false if icon[:criteria] == ">"
              threshold
            end
            [{ type: :percent, value: "0" }, *upper.reverse]
          end

          #: (Hash[Symbol, untyped] opts, Hash[Symbol, untyped] given) -> Hash[Symbol, untyped]
          def validation_flags(opts, given)
            flags = {} #: Hash[Symbol, untyped]
            # write_xlsx turns these three on unless they are 0.
            { allow_blank: :ignore_blank, show_input_message: :show_input, show_error_message: :show_error }.each do |key, option|
              next if given.key?(key)

              flag = ValueConversion.flag(opts[option])
              flags[key] = flag != false if opts[:validate] || !flag.nil?
            end
            flags[:hide_drop_down] = true if [0, false].include?(opts[:dropdown]) || opts[:show_drop_down] || opts[:show_dropdown]
            flags
          end

          #: (Hash[Symbol, untyped] opts, Hash[Symbol, untyped] given) -> Hash[Symbol, untyped]
          def validation_messages(opts, given)
            {
              ime_mode: ValueConversion.symbol(opts[:ime_mode] || opts[:imeMode]),
              prompt_title: opts[:input_title]&.to_s,
              prompt: opts[:input_message]&.to_s,
              error_title: opts[:error_title]&.to_s,
              error: opts[:error_message]&.to_s,
              error_style: ValueConversion.symbol(opts[:error_type])
            }.reject { |key, value| value.nil? || (given[key] && key != :ime_mode) }
          end

          # Returns the format of a rule. Excel takes no size and no name of a font in it.
          #
          #: (untyped format, untyped given) -> Hash[Symbol, untyped]
          def format_options(format, given)
            options = { font: rule_font(format), fill: rule_fill(format) }.compact #: Hash[Symbol, untyped]
            others = { border: rule_border(format), number_format: rule_number_format(format) }.compact
            options[:differential_format] = others unless given || others.empty?
            options
          end

          #: (untyped format) -> Hash[Symbol, untyped]?
          def rule_font(format)
            font = format.explicit_font_hash.except(:name, :size, :vertical_align)
            font unless font.empty?
          end

          #: (untyped format) -> Hash[Symbol, untyped]?
          def rule_fill(format)
            foreground = Colors.to_hex(format.fg_color)
            background = Colors.to_hex(format.bg_color)
            pattern = format.pattern.to_i
            return { pattern_type: PATTERNS[pattern], foreground_color: foreground, background_color: background }.compact if pattern > 1 && PATTERNS[pattern]

            color = background || foreground
            { pattern_type: :solid, foreground_color: color } if color
          end

          #: (untyped format) -> Hash[Symbol, untyped]?
          def rule_border(format)
            sides = %i[left right top bottom].filter_map do |side|
              style = format.public_send(side)
              next if [nil, 0, "0"].include?(style)

              [side, { style: ValueConversion.number(style), color: Colors.to_hex(format.public_send(:"#{side}_color")) }.compact]
            end
            sides.to_h unless sides.empty?
          end

          #: (untyped format) -> Hash[Symbol, untyped]?
          def rule_number_format(format)
            code = format.num_format
            index = format.num_format_index
            return { number_format_id: index } if index && index != 0

            { format_code: code } unless code.nil? || code.to_s.empty? || code == "General"
          end
        end
      end
    end
  end
end
