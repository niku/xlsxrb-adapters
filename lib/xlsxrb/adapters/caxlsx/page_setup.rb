# frozen_string_literal: true

# rbs_inline: enabled

require_relative "util"

module Xlsxrb
  module Adapters
    module Caxlsx
      # Page margins settings
      class PageMargins
        include OptionsParser
        include SerializedAttributes

        DEFAULT_LEFT_RIGHT = 0.75
        DEFAULT_TOP_BOTTOM = 1.00
        DEFAULT_LEFT_RIGHT_TOP_BOTTOM = 1.0
        DEFAULT_HEADER_FOOTER = 0.50

        MARGIN_KEYS = %i[left right top bottom header footer].freeze

        attr_reader :left #: Numeric
        attr_reader :right #: Numeric
        attr_reader :top #: Numeric
        attr_reader :bottom #: Numeric
        attr_reader :header #: Numeric
        attr_reader :footer #: Numeric

        serializable_attributes :left, :right, :top, :bottom, :header, :footer

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @left = @right = DEFAULT_LEFT_RIGHT
          @top = @bottom = DEFAULT_TOP_BOTTOM
          @header = @footer = DEFAULT_HEADER_FOOTER
          parse_options options
        end

        #: (untyped v) -> void
        def left=(v)
          Caxlsx.validate_unsigned_numeric(v)
          @left = v
        end

        #: (untyped v) -> void
        def right=(v)
          Caxlsx.validate_unsigned_numeric(v)
          @right = v
        end

        #: (untyped v) -> void
        def top=(v)
          Caxlsx.validate_unsigned_numeric(v)
          @top = v
        end

        #: (untyped v) -> void
        def bottom=(v)
          Caxlsx.validate_unsigned_numeric(v)
          @bottom = v
        end

        #: (untyped v) -> void
        def header=(v)
          Caxlsx.validate_unsigned_numeric(v)
          @header = v
        end

        #: (untyped v) -> void
        def footer=(v)
          Caxlsx.validate_unsigned_numeric(v)
          @footer = v
        end

        # @param options [Hash]
        #: (Hash[Symbol, untyped] options) -> void
        def set(options)
          parse_options options
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          serialized_tag("pageMargins", str)
        end

        #: () -> Hash[Symbol, Float]
        def to_xlsxrb_hash
          {
            left: @left.to_f,
            right: @right.to_f,
            top: @top.to_f,
            bottom: @bottom.to_f,
            header: @header.to_f,
            footer: @footer.to_f
          }
        end
      end

      # Page setup properties
      class PageSetUpPr
        include OptionsParser
        include SerializedAttributes

        attr_reader :fit_to_page #: bool?
        attr_reader :auto_page_breaks #: bool?

        serializable_attributes :auto_page_breaks, :fit_to_page

        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          parse_options options
        end

        #: (untyped v) -> void
        def fit_to_page=(v)
          Caxlsx.validate_boolean(v)
          @fit_to_page = v
        end

        #: (untyped v) -> void
        def auto_page_breaks=(v)
          Caxlsx.validate_boolean(v)
          @auto_page_breaks = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          serialized_tag("pageSetUpPr", str)
        end
      end

      # Page setup settings
      class PageSetup
        include OptionsParser
        include SerializedAttributes

        attr_reader :paper_size #: Integer?
        attr_reader :scale #: Integer?
        attr_reader :first_page_number #: Integer?
        attr_reader :fit_to_width #: Integer?
        attr_reader :fit_to_height #: Integer?
        attr_reader :page_order #: Symbol?
        attr_reader :orientation #: Symbol?
        attr_reader :use_printer_defaults #: bool?
        attr_reader :black_and_white #: bool?
        attr_reader :draft #: bool?
        attr_reader :cell_comments #: Symbol?
        attr_reader :use_first_page_number #: bool?
        attr_reader :horizontal_dpi #: Integer?
        attr_reader :vertical_dpi #: Integer?
        attr_reader :copies #: Integer?
        attr_reader :paper_width #: String?
        attr_reader :paper_height #: String?

        serializable_attributes :paper_size, :scale, :first_page_number, :fit_to_width, :fit_to_height,
                                :page_order, :orientation, :use_printer_defaults, :black_and_white,
                                :draft, :cell_comments, :use_first_page_number, :horizontal_dpi,
                                :vertical_dpi, :copies, :paper_width, :paper_height

        alias fitToWidth fit_to_width
        alias fitToHeight fit_to_height

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @orientation = nil
          @paper_size = nil
          @scale = nil
          @fit_to_width = nil
          @fit_to_height = nil
          parse_options options
        end

        # @param options [Hash]
        #: (Hash[Symbol, untyped] options) -> void
        def set(options)
          parse_options options
        end

        #: (untyped v) -> void
        def orientation=(v)
          Caxlsx.validate_page_orientation(v)
          @orientation = v
        end

        #: (untyped v) -> void
        def paper_size=(v)
          RestrictionValidator.validate(:paper_size, 1..118, v)
          @paper_size = v
        end

        #: (untyped v) -> void
        def scale=(v)
          Caxlsx.validate_scale_10_400(v)
          @scale = v
        end

        #: (untyped v) -> void
        def fit_to_width=(v)
          Caxlsx.validate_unsigned_int(v)
          @fit_to_width = v
        end
        alias fitToWidth= fit_to_width=

        #: (untyped v) -> void
        def fit_to_height=(v)
          Caxlsx.validate_unsigned_int(v)
          @fit_to_height = v
        end
        alias fitToHeight= fit_to_height=

        #: (untyped v) -> void
        def paper_width=(v)
          Caxlsx.validate_number_with_unit(v)
          @paper_width = v
        end

        #: (untyped v) -> void
        def paper_height=(v)
          Caxlsx.validate_number_with_unit(v)
          @paper_height = v
        end

        #: () -> bool
        def fit_to_page?
          !(@fit_to_width.nil? && @fit_to_height.nil?)
        end
        alias fit_to_page fit_to_page?

        # @param options [Hash{Symbol => untyped}]
        # @return [Array[Integer]]
        #: (?Hash[Symbol, untyped] options) -> Array[Integer]
        def fit_to(options = {})
          self.fit_to_width = options[:width] || 999
          self.fit_to_height = options[:height] || 999
          [@fit_to_width || 999, @fit_to_height || 999]
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          serialized_tag("pageSetup", str)
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          {
            orientation: @orientation,
            paper_size: @paper_size,
            scale: @scale,
            fit_to_width: @fit_to_width,
            fit_to_height: @fit_to_height
          }.compact
        end
      end

      # Print options settings
      class PrintOptions
        include OptionsParser

        attr_reader :grid_lines #: bool
        attr_reader :headings #: bool
        attr_reader :horizontal_centered #: bool
        attr_reader :vertical_centered #: bool

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @grid_lines = false
          @headings = false
          @horizontal_centered = false
          @vertical_centered = false
          parse_options options
        end

        # @param options [Hash]
        #: (Hash[Symbol, untyped] options) -> void
        def set(options)
          parse_options options
        end

        #: (untyped v) -> void
        def grid_lines=(v)
          Caxlsx.validate_boolean(v)
          @grid_lines = v
        end

        #: (untyped v) -> void
        def headings=(v)
          Caxlsx.validate_boolean(v)
          @headings = v
        end

        #: (untyped v) -> void
        def horizontal_centered=(v)
          Caxlsx.validate_boolean(v)
          @horizontal_centered = v
        end

        #: (untyped v) -> void
        def vertical_centered=(v)
          Caxlsx.validate_boolean(v)
          @vertical_centered = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          attrs = %(gridLines="#{Caxlsx.booleanize(@grid_lines) ? 1 : 0}" headings="#{Caxlsx.booleanize(@headings) ? 1 : 0}" horizontalCentered="#{Caxlsx.booleanize(@horizontal_centered) ? 1 : 0}" verticalCentered="#{Caxlsx.booleanize(@vertical_centered) ? 1 : 0}")
          str << "<printOptions #{attrs}/>"
          str
        end

        #: () -> Hash[Symbol, bool]
        def to_xlsxrb_hash
          {
            grid_lines: Caxlsx.booleanize(@grid_lines),
            headings: Caxlsx.booleanize(@headings),
            horizontal_centered: Caxlsx.booleanize(@horizontal_centered),
            vertical_centered: Caxlsx.booleanize(@vertical_centered)
          }
        end
      end

      # Header and footer settings
      class HeaderFooter
        include OptionsParser
        include SerializedAttributes
        include Accessors

        serializable_attributes :different_odd_even, :different_first
        serializable_element_attributes :odd_header, :odd_footer, :even_header, :even_footer, :first_header, :first_footer
        string_attr_accessor :odd_header, :odd_footer, :even_header, :even_footer, :first_header, :first_footer
        boolean_attr_accessor :different_odd_even, :different_first

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          parse_options options
        end

        # @param options [Hash]
        #: (Hash[Symbol, untyped] options) -> void
        def set(options)
          parse_options options
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          serialized_tag("headerFooter", str) do
            serialized_element_attributes(str) do |value|
              ::CGI.escapeHTML(value.to_s)
            end
          end
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          {
            different_first: @different_first,
            different_odd_even: @different_odd_even,
            odd_header: @odd_header,
            odd_footer: @odd_footer,
            even_header: @even_header,
            even_footer: @even_footer,
            first_header: @first_header,
            first_footer: @first_footer
          }.compact
        end
      end

      # Break represents a page break
      class Break
        include OptionsParser
        include Accessors
        include SerializedAttributes

        unsigned_int_attr_accessor :id, :min, :max
        boolean_attr_accessor :man, :pt

        serializable_attributes :id, :min, :max, :man, :pt

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          parse_options options
          yield self if block_given?
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          serialized_tag("brk", str)
        end
      end

      # RowBreaks collection
      class RowBreaks < SimpleTypedList
        def initialize
          super(Break, "rowBreaks")
        end

        #: (Hash[Symbol, untyped] options) -> Break
        def add_break(options)
          self << Break.new(options.merge(max: 16_383, man: true))
          last
        end

        #: (?String str) -> String?
        def to_xml_string(str = +"")
          return if empty?

          str << '<rowBreaks count="' << size.to_s << '" manualBreakCount="' << size.to_s << '">'
          each { |brk| brk.to_xml_string(str) }
          str << "</rowBreaks>"
        end
      end

      # ColBreaks collection
      class ColBreaks < SimpleTypedList
        def initialize
          super(Break, "colBreaks")
        end

        #: (Hash[Symbol, untyped] options) -> Break
        def add_break(options)
          self << Break.new(options.merge(max: 1_048_575, man: true))
          last
        end

        #: (?String str) -> String?
        def to_xml_string(str = +"")
          return if empty?

          str << '<colBreaks count="' << size.to_s << '" manualBreakCount="' << size.to_s << '">'
          each { |brk| brk.to_xml_string(str) }
          str << "</colBreaks>"
        end
      end
    end
  end
end
