# frozen_string_literal: true

# rbs_inline: enabled

require "cgi/escape"
require_relative "util"
require_relative "color"

module Xlsxrb
  module Adapters
    module Caxlsx
      # A single rich text run with formatting options
      class RichTextRun
        include OptionsParser

        attr_accessor :value, :cell #: untyped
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
          font_name charset family b i strike outline
          shadow condense extend u vertAlign sz color scheme
        ].freeze

        # @param value [Object]
        # @param options [Hash]
        #: (untyped value, ?Hash[Symbol, untyped] options) -> void
        def initialize(value, options = {})
          @value = value
          parse_options(options)
        end

        #: (untyped v) -> void

        alias text value
        alias text= value=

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
        end

        #: (untyped v) -> void
        def sz=(v)
          set_run_style :validate_unsigned_int, :sz, v
        end
        alias size sz
        alias size= sz=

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

        #: (untyped validator, Symbol attr, untyped val) -> void
        def set_run_style(validator, attr, val)
          return unless INLINE_STYLES.include?(attr)

          Caxlsx.send(validator, val) unless validator.nil?
          instance_variable_set(:"@#{attr}", val)
        end

        #: (Array[Float] widtharray) -> Array[Float]
        def autowidth(widtharray)
          return widtharray if @value.nil?

          ws = @cell&.row&.worksheet
          ws_styles = ws&.styles
          xf = ws_styles&.cellXfs&.[](@cell.style)
          wrap = xf&.alignment&.wrap_text
          fs = font_size
          if wrap
            first = true
            @value.to_s.split(/\r?\n/, -1).each do |line|
              if first
                first = false
              else
                widtharray << 0.0
              end
              widtharray[-1] = (widtharray[-1] || 0.0) + (line.size * (fs / 10.0))
            end
          else
            widtharray[-1] = (widtharray[-1] || 0.0) + (@value.to_s.size * (fs / 10.0))
          end
          widtharray
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<r><rPr>"
          str << %(<rFont val="#{@font_name}"/>) unless @font_name.nil?
          str << %(<charset val="#{@charset}"/>) unless @charset.nil?
          str << %(<family val="#{@family}"/>) unless @family.nil?
          str << %(<b val="#{Caxlsx.booleanize(@b) ? 1 : 0}"/>) unless @b.nil?
          str << %(<i val="#{Caxlsx.booleanize(@i) ? 1 : 0}"/>) unless @i.nil?
          str << %(<strike val="#{Caxlsx.booleanize(@strike) ? 1 : 0}"/>) unless @strike.nil?
          str << %(<outline val="#{Caxlsx.booleanize(@outline) ? 1 : 0}"/>) unless @outline.nil?
          str << %(<shadow val="#{Caxlsx.booleanize(@shadow) ? 1 : 0}"/>) unless @shadow.nil?
          str << %(<condense val="#{Caxlsx.booleanize(@condense) ? 1 : 0}"/>) unless @condense.nil?
          str << %(<extend val="#{Caxlsx.booleanize(@extend) ? 1 : 0}"/>) unless @extend.nil?
          str << @color.to_xml_string unless @color.nil?
          str << %(<sz val="#{@sz}"/>) unless @sz.nil?
          str << %(<u val="#{@u}"/>) unless @u.nil?
          str << %(<vertAlign val="#{@vertAlign}"/>) unless @vertAlign.nil?
          str << %(<scheme val="#{@scheme}"/>) unless @scheme.nil?
          str << "</rPr>"
          clean = Caxlsx.trust_input ? @value.to_s : ::CGI.escapeHTML(Caxlsx.sanitize(@value.to_s))
          str << "<t>#{clean}</t></r>"
          str
        end

        private

        #: () -> Numeric
        def font_size
          sz_val = @sz
          return sz_val if sz_val

          ws = @cell&.row&.worksheet
          styles_obj = ws&.styles
          return 11 unless styles_obj

          xf = styles_obj.cellXfs[@cell.style || 0]
          font = (xf && styles_obj.fonts[xf.fontId || 0]) || styles_obj.fonts.first
          sz_val = font&.sz || 11
          font&.b || (defined?(@b) && Caxlsx.booleanize(@b) == "1") ? (sz_val * 1.5) : sz_val
        end

        public

        # Converts run font styling to a font hash for Xlsxrb
        #
        # @return [Hash{Symbol => untyped}]
        #: () -> Hash[Symbol, untyped]
        def to_font_hash
          font = {}
          font[:bold] = ValueConversion.flag(@b) unless @b.nil?
          font[:italic] = ValueConversion.flag(@i) unless @i.nil?
          font[:strike] = ValueConversion.flag(@strike) unless @strike.nil?
          font[:underline] = underline_for_xlsxrb unless @u.nil?
          font[:vertical_align] = @vertAlign unless @vertAlign.nil?
          font[:size] = @sz unless @sz.nil?
          font[:color] = @color&.rgb unless @color.nil?
          font[:name] = @font_name unless @font_name.nil?
          font[:family] = @family unless @family.nil?
          font[:scheme] = @scheme unless @scheme.nil?
          font.compact
        end

        # @return [Symbol, Boolean]
        #: () -> untyped
        def underline_for_xlsxrb
          [true, false].include?(@u) ? @u : ValueConversion.symbol(@u)
        end
        private :underline_for_xlsxrb

        # Converts to native Xlsxrb::Elements::RichTextRun.
        #
        # @return [Xlsxrb::Elements::RichTextRun]
        #: () -> Xlsxrb::Elements::RichTextRun
        def to_xlsxrb
          font_h = to_font_hash
          Xlsxrb::Elements::RichTextRun.new(text: @value.to_s, font: font_h.empty? ? nil : font_h)
        end

        # Builds a RichTextRun from native Xlsxrb::Elements::RichTextRun or Hash.
        #
        # @param xlsxrb_run [Xlsxrb::Elements::RichTextRun, Hash{Symbol => untyped}]
        # @return [RichTextRun]
        #: (untyped xlsxrb_run) -> RichTextRun
        def self.from_xlsxrb(xlsxrb_run)
          text = xlsxrb_run.respond_to?(:text) ? xlsxrb_run.text : xlsxrb_run[:text]
          font = xlsxrb_run.respond_to?(:font) ? xlsxrb_run.font : xlsxrb_run[:font]
          opts = {}
          if font
            font_h = font.is_a?(Hash) ? font : font.to_h
            opts[:b] = font_h[:bold] if font_h.key?(:bold)
            opts[:i] = font_h[:italic] if font_h.key?(:italic)
            opts[:strike] = font_h[:strike] if font_h.key?(:strike)
            opts[:u] = font_h[:underline] if font_h.key?(:underline)
            vert = font_h.key?(:vertical_align) ? font_h[:vertical_align] : font_h[:vert_align]
            opts[:vertAlign] = vert unless vert.nil?
            sz_val = font_h[:size] || font_h[:sz]
            opts[:sz] = sz_val unless sz_val.nil?
            if font_h.key?(:color)
              color_val = font_h[:color]
              rgb = if color_val.is_a?(Hash)
                      color_val[:rgb]
                    elsif color_val.respond_to?(:rgb)
                      color_val.rgb
                    else
                      color_val
                    end
              opts[:color] = Color.new(rgb: rgb) if rgb
            end
            opts[:font_name] = font_h[:name] if font_h.key?(:name)
            opts[:family] = font_h[:family] if font_h.key?(:family)
            opts[:scheme] = font_h[:scheme] if font_h.key?(:scheme)
          end
          new(text.to_s, opts)
        end
      end

      # Collection of rich text runs
      class RichText < SimpleTypedList
        attr_reader :cell #: untyped

        # @param text [String, nil]
        # @param options [Hash]
        #: (?String? text, ?Hash[Symbol, untyped] options) ?{ (self) -> void } -> void
        def initialize(text = nil, options = {})
          super(RichTextRun)
          add_run(text, options) unless text.nil?
          yield self if block_given?
        end

        #: (untyped c) -> void
        def cell=(c)
          @cell = c
          each { |run| run.cell = c }
        end

        #: (String text, ?Hash[Symbol, untyped] options) -> RichTextRun
        def add_run(text, options = {})
          run = RichTextRun.new(text, options)
          run.cell = @cell if @cell
          self << run
          run
        end

        #: () -> self
        def runs
          self
        end

        #: () -> Float
        def autowidth
          widtharray = [0.0]
          each { |run| run.autowidth(widtharray) }
          widtharray.max || 0.0
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          each { |run| run.to_xml_string(str) }
          str
        end

        # Converts to native Xlsxrb::Elements::RichText.
        #
        # @return [Xlsxrb::Elements::RichText]
        #: () -> Xlsxrb::Elements::RichText
        def to_xlsxrb
          Xlsxrb::Elements::RichText.new(runs: map(&:to_xlsxrb))
        end

        # Builds a RichText from native Xlsxrb::Elements::RichText.
        #
        # @param xlsxrb_rt [Xlsxrb::Elements::RichText]
        # @return [RichText]
        #: (untyped xlsxrb_rt) -> RichText
        def self.from_xlsxrb(xlsxrb_rt)
          rt = new
          (xlsxrb_rt.runs || []).each do |x_run|
            rt << RichTextRun.from_xlsxrb(x_run)
          end
          rt
        end
      end
    end
  end
end
