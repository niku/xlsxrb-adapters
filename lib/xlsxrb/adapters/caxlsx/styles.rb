# frozen_string_literal: true

# rbs_inline: enabled

require_relative "constants"
require_relative "util"
require_relative "color"

module Xlsxrb
  module Adapters
    module Caxlsx
      # Font definition
      class Font
        include OptionsParser
        include SerializedAttributes
        include Accessors

        attr_reader :name #: String?
        attr_reader :sz #: (Integer | Float)?
        attr_reader :family #: Integer?
        attr_reader :b #: bool?
        attr_reader :i #: bool?
        attr_reader :u #: Symbol?
        attr_reader :strike #: bool?
        attr_reader :outline #: bool?
        attr_reader :shadow #: bool?
        attr_reader :condense #: bool?
        attr_reader :extend #: bool?
        attr_reader :color #: Color?
        attr_reader :charset #: Integer?
        attr_reader :scheme #: Symbol?
        attr_reader :vertAlign #: Symbol?
        alias vert_align vertAlign

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @name = nil
          @sz = nil
          @family = nil
          @b = nil
          @i = nil
          @u = nil
          @strike = nil
          @outline = nil
          @shadow = nil
          @condense = nil
          @extend = nil
          @color = nil
          @charset = nil
          @scheme = nil
          @vertAlign = nil
          parse_options options
        end

        #: (untyped v) -> void
        def name=(v)
          Caxlsx.validate_string(v)
          @name = v
        end

        #: (untyped v) -> void
        def sz=(v)
          Caxlsx.validate_unsigned_int(v)
          @sz = v
        end

        #: (untyped v) -> void
        def family=(v)
          Caxlsx.validate_unsigned_int(v)
          @family = v
        end

        #: (untyped v) -> void
        def b=(v)
          Caxlsx.validate_boolean(v)
          @b = v
        end

        #: (untyped v) -> void
        def i=(v)
          Caxlsx.validate_boolean(v)
          @i = v
        end

        #: (untyped v) -> void
        def u=(v)
          v = :single if [true, 1, :true, "true"].include?(v) # rubocop:disable Lint/BooleanSymbol
          v = :none if [false, 0, :false, "false"].include?(v) # rubocop:disable Lint/BooleanSymbol
          Caxlsx.validate_cell_u(v)
          @u = v
        end

        #: (untyped v) -> void
        def strike=(v)
          Caxlsx.validate_boolean(v)
          @strike = v
        end

        #: (untyped v) -> void
        def outline=(v)
          Caxlsx.validate_boolean(v)
          @outline = v
        end

        #: (untyped v) -> void
        def shadow=(v)
          Caxlsx.validate_boolean(v)
          @shadow = v
        end

        #: (untyped v) -> void
        def condense=(v)
          Caxlsx.validate_boolean(v)
          @condense = v
        end

        #: (untyped v) -> void
        def extend=(v)
          Caxlsx.validate_boolean(v)
          @extend = v
        end

        #: (untyped v) -> void
        def color=(v)
          DataTypeValidator.validate "Font.color", Color, v
          @color = v
        end

        #: (untyped v) -> void
        def charset=(v)
          Caxlsx.validate_unsigned_int(v)
          @charset = v
        end

        #: (untyped v) -> void
        def scheme=(v)
          RestrictionValidator.validate :font_scheme, %i[none major minor], v
          @scheme = v
        end

        #: (untyped v) -> void
        def vertAlign=(v)
          RestrictionValidator.validate :vertAlign, %i[superscript subscript baseline], v
          @vertAlign = v
        end
        alias vert_align= vertAlign=

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<font>"
          str << "<b/>" if @b
          str << "<i/>" if @i
          str << "<strike/>" if @strike
          str << "<outline/>" if @outline
          str << "<shadow/>" if @shadow
          str << "<condense/>" if @condense
          str << "<extend/>" if @extend
          str << %(<u val="#{@u}"/>) if @u
          str << %(<vertAlign val="#{@vertAlign}"/>) if @vertAlign
          str << %(<sz val="#{@sz}"/>) if @sz
          str << @color.to_xml_string if @color
          str << %(<name val="#{Caxlsx.coder.encode(@name)}"/>) if @name
          str << %(<family val="#{@family}"/>) if @family
          str << %(<charset val="#{@charset}"/>) if @charset
          str << %(<scheme val="#{@scheme}"/>) if @scheme
          str << "</font>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          {
            name: @name,
            size: @sz,
            bold: @b,
            italic: @i,
            underline: @u,
            vertical_align: @vertAlign,
            strike: @strike,
            color: @color&.rgb,
            family: @family,
            charset: @charset,
            scheme: @scheme
          }.compact
        end
      end

      # PatternFill definition
      class PatternFill
        include OptionsParser

        attr_reader :patternType #: Symbol
        attr_reader :fgColor #: Color?
        attr_reader :bgColor #: Color?

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @patternType = :none
          parse_options options
        end

        #: (untyped v) -> void
        def patternType=(v)
          Caxlsx.validate_pattern_type(v)
          @patternType = v
        end

        #: (untyped v) -> void
        def fgColor=(v)
          DataTypeValidator.validate "PatternFill.fgColor", Color, v
          @fgColor = v
        end

        #: (untyped v) -> void
        def bgColor=(v)
          DataTypeValidator.validate "PatternFill.bgColor", Color, v
          @bgColor = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << %(<patternFill patternType="#{@patternType}">)
          str << @fgColor.to_xml_string(+"", "fgColor") if @fgColor
          str << @bgColor.to_xml_string(+"", "bgColor") if @bgColor
          str << "</patternFill>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          res = { pattern_type: @patternType.to_s }
          res[:foreground_color] = @fgColor.rgb if @fgColor&.rgb
          res[:background_color] = @bgColor.rgb if @bgColor&.rgb
          res
        end
      end

      # GradientStop definition
      class GradientStop
        attr_reader :position #: Float
        attr_reader :color #: Color

        # @param color [Color]
        # @param position [Float]
        #: (Color color, Float position) -> void
        def initialize(color, position)
          self.color = color
          self.position = position
        end

        #: (Color v) -> Color
        def color=(v)
          DataTypeValidator.validate "GradientStop.color", Color, v
          @color = v
        end

        #: (Float v) -> Float
        def position=(v)
          DataTypeValidator.validate "GradientStop.position", Float, v
          RangeValidator.validate "GradientStop.position", 0.0, 1.0, v
          @position = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << '<stop position="' << position.to_s << '">'
          color.to_xml_string(str)
          str << "</stop>"
        end
      end

      # GradientFill definition
      class GradientFill
        include OptionsParser
        include SerializedAttributes

        serializable_attributes :type, :degree, :left, :right, :top, :bottom

        attr_reader :type #: Symbol
        attr_reader :degree #: Float?
        attr_reader :left #: Float?
        attr_reader :right #: Float?
        attr_reader :top #: Float?
        attr_reader :bottom #: Float?
        attr_reader :stop #: SimpleTypedList

        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @type = :linear
          @degree = nil
          @left = nil
          @right = nil
          @top = nil
          @bottom = nil
          parse_options({ type: :linear }.merge(options))
          @stop = SimpleTypedList.new(GradientStop)
        end

        #: (untyped v) -> Symbol
        def type=(v)
          Caxlsx.validate_gradient_type(v)
          @type = v
        end

        #: (untyped v) -> Float
        def degree=(v)
          DataTypeValidator.validate "GradientFill.degree", Float, v, ->(arg) { arg >= 0.0 }
          @degree = v
        end

        #: (untyped v) -> Float
        def left=(v)
          validate_format_percentage "GradientFill.left", v
          @left = v
        end

        #: (untyped v) -> Float
        def right=(v)
          validate_format_percentage "GradientFill.right", v
          @right = v
        end

        #: (untyped v) -> Float
        def top=(v)
          validate_format_percentage "GradientFill.top", v
          @top = v
        end

        #: (untyped v) -> Float
        def bottom=(v)
          validate_format_percentage "GradientFill.bottom", v
          @bottom = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<gradientFill "
          serialized_attributes(str)
          str << ">"
          @stop.each { |s| s.to_xml_string(str) }
          str << "</gradientFill>"
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          { pattern_type: "solid" }
        end

        private

        #: (String name, untyped value) -> void
        def validate_format_percentage(name, value)
          DataTypeValidator.validate name, Float, value, ->(arg) { arg.between?(0.0, 1.0) }
        end
      end

      # Fill container
      class Fill
        attr_reader :fill_type #: PatternFill | GradientFill

        # @param fill_type [PatternFill, GradientFill]
        #: (PatternFill | GradientFill fill_type) -> void
        def initialize(fill_type)
          DataTypeValidator.validate "Fill.fill_type", [PatternFill, GradientFill], fill_type
          @fill_type = fill_type
        end

        #: (PatternFill | GradientFill v) -> (PatternFill | GradientFill)
        def fill_type=(v)
          DataTypeValidator.validate "Fill.fill_type", [PatternFill, GradientFill], v
          @fill_type = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<fill>"
          @fill_type.to_xml_string(str)
          str << "</fill>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          @fill_type.to_xlsxrb_hash
        end
      end

      # Border property for an edge
      class BorderPr
        include OptionsParser

        attr_reader :name #: Symbol?
        attr_reader :style #: Symbol?
        attr_reader :color #: Color?

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @name = nil
          @style = nil
          @color = nil
          parse_options options
        end

        #: (untyped v) -> void
        def name=(v)
          RestrictionValidator.validate "BorderPr.name", %i[start end left right top bottom diagonal vertical horizontal], v
          @name = v
        end

        #: (untyped v) -> void
        def style=(v)
          RestrictionValidator.validate "BorderPr.style", %i[none thin medium dashed dotted thick double hair mediumDashed dashDot mediumDashDot dashDotDot mediumDashDotDot slantDashDot], v
          @style = v
        end

        #: (untyped v) -> void
        def color=(v)
          DataTypeValidator.validate "BorderPr.color", Color, v
          @color = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          tag = @name.to_s
          if @style.nil?
            str << "<#{tag}/>"
          else
            str << %(<#{tag} style="#{@style}">)
            str << @color.to_xml_string if @color
            str << "</#{tag}>"
          end
          str
        end
      end

      # Border definition
      class Border
        include OptionsParser

        EDGES = %i[left right top bottom].freeze
        EDGE_ORDER = %i[start end left right top bottom diagonal vertical horizontal].freeze

        attr_reader :prs #: SimpleTypedList
        attr_reader :diagonal_up #: bool?
        attr_reader :diagonal_down #: bool?
        attr_reader :outline #: bool?
        alias diagonalUp diagonal_up
        alias diagonalDown diagonal_down

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @prs = SimpleTypedList.new(BorderPr)
          @diagonal_up = nil
          @diagonal_down = nil
          @outline = nil
          parse_options options
        end

        #: (untyped v) -> bool
        def diagonal_up=(v)
          Caxlsx.validate_boolean(v)
          @diagonal_up = v
        end
        alias diagonalUp= diagonal_up=

        #: (untyped v) -> bool
        def diagonal_down=(v)
          Caxlsx.validate_boolean(v)
          @diagonal_down = v
        end
        alias diagonalDown= diagonal_down=

        #: (untyped v) -> bool
        def outline=(v)
          Caxlsx.validate_boolean(v)
          @outline = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          attrs = +""
          attrs << %( diagonalUp="#{Caxlsx.booleanize(@diagonal_up)}") unless @diagonal_up.nil?
          attrs << %( diagonalDown="#{Caxlsx.booleanize(@diagonal_down)}") unless @diagonal_down.nil?
          attrs << %( outline="#{Caxlsx.booleanize(@outline)}") unless @outline.nil?
          str << "<border#{attrs}>"
          EDGE_ORDER.each do |edge|
            @prs.select { |pr| pr.name == edge }.each { |pr| pr.to_xml_string(str) }
          end
          str << "</border>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          res = {}
          @prs.each do |pr|
            next unless pr.style

            res[pr.name] = {
              style: pr.style.to_s,
              color: pr.color&.rgb
            }.compact
          end
          res[:diagonal_up] = true if @diagonal_up
          res[:diagonal_down] = true if @diagonal_down
          res
        end
      end

      # Number format definition
      class NumFmt
        include OptionsParser
        include Accessors

        unsigned_int_attr_accessor :numFmtId
        string_attr_accessor :formatCode

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @numFmtId = 0
          @formatCode = ""
          parse_options options
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << %(<numFmt numFmtId="#{@numFmtId}" formatCode="#{Caxlsx.coder.encode(@formatCode)}"/>)
        end
      end

      # Cell alignment definition
      class CellAlignment
        include OptionsParser
        include Accessors

        attr_reader :horizontal #: Symbol?
        attr_reader :vertical #: Symbol?

        unsigned_int_attr_accessor :text_rotation, :indent, :reading_order
        int_attr_accessor :relative_indent
        boolean_attr_accessor :wrap_text, :justify_last_line, :shrink_to_fit

        # @rbs!
        #   attr_accessor wrap_text: bool?
        #   attr_accessor justify_last_line: bool?
        #   attr_accessor shrink_to_fit: bool?
        #   attr_accessor text_rotation: Integer?
        #   attr_accessor indent: Integer?
        #   attr_accessor reading_order: Integer?
        #   attr_accessor relative_indent: Integer?

        alias wrapText wrap_text
        alias wrapText= wrap_text=
        alias shrinkToFit shrink_to_fit
        alias shrinkToFit= shrink_to_fit=
        alias textRotation text_rotation
        alias textRotation= text_rotation=
        alias relativeIndent relative_indent
        alias relativeIndent= relative_indent=
        alias justifyLastLine justify_last_line
        alias justifyLastLine= justify_last_line=
        alias readingOrder reading_order
        alias readingOrder= reading_order=

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @horizontal = nil
          @vertical = nil
          @text_rotation = nil
          @wrap_text = nil
          @indent = nil
          @relative_indent = nil
          @justify_last_line = nil
          @shrink_to_fit = nil
          @reading_order = nil
          parse_options options
        end

        #: (untyped v) -> void
        def horizontal=(v)
          Caxlsx.validate_horizontal_alignment(v)
          @horizontal = v
        end

        #: (untyped v) -> void
        def vertical=(v)
          Caxlsx.validate_vertical_alignment(v)
          @vertical = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          attrs = +""
          attrs << %( horizontal="#{@horizontal}") if @horizontal
          attrs << %( vertical="#{@vertical}") if @vertical
          attrs << %( textRotation="#{@text_rotation}") if @text_rotation
          attrs << %( wrapText="#{Caxlsx.booleanize(@wrap_text)}") unless @wrap_text.nil?
          attrs << %( indent="#{@indent}") if @indent
          attrs << %( relativeIndent="#{@relative_indent}") if @relative_indent
          attrs << %( justifyLastLine="#{Caxlsx.booleanize(@justify_last_line)}") unless @justify_last_line.nil?
          attrs << %( shrinkToFit="#{Caxlsx.booleanize(@shrink_to_fit)}") unless @shrink_to_fit.nil?
          attrs << %( readingOrder="#{@reading_order}") if @reading_order
          str << "<alignment#{attrs}/>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          {
            horizontal: @horizontal,
            vertical: @vertical,
            text_rotation: @text_rotation,
            wrap_text: @wrap_text,
            indent: @indent,
            shrink_to_fit: @shrink_to_fit
          }.compact
        end
      end

      # Cell protection definition
      class CellProtection
        include OptionsParser
        include Accessors

        boolean_attr_accessor :hidden, :locked

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @hidden = nil
          @locked = nil
          parse_options options
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          attrs = +""
          attrs << %( hidden="#{Caxlsx.booleanize(@hidden)}") unless @hidden.nil?
          attrs << %( locked="#{Caxlsx.booleanize(@locked)}") unless @locked.nil?
          str << "<protection#{attrs}/>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          {
            hidden: @hidden,
            locked: @locked
          }.compact
        end
      end

      # Formatting record (Xf)
      class Xf
        include OptionsParser
        include Accessors

        unsigned_int_attr_accessor :numFmtId, :fontId, :fillId, :borderId, :xfId
        boolean_attr_accessor :quotePrefix, :pivotButton, :applyNumberFormat,
                              :applyFont, :applyFill, :applyBorder, :applyAlignment,
                              :applyProtection
        attr_reader :alignment #: CellAlignment?
        attr_reader :protection #: CellProtection?

        # @rbs!
        #   attr_accessor numFmtId: Integer?
        #   attr_accessor fontId: Integer?
        #   attr_accessor fillId: Integer?
        #   attr_accessor borderId: Integer?
        #   attr_accessor xfId: Integer?
        #   attr_accessor quotePrefix: bool?
        #   attr_accessor pivotButton: bool?
        #   attr_accessor applyNumberFormat: bool?
        #   attr_accessor applyFont: bool?
        #   attr_accessor applyFill: bool?
        #   attr_accessor applyBorder: bool?
        #   attr_accessor applyAlignment: bool?
        #   attr_accessor applyProtection: bool?

        alias quote_prefix quotePrefix
        alias quote_prefix= quotePrefix=

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @numFmtId = nil
          @fontId = nil
          @fillId = nil
          @borderId = nil
          @xfId = nil
          @quotePrefix = nil
          @pivotButton = nil
          @applyNumberFormat = nil
          @applyFont = nil
          @applyFill = nil
          @applyBorder = nil
          @applyAlignment = nil
          @applyProtection = nil
          @alignment = nil
          @protection = nil
          parse_options options
        end

        #: (CellAlignment v) -> CellAlignment
        def alignment=(v)
          DataTypeValidator.validate "Xf.alignment", CellAlignment, v
          @alignment = v
        end

        #: (CellProtection v) -> CellProtection
        def protection=(v)
          DataTypeValidator.validate "Xf.protection", CellProtection, v
          @protection = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          attrs = +""
          attrs << %( numFmtId="#{@numFmtId}") unless @numFmtId.nil?
          attrs << %( fontId="#{@fontId}") unless @fontId.nil?
          attrs << %( fillId="#{@fillId}") unless @fillId.nil?
          attrs << %( borderId="#{@borderId}") unless @borderId.nil?
          attrs << %( xfId="#{@xfId}") unless @xfId.nil?
          attrs << %( quotePrefix="#{Caxlsx.booleanize(@quotePrefix)}") unless @quotePrefix.nil?
          attrs << %( pivotButton="#{Caxlsx.booleanize(@pivotButton)}") unless @pivotButton.nil?
          if !@applyNumberFormat.nil? || @numFmtId&.positive?
            attrs << %( applyNumberFormat="#{@applyNumberFormat.nil? ? 1 : Caxlsx.booleanize(@applyNumberFormat)}")
          end
          attrs << %( applyFont="#{@applyFont.nil? ? 1 : Caxlsx.booleanize(@applyFont)}") if !@applyFont.nil? || @fontId&.positive?
          attrs << %( applyFill="#{@applyFill.nil? ? 1 : Caxlsx.booleanize(@applyFill)}") if !@applyFill.nil? || @fillId&.positive?
          if !@applyBorder.nil? || @borderId&.positive?
            attrs << %( applyBorder="#{@applyBorder.nil? ? 1 : Caxlsx.booleanize(@applyBorder)}")
          end
          attrs << %( applyAlignment="#{@applyAlignment.nil? ? 1 : Caxlsx.booleanize(@applyAlignment)}") if !@applyAlignment.nil? || @alignment
          if !@applyProtection.nil? || @protection
            attrs << %( applyProtection="#{@applyProtection.nil? ? 1 : Caxlsx.booleanize(@applyProtection)}")
          end
          if @alignment || @protection
            str << "<xf#{attrs}>"
            @alignment&.to_xml_string(str)
            @protection&.to_xml_string(str)
            str << "</xf>"
          else
            str << "<xf#{attrs}/>"
          end
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          res = {
            number_format_id: @numFmtId || 0,
            font_id: @fontId || 0,
            fill_id: @fillId || 0,
            border_id: @borderId || 0,
            cell_style_format_id: @xfId || 0
          }
          res[:alignment] = @alignment.to_xlsxrb_hash if @alignment
          res[:protection] = @protection.to_xlsxrb_hash if @protection
          res[:quote_prefix] = true if @quotePrefix
          res
        end
      end

      # Named cell style definition
      class CellStyle
        include OptionsParser
        include Accessors

        string_attr_accessor :name
        unsigned_int_attr_accessor :xfId, :builtinId, :iLevel
        boolean_attr_accessor :hidden, :customBuiltin

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @name = nil
          @xfId = nil
          @builtinId = nil
          @iLevel = nil
          @hidden = nil
          @customBuiltin = nil
          parse_options options
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          attrs = +""
          attrs << %( name="#{Caxlsx.coder.encode(@name)}") unless @name.nil?
          attrs << %( xfId="#{@xfId}") unless @xfId.nil?
          attrs << %( builtinId="#{@builtinId}") unless @builtinId.nil?
          attrs << %( iLevel="#{@iLevel}") unless @iLevel.nil?
          attrs << %( hidden="#{Caxlsx.booleanize(@hidden)}") unless @hidden.nil?
          attrs << %( customBuiltin="#{Caxlsx.booleanize(@customBuiltin)}") unless @customBuiltin.nil?
          str << "<cellStyle#{attrs}/>"
          str
        end
      end

      # Differential formatting record (dxf)
      class Dxf
        include OptionsParser

        attr_reader :font #: Font?
        attr_reader :fill #: Fill?
        attr_reader :border #: Border?
        attr_reader :numFmt #: NumFmt?
        attr_reader :alignment #: CellAlignment?
        attr_reader :protection #: CellProtection?

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @font = nil
          @fill = nil
          @border = nil
          @numFmt = nil
          @alignment = nil
          @protection = nil
          parse_options options
        end

        #: (CellAlignment v) -> CellAlignment
        def alignment=(v)
          DataTypeValidator.validate "Dxf.alignment", CellAlignment, v
          @alignment = v
        end

        #: (CellProtection v) -> CellProtection
        def protection=(v)
          DataTypeValidator.validate "Dxf.protection", CellProtection, v
          @protection = v
        end

        #: (NumFmt v) -> NumFmt
        def numFmt=(v)
          DataTypeValidator.validate "Dxf.numFmt", NumFmt, v
          @numFmt = v
        end

        #: (Font v) -> Font
        def font=(v)
          DataTypeValidator.validate "Dxf.font", Font, v
          @font = v
        end

        #: (Fill v) -> Fill
        def fill=(v)
          DataTypeValidator.validate "Dxf.fill", Fill, v
          @fill = v
        end

        #: (Border v) -> Border
        def border=(v)
          DataTypeValidator.validate "Dxf.border", Border, v
          @border = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<dxf>"
          @font&.to_xml_string(str)
          @numFmt&.to_xml_string(str)
          @fill&.to_xml_string(str)
          @alignment&.to_xml_string(str)
          @border&.to_xml_string(str)
          @protection&.to_xml_string(str)
          str << "</dxf>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          res = {}
          res[:font] = @font.to_xlsxrb_hash if @font
          res[:fill] = @fill.to_xlsxrb_hash if @fill
          res[:border] = @border.to_xlsxrb_hash if @border
          res[:number_format] = { number_format_id: @numFmt.numFmtId, format_code: @numFmt.formatCode } if @numFmt
          res
        end
      end

      # Table style element
      class TableStyleElement
        include OptionsParser
        include SerializedAttributes
        include Accessors

        serializable_attributes :type, :size, :dxfId

        attr_reader :type #: Symbol?

        unsigned_int_attr_accessor :size, :dxfId

        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @type = nil
          @size = nil
          @dxfId = nil
          parse_options options
        end

        #: (untyped v) -> Symbol
        def type=(v)
          Caxlsx.validate_table_element_type(v)
          @type = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          serialized_tag("tableStyleElement", str)
        end
      end

      # Table style
      # @rbs inherits SimpleTypedList
      class TableStyle < SimpleTypedList
        include OptionsParser
        include SerializedAttributes
        include Accessors

        serializable_attributes :name, :pivot, :table

        string_attr_accessor :name
        boolean_attr_accessor :pivot, :table

        #: (String name, ?Hash[Symbol, untyped] options) -> void
        def initialize(name, options = {})
          self.name = name
          @pivot = nil
          @table = nil
          parse_options options
          super(TableStyleElement)
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<tableStyle "
          serialized_attributes(str, { count: size })
          str << ">"
          each { |el| el.to_xml_string(str) }
          str << "</tableStyle>"
        end
      end

      # Table styles container
      class TableStyles < SimpleTypedList
        include OptionsParser
        include Accessors

        string_attr_accessor :defaultTableStyle, :defaultPivotStyle

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          super(TableStyle)
          @defaultTableStyle = "TableStyleMedium9"
          @defaultPivotStyle = "PivotStyleLight16"
          parse_options options
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          attrs = +""
          attrs << %( defaultTableStyle="#{@defaultTableStyle}") if @defaultTableStyle
          attrs << %( defaultPivotStyle="#{@defaultPivotStyle}") if @defaultPivotStyle
          if empty?
            str << "<tableStyles#{attrs}/>"
          else
            str << "<tableStyles count=\"#{size}\"#{attrs}>"
            each { |ts| ts.to_xml_string(str) }
            str << "</tableStyles>"
          end
          str
        end
      end

      # Theme definition
      class Theme
        # The part name of this theme
        # @return [String]
        #: () -> String
        def pn
          THEME_PN
        end

        # Serializes the default theme to XML
        # @param [String] str
        # @return [String]
        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << <<~XML.delete("\n")
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
            <a:themeElements>
            <a:clrScheme name="Office">
            <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
            <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
            <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
            <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
            <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
            <a:accent2><a:srgbClr val="C0504D"/></a:accent2>
            <a:accent3><a:srgbClr val="9BBB59"/></a:accent3>
            <a:accent4><a:srgbClr val="8064A2"/></a:accent4>
            <a:accent5><a:srgbClr val="4BACC6"/></a:accent5>
            <a:accent6><a:srgbClr val="F79646"/></a:accent6>
            <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
            <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
            </a:clrScheme>
            <a:fontScheme name="Office">
            <a:majorFont>
            <a:latin typeface="Cambria"/>
            <a:ea typeface=""/>
            <a:cs typeface=""/>
            </a:majorFont>
            <a:minorFont>
            <a:latin typeface="Calibri"/>
            <a:ea typeface=""/>
            <a:cs typeface=""/>
            </a:minorFont>
            </a:fontScheme>
            <a:fmtScheme name="Office">
            <a:fillStyleLst>
            <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
            <a:gradFill rotWithShape="1">
            <a:gsLst>
            <a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="50000"/><a:satMod val="300000"/></a:schemeClr></a:gs>
            <a:gs pos="35000"><a:schemeClr val="phClr"><a:tint val="37000"/><a:satMod val="300000"/></a:schemeClr></a:gs>
            <a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="15000"/><a:satMod val="350000"/></a:schemeClr></a:gs>
            </a:gsLst>
            <a:lin ang="16200000" scaled="1"/>
            </a:gradFill>
            <a:gradFill rotWithShape="1">
            <a:gsLst>
            <a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="100000"/><a:shade val="100000"/><a:satMod val="130000"/></a:schemeClr></a:gs>
            <a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="50000"/><a:shade val="100000"/><a:satMod val="350000"/></a:schemeClr></a:gs>
            </a:gsLst>
            <a:lin ang="16200000" scaled="false"/>
            </a:gradFill>
            </a:fillStyleLst>
            <a:lnStyleLst>
            <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">
            <a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/><a:satMod val="105000"/></a:schemeClr></a:solidFill>
            <a:prstDash val="solid"/>
            </a:ln>
            <a:ln w="25400" cap="flat" cmpd="sng" algn="ctr">
            <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
            <a:prstDash val="solid"/>
            </a:ln>
            <a:ln w="38100" cap="flat" cmpd="sng" algn="ctr">
            <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
            <a:prstDash val="solid"/>
            </a:ln>
            </a:lnStyleLst>
            <a:effectStyleLst>
            <a:effectStyle>
            <a:effectLst>
            <a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="false">
            <a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr>
            </a:outerShdw>
            </a:effectLst>
            </a:effectStyle>
            <a:effectStyle>
            <a:effectLst>
            <a:outerShdw blurRad="40000" dist="23000" dir="5400000" rotWithShape="false">
            <a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr>
            </a:outerShdw>
            </a:effectLst>
            </a:effectStyle>
            <a:effectStyle>
            <a:effectLst>
            <a:outerShdw blurRad="40000" dist="23000" dir="5400000" rotWithShape="false">
            <a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr>
            </a:outerShdw>
            </a:effectLst>
            <a:scene3d>
            <a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>
            <a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig>
            </a:scene3d>
            <a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d>
            </a:effectStyle>
            </a:effectStyleLst>
            <a:bgFillStyleLst>
            <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
            <a:gradFill rotWithShape="1">
            <a:gsLst>
            <a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="40000"/><a:satMod val="350000"/></a:schemeClr></a:gs>
            <a:gs pos="40000"><a:schemeClr val="phClr"><a:tint val="45000"/><a:shade val="99000"/><a:satMod val="350000"/></a:schemeClr></a:gs>
            <a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="20000"/><a:satMod val="255000"/></a:schemeClr></a:gs>
            </a:gsLst>
            <a:path path="circle"><a:fillToRect l="50000" t="-80000" r="50000" b="180000"/></a:path>
            </a:gradFill>
            <a:gradFill rotWithShape="1">
            <a:gsLst>
            <a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="80000"/><a:satMod val="300000"/></a:schemeClr></a:gs>
            <a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="30000"/><a:satMod val="200000"/></a:schemeClr></a:gs>
            </a:gsLst>
            <a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>
            </a:gradFill>
            </a:bgFillStyleLst>
            </a:fmtScheme>
            </a:themeElements>
            <a:objectDefaults>
            <a:spDef>
            <a:spPr/>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:style>
            <a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>
            <a:fillRef idx="3"><a:schemeClr val="accent1"/></a:fillRef>
            <a:effectRef idx="2"><a:schemeClr val="accent1"/></a:effectRef>
            <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
            </a:style>
            </a:spDef>
            <a:lnDef>
            <a:spPr/>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:style>
            <a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>
            <a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>
            <a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef>
            <a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>
            </a:style>
            </a:lnDef>
            </a:objectDefaults>
            <a:extraClrSchemeLst/>
            </a:theme>
          XML
        end
      end

      # Styles manager
      class Styles
        attr_reader :numFmts #: SimpleTypedList
        attr_reader :fonts #: SimpleTypedList
        attr_reader :fills #: SimpleTypedList
        attr_reader :borders #: SimpleTypedList
        attr_reader :cellStyleXfs #: SimpleTypedList
        attr_reader :cellStyles #: SimpleTypedList
        attr_reader :cellXfs #: SimpleTypedList
        attr_reader :dxfs #: SimpleTypedList
        attr_reader :tableStyles #: TableStyles

        # @return [Hash]
        #: () -> Hash[Integer, Hash[Symbol, untyped]]
        def style_index
          @style_index ||= {}
        end

        def initialize
          load_default_styles
        end

        # Adds a new style definition and returns its index
        # @param options [Hash]
        # @return [Integer, Dxf]
        #: (?Hash[Symbol, untyped] options) -> (Integer | Dxf)
        def add_style(options = {})
          options = options.dup
          options[:type] ||= :xf
          raise ArgumentError, "Type must be one of [:xf, :dxf]" unless %i[xf dxf].include?(options[:type])

          if options[:border].is_a?(Hash)
            options[:border] = options[:border].dup
            if options[:border][:edges] == :all
              options[:border][:edges] = Border::EDGES
            elsif options[:border][:edges]
              options[:border][:edges] = options[:border][:edges].map(&:to_sym)
            end
          end

          if options[:type] == :xf
            font_defaults = { name: @fonts.first.name, sz: @fonts.first.sz, family: @fonts.first.family }
            raw_style = { type: :xf }.merge(font_defaults, options)
            raw_style.delete(:num_fmt) if raw_style[:format_code]

            xf_idx = style_index.key(raw_style)
            return xf_idx if xf_idx
          end

          fill = parse_fill_options(options)
          font = parse_font_options(options)
          num_fmt = parse_num_fmt_options(options)
          border = parse_border_options(options)
          alignment = parse_alignment_options(options)
          protection = parse_protection_options(options)

          if options[:type] == :dxf
            dxf_opts = { fill: fill, font: font, numFmt: num_fmt, border: border, alignment: alignment, protection: protection }.compact
            dxf = Dxf.new(dxf_opts)
            dxfs << dxf
          else
            xf_opts = {
              fillId: fill || 0,
              fontId: font || 0,
              numFmtId: num_fmt || 0,
              borderId: border || 0,
              xfId: 0,
              alignment: alignment,
              protection: protection,
              applyFill: !fill.nil?,
              applyFont: !font.nil?,
              applyNumberFormat: !num_fmt.nil?,
              applyBorder: !border.nil?,
              applyAlignment: !alignment.nil?,
              applyProtection: !protection.nil?
            }.compact
            xf = Xf.new(xf_opts)
            idx = (cellXfs << xf)
            style_index[idx] = raw_style
            idx
          end
        end

        # Returns quotePrefix enabled style index for base_style_index
        # @param base_style_index [Integer]
        # @return [Integer]
        #: (Integer base_style_index) -> Integer
        def quote_prefix_style_for(base_style_index)
          @quote_prefix_cache ||= {}
          @quote_prefix_cache[base_style_index] ||= begin
            old_xf = cellXfs[base_style_index] || cellXfs.first
            new_xf = Xf.new({
              fillId: old_xf.fillId,
              fontId: old_xf.fontId,
              numFmtId: old_xf.numFmtId,
              borderId: old_xf.borderId,
              alignment: old_xf.alignment,
              protection: old_xf.protection,
              applyFill: old_xf.applyFill,
              applyFont: old_xf.applyFont,
              applyNumberFormat: old_xf.applyNumberFormat,
              applyBorder: old_xf.applyBorder,
              applyAlignment: old_xf.applyAlignment,
              applyProtection: old_xf.applyProtection,
              quotePrefix: true
            }.compact)
            cellXfs << new_xf
          end
        end

        # Option parsing helpers

        #: (?Hash[Symbol, untyped] options) -> CellProtection?
        def parse_protection_options(options = {})
          return unless options.keys.intersect?(%i[hidden locked])

          CellProtection.new(options)
        end

        #: (?Hash[Symbol, untyped] options) -> CellAlignment?
        def parse_alignment_options(options = {})
          return unless options[:alignment]

          CellAlignment.new(options[:alignment])
        end

        #: (?Hash[Symbol, untyped] options) -> (Font | Integer | nil)
        def parse_font_options(options = {})
          return unless options.keys.intersect?(%i[fg_color sz b i u strike outline shadow charset family font_name])

          base = Caxlsx.instance_values_for(fonts.first).compact.transform_keys(&:to_sym)
          opts = base.merge(options).compact
          opts[:color] = Color.new(rgb: options[:fg_color]) if options[:fg_color]
          opts[:name] = options[:font_name] if options[:font_name]
          font = Font.new(opts)
          options[:type] == :dxf ? font : (fonts << font)
        end

        #: (?Hash[Symbol, untyped] options) -> (Fill | Integer | nil)
        def parse_fill_options(options = {})
          return unless options[:bg_color] || options[:pattern_type] || options[:pattern_bg_color] || options[:pattern_fg_color]

          pattern_type = options[:pattern_type] || :solid
          dxf = options[:type] == :dxf

          pattern_options = { patternType: pattern_type }
          warn "Both `bg_color` and `pattern_bg_color` got defined. To get a solid background without defining it in `patter_type`, use only `bg_color`, otherwise use only `pattern_bg_color` to avoid confusion." if options[:pattern_bg_color] && options[:bg_color]

          bg_color = options[:pattern_bg_color] || options[:bg_color]
          fg_color = options[:pattern_fg_color]

          if bg_color
            pattern_options[:bgColor] = Color.new(rgb: bg_color)
          elsif pattern_type == :solid && fg_color
            pattern_options[:bgColor] = Color.new(rgb: fg_color)
          end

          if fg_color
            pattern_options[:fgColor] = Color.new(rgb: fg_color)
          elsif pattern_type == :solid && bg_color
            pattern_options[:fgColor] = Color.new(rgb: bg_color)
          end

          pattern = PatternFill.new(pattern_options)
          fill = Fill.new(pattern)
          dxf ? fill : (fills << fill)
        end

        #: (?Hash[Symbol, untyped] options) -> (Border | Integer | nil)
        def parse_border_options(options = {})
          return nil if options[:border].nil? && Border::EDGES.all? { |x| options[:"border_#{x}"].nil? }

          if options[:border].is_a?(Integer)
            raise ArgumentError, format(ERR_INVALID_BORDER_ID, options[:border]) if options[:border] >= borders.size

            return options[:type] == :dxf ? borders[options[:border]].clone : options[:border]
          end

          validate_border_hash = lambda do |val|
            raise ArgumentError, format(ERR_INVALID_BORDER_OPTIONS, options[:border]) unless val.key?(:style) && val.key?(:color)
          end

          borders_array = []
          if options[:border].nil?
            base_border_opts = {}
          elsif options[:border].is_a?(Array)
            borders_array += options[:border]
            base_border_opts = {}
            options[:border].each do |b_opts|
              base_border_opts = base_border_opts.merge(b_opts) if b_opts[:edges].nil?
            end
          else
            borders_array << options[:border]
            base_border_opts = options[:border]
            validate_border_hash.call(base_border_opts)
          end

          Border::EDGES.each do |edge|
            val = options[:"border_#{edge}"]
            borders_array << val.merge(edges: [edge]) if val
          end

          border = Border.new(base_border_opts)
          Border::EDGES.each do |edge|
            edge_b_opts = base_border_opts
            skip_edge = true
            borders_array.each do |b_opts|
              if b_opts[:edges]&.include?(edge)
                edge_b_opts = edge_b_opts.merge(b_opts)
                skip_edge = false
              end
            end
            if options[:"border_#{edge}"]
              edge_b_opts = edge_b_opts.merge(options[:"border_#{edge}"])
              skip_edge = false
            end
            next if skip_edge && base_border_opts[:edges]
            next if edge_b_opts.empty?

            validate_border_hash.call(edge_b_opts) if base_border_opts.empty?
            border.prs << BorderPr.new(
              name: edge,
              style: edge_b_opts[:style],
              color: Color.new(rgb: edge_b_opts[:color])
            )
          end

          options[:type] == :dxf ? border : (borders << border)
        end

        #: (?Hash[Symbol, untyped] options) -> (NumFmt | Integer | nil)
        def parse_num_fmt_options(options = {})
          return unless options.keys.intersect?(%i[format_code num_fmt])

          if options[:format_code] || options[:type] == :dxf
            options[:num_fmt] ||= (@numFmts.map(&:numFmtId).max || 163) + 1 if options[:type] != :dxf
            num_fmt = NumFmt.new(numFmtId: options[:num_fmt] || 0, formatCode: options[:format_code].to_s)
            if options[:type] == :dxf
              num_fmt
            else
              numFmts << num_fmt
              num_fmt.numFmtId
            end
          else
            options[:num_fmt]
          end
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << %(<styleSheet xmlns="#{XML_NS}">)
          @numFmts.to_xml_string(str) unless @numFmts.empty?
          @fonts.to_xml_string(str)
          @fills.to_xml_string(str)
          @borders.to_xml_string(str)
          @cellStyleXfs.to_xml_string(str)
          @cellXfs.to_xml_string(str)
          @cellStyles.to_xml_string(str)
          @dxfs.to_xml_string(str) unless @dxfs.empty?
          @tableStyles.to_xml_string(str)
          str << "</styleSheet>"
          str
        end

        # Converts to xlsxrb styles hash
        # @return [Hash]
        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          {
            fonts: @fonts.map(&:to_xlsxrb_hash),
            fills: @fills.map(&:to_xlsxrb_hash),
            borders: @borders.map(&:to_xlsxrb_hash),
            number_formats: @numFmts.map { |nf| { number_format_id: nf.numFmtId, format_code: nf.formatCode } },
            cell_formats: @cellXfs.map(&:to_xlsxrb_hash),
            differential_formats: @dxfs.map(&:to_xlsxrb_hash)
          }
        end

        private

        def load_default_styles
          @numFmts = SimpleTypedList.new(NumFmt, "numFmts")
          @numFmts << NumFmt.new(numFmtId: NUM_FMT_YYYYMMDD, formatCode: "yyyy/mm/dd")
          @numFmts << NumFmt.new(numFmtId: NUM_FMT_YYYYMMDDHHMMSS, formatCode: "yyyy/mm/dd hh:mm:ss")
          @numFmts.lock

          @fonts = SimpleTypedList.new(Font, "fonts")
          @fonts << Font.new(name: "Arial", sz: 11, family: 1)
          @fonts.lock

          @fills = SimpleTypedList.new(Fill, "fills")
          @fills << Fill.new(PatternFill.new(patternType: :none))
          @fills << Fill.new(PatternFill.new(patternType: :gray125))
          @fills.lock

          @borders = SimpleTypedList.new(Border, "borders")
          @borders << Border.new
          black_border = Border.new
          %i[left right top bottom].each do |edge|
            black_border.prs << BorderPr.new(name: edge, style: :thin, color: Color.new(rgb: "FF000000"))
          end
          @borders << black_border
          @borders.lock

          @cellStyleXfs = SimpleTypedList.new(Xf, "cellStyleXfs")
          @cellStyleXfs << Xf.new(borderId: 0, numFmtId: 0, fontId: 0, fillId: 0)
          @cellStyleXfs.lock

          @cellStyles = SimpleTypedList.new(CellStyle, "cellStyles")
          @cellStyles << CellStyle.new(name: "Normal", builtinId: 0, xfId: 0)
          @cellStyles.lock

          @cellXfs = SimpleTypedList.new(Xf, "cellXfs")
          @cellXfs << Xf.new(borderId: 0, xfId: 0, numFmtId: 0, fontId: 0, fillId: 0)
          @cellXfs << Xf.new(borderId: 1, xfId: 0, numFmtId: 0, fontId: 0, fillId: 0)
          @cellXfs << Xf.new(borderId: 0, xfId: 0, numFmtId: 14, fontId: 0, fillId: 0, applyNumberFormat: 1)
          @cellXfs.lock

          @dxfs = SimpleTypedList.new(Dxf, "dxfs")
          @dxfs.lock

          @tableStyles = TableStyles.new(defaultTableStyle: "TableStyleMedium9", defaultPivotStyle: "PivotStyleLight16")
          @tableStyles.lock
        end
      end
    end
  end
end
