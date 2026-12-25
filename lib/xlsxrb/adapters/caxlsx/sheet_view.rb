# frozen_string_literal: true

# rbs_inline: enabled

require_relative "util"

module Xlsxrb
  module Adapters
    module Caxlsx
      # Selection definition
      class Selection
        include OptionsParser
        include SerializedAttributes

        attr_reader :pane #: String?
        attr_reader :active_cell #: String?
        attr_reader :active_cell_id #: Integer?
        attr_reader :sqref #: String?

        serializable_attributes :pane, :active_cell, :active_cell_id, :sqref

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @active_cell = @active_cell_id = @pane = @sqref = nil
          parse_options options
        end

        #: (untyped v) -> void
        def active_cell=(v)
          cell = v.instance_of?(Cell) ? v.r_abs : v
          Caxlsx.validate_string(cell)
          @active_cell = cell
        end

        #: (untyped v) -> void
        def active_cell_id=(v)
          Caxlsx.validate_unsigned_int(v)
          @active_cell_id = v
        end

        #: (untyped v) -> void
        def pane=(v)
          Caxlsx.validate_pane_type(v)
          @pane = Caxlsx.camel(v, false)
        end

        #: (untyped v) -> void
        def sqref=(v)
          Caxlsx.validate_string(v)
          @sqref = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          serialized_tag("selection", str)
        end
      end

      # Pane definition (split/freeze)
      class Pane
        include OptionsParser
        include SerializedAttributes

        attr_reader :x_split #: Integer?
        attr_reader :y_split #: Integer?
        attr_reader :top_left_cell #: String?
        attr_reader :active_pane #: String?
        attr_reader :state #: String?

        serializable_attributes :x_split, :y_split, :top_left_cell, :active_pane, :state

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @active_pane = @state = @top_left_cell = nil
          @x_split = @y_split = 0
          parse_options options
        end

        #: (untyped v) -> void
        def active_pane=(v)
          Caxlsx.validate_pane_type(v)
          @active_pane = Caxlsx.camel(v.to_s, false)
        end

        #: (untyped v) -> void
        def state=(v)
          Caxlsx.validate_split_state_type(v)
          @state = Caxlsx.camel(v.to_s, false)
        end

        #: (untyped v) -> void
        def top_left_cell=(v)
          cell = v.instance_of?(Cell) ? v.r_abs : v
          Caxlsx.validate_string(cell)
          @top_left_cell = cell
        end

        #: (untyped v) -> void
        def x_split=(v)
          Caxlsx.validate_unsigned_int(v)
          @x_split = v
        end

        #: (untyped v) -> void
        def y_split=(v)
          Caxlsx.validate_unsigned_int(v)
          @y_split = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          finalize
          serialized_tag("pane", str)
        end

        private

        #: () -> void
        def finalize
          return unless @state == "frozen" && @top_left_cell.nil?

          row = @y_split || 0
          column = @x_split || 0
          @top_left_cell = "#{("A".."ZZ").to_a[column]}#{row + 1}"
        end
      end

      # Sheet view settings
      class SheetView
        include OptionsParser
        include Accessors
        include SerializedAttributes

        CHILD_ELEMENTS = %i[pane selections].freeze

        boolean_attr_accessor :default_grid_color, :right_to_left, :show_formulas, :show_grid_lines,
                              :show_row_col_headers, :show_ruler, :show_white_space, :show_zeros,
                              :tab_selected, :window_protection, :show_outline_symbols

        attr_reader :selections #: Hash[Symbol, Selection]
        attr_reader :zoom_scale #: Integer?
        attr_reader :zoom_scale_normal #: Integer?
        attr_reader :view #: Symbol?
        attr_reader :top_left_cell #: String?
        attr_reader :color_id #: Integer?
        attr_reader :workbook_view_id #: Integer?
        attr_reader :zoom_scale_page_layout_view #: Integer?
        attr_reader :zoom_scale_sheet_layout_view #: Integer?

        serializable_attributes :default_grid_color, :right_to_left, :show_formulas, :show_grid_lines,
                                :show_row_col_headers, :show_ruler, :show_white_space, :show_zeros,
                                :tab_selected, :window_protection, :show_outline_symbols,
                                :zoom_scale_sheet_layout_view, :zoom_scale_page_layout_view,
                                :zoom_scale_normal, :workbook_view_id, :view, :top_left_cell,
                                :color_id, :zoom_scale

        # @param options [Hash]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @color_id = @top_left_cell = @pane = @view = nil
          @right_to_left = @show_formulas = @show_white_space = @tab_selected = @window_protection = false
          @default_grid_color = @show_grid_lines = @show_row_col_headers = @show_ruler = @show_zeros = @show_outline_symbols = true
          @zoom_scale = 100
          @zoom_scale_normal = @zoom_scale_page_layout_view = @zoom_scale_sheet_layout_view = @workbook_view_id = 0
          @selections = {}
          parse_options options
        end

        # Accesses or defines the pane
        # @yieldparam pane [Pane]
        # @return [Pane]
        #: () ?{ (Pane) -> void } -> Pane
        def pane
          @pane ||= Pane.new
          yield @pane if block_given?
          @pane
        end

        #: (Symbol pane_name, ?Hash[Symbol, untyped] options) -> Selection
        def add_selection(pane_name, options = {})
          @selections[pane_name] = Selection.new(options.merge(pane: pane_name))
        end

        #: (untyped v) -> void
        def color_id=(v)
          Caxlsx.validate_unsigned_int(v)
          @color_id = v
        end

        #: (untyped v) -> void
        def top_left_cell=(v)
          cell = v.instance_of?(Cell) ? v.r_abs : v
          Caxlsx.validate_string(cell)
          @top_left_cell = cell
        end

        #: (untyped v) -> void
        def view=(v)
          Caxlsx.validate_sheet_view_type(v)
          @view = v
        end

        #: (untyped v) -> void
        def workbook_view_id=(v)
          Caxlsx.validate_unsigned_int(v)
          @workbook_view_id = v
        end

        #: (untyped v) -> void
        def zoom_scale=(v)
          Caxlsx.validate_scale_0_10_400(v)
          @zoom_scale = v
        end

        #: (untyped v) -> void
        def zoom_scale_normal=(v)
          Caxlsx.validate_scale_0_10_400(v)
          @zoom_scale_normal = v
        end

        #: (untyped v) -> void
        def zoom_scale_page_layout_view=(v)
          Caxlsx.validate_scale_0_10_400(v)
          @zoom_scale_page_layout_view = v
        end

        #: (untyped v) -> void
        def zoom_scale_sheet_layout_view=(v)
          Caxlsx.validate_scale_0_10_400(v)
          @zoom_scale_sheet_layout_view = v
        end

        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<sheetViews><sheetView "
          serialized_attributes(str)
          str << ">"
          @pane&.to_xml_string(str)
          @selections.each_value { |s| s.to_xml_string(str) }
          str << "</sheetView></sheetViews>"
          str
        end

        #: () -> Hash[Symbol, untyped]
        def to_xlsxrb_hash
          res = {}
          res[:show_grid_lines] = @show_grid_lines unless @show_grid_lines.nil?
          res[:show_row_column_headers] = @show_row_col_headers unless @show_row_col_headers.nil?
          res[:zoom_scale] = @zoom_scale if @zoom_scale
          res[:right_to_left] = @right_to_left unless @right_to_left.nil?
          res[:tab_selected] = @tab_selected unless @tab_selected.nil?
          res
        end

        #: () -> Hash[Symbol, untyped]?
        def to_freeze_pane_hash
          return nil unless @pane && %w[frozen frozenSplit].include?(@pane.state.to_s)

          {
            col: @pane.x_split || 0,
            row: @pane.y_split || 0,
            state: :frozen
          }
        end

        #: () -> Hash[Symbol, untyped]?
        def to_split_pane_hash
          return nil unless @pane && @pane.state.to_s == "split"

          {
            x_split: @pane.x_split || 0,
            y_split: @pane.y_split || 0,
            top_left_cell: @pane.top_left_cell,
            state: :split
          }
        end
      end
    end
  end
end
