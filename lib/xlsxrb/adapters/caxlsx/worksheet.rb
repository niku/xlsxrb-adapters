# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    module Caxlsx
      # BorderCreator helper for drawing borders on cell ranges.
      class BorderCreator
        # @param worksheet [Worksheet]
        # @param cells [Array[Cell]]
        # @param edges [Symbol, Array[Symbol], nil]
        # @param style [Symbol, nil]
        # @param color [String, nil]
        #: (worksheet: Worksheet, cells: Array[Cell], ?edges: Symbol | Array[Symbol] | nil, ?style: Symbol | nil, ?color: String | nil) -> void
        def initialize(worksheet:, cells:, edges: nil, style: nil, color: nil)
          @worksheet = worksheet
          @cells = cells
          @style = style || :thin
          @color = color || "000000"

          @edges = if edges.nil? || edges == :all
                     Border::EDGES
                   elsif !edges.is_a?(Array)
                     raise ArgumentError, "Invalid edges provided, #{edges}"
                   else
                     edges.map { |x| x&.to_sym }.uniq
                   end

          return if (@edges - Border::EDGES).empty?

          raise ArgumentError, "Invalid edges provided, #{edges}"
        end

        # @return [void]
        #: () -> void
        def draw
          if @cells.size == 1
            @worksheet.add_style(
              first_cell,
              { border: { style: @style, color: @color, edges: @edges } }
            )
          else
            @edges.each do |edge|
              @worksheet.add_style(
                border_cells[edge],
                { border: { style: @style, color: @color, edges: [edge] } }
              )
            end
          end
        end

        private

        # @return [Hash{Symbol => String}]
        #: () -> Hash[Symbol, String]
        def border_cells
          {
            top: "#{first_cell}:#{last_col}#{first_row}",
            right: "#{last_col}#{first_row}:#{last_cell}",
            bottom: "#{first_col}#{last_row}:#{last_cell}",
            left: "#{first_cell}:#{first_col}#{last_row}"
          }
        end

        # @return [String]
        #: () -> String
        def first_cell
          @first_cell ||= @cells.first&.r || "A1"
        end

        # @return [String]
        #: () -> String
        def last_cell
          @last_cell ||= @cells.last&.r || "A1"
        end

        # @return [String]
        #: () -> String
        def first_row
          @first_row ||= first_cell[/\d+/] || "1"
        end

        # @return [String]
        #: () -> String
        def first_col
          @first_col ||= first_cell[/\D+/] || "A"
        end

        # @return [String]
        #: () -> String
        def last_row
          @last_row ||= last_cell[/\d+/] || "1"
        end

        # @return [String]
        #: () -> String
        def last_col
          @last_col ||= last_cell[/\D+/] || "A"
        end
      end

      # Dimension node for worksheet.
      class Dimension
        class << self
          # @return [String]
          #: () -> String
          def default_first
            @default_first ||= "A1"
          end

          # @return [String]
          #: () -> String
          def default_last
            @default_last ||= "AA200"
          end
        end

        # @return [Worksheet]
        attr_reader :worksheet

        # @param worksheet [Worksheet]
        #: (Worksheet worksheet) -> void
        def initialize(worksheet)
          raise ArgumentError, "you must provide a worksheet" unless worksheet.is_a?(Worksheet)

          @worksheet = worksheet
        end

        # @return [String]
        #: () -> String
        def sqref
          "#{first_cell_reference}:#{last_cell_reference}"
        end
        alias to_s sqref

        # @param str [String]
        # @return [String, nil]
        #: (?String str) -> String?
        def to_xml_string(str = +"")
          return if worksheet.rows.empty?

          str << '<dimension ref="' << sqref << '"></dimension>'
        end

        # @return [String]
        #: () -> String
        def first_cell_reference
          dimension_reference(worksheet.rows.first&.first, Dimension.default_first)
        end

        # @return [String]
        #: () -> String
        def last_cell_reference
          dimension_reference(worksheet.rows.last&.last, Dimension.default_last)
        end

        private

        # @param cell [Cell, untyped]
        # @param default [String]
        # @return [String]
        #: (untyped cell, String default) -> String
        def dimension_reference(cell, default)
          return default unless cell.respond_to?(:r)

          cell.r
        end
      end

      # OutlinePr properties.
      class OutlinePr
        include OptionsParser
        include Accessors
        include SerializedAttributes

        serializable_attributes :summary_below, :summary_right, :apply_styles
        boolean_attr_accessor :summary_below, :summary_right, :apply_styles

        # @param options [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          parse_options(options)
        end

        # @param str [String]
        # @return [String]
        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<outlinePr "
          serialized_attributes(str)
          str << "/>"
        end
      end

      # Sheet formatting properties.
      class SheetFormatPr
        include SerializedAttributes
        include OptionsParser
        include Accessors

        serializable_attributes :base_col_width, :default_col_width, :default_row_height,
                                :custom_height, :zero_height, :thick_top, :thick_bottom,
                                :outline_level_row, :outline_level_col

        float_attr_accessor :default_col_width, :default_row_height
        boolean_attr_accessor :custom_height, :zero_height, :thick_top, :thick_bottom
        unsigned_int_attr_accessor :base_col_width, :outline_level_row, :outline_level_col

        # @param options [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @base_col_width = 8
          @default_row_height = 18
          parse_options(options)
        end

        # @param str [String]
        # @return [String]
        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<sheetFormatPr "
          serialized_attributes(str)
          str << "/>"
        end
      end

      # SheetCalcPr calculation properties.
      class SheetCalcPr
        include OptionsParser
        include SerializedAttributes
        include Accessors

        boolean_attr_accessor :full_calc_on_load
        serializable_attributes :full_calc_on_load

        # @param options [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) -> void
        def initialize(options = {})
          @full_calc_on_load = true
          parse_options(options)
        end

        # @param str [String]
        # @return [String]
        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<sheetCalcPr "
          serialized_attributes(str)
          str << "/>"
        end
      end

      # SheetPr sheet properties element.
      class SheetPr
        include OptionsParser
        include Accessors
        include SerializedAttributes

        serializable_attributes :sync_horizontal, :sync_vertical, :transition_evaluation,
                                :transition_entry, :published, :filter_mode,
                                :enable_format_conditions_calculation, :code_name, :sync_ref

        boolean_attr_accessor :sync_horizontal, :sync_vertical, :transition_evaluation,
                              :transition_entry, :published, :filter_mode,
                              :enable_format_conditions_calculation
        string_attr_accessor :code_name, :sync_ref

        # @return [Worksheet]
        attr_reader :worksheet

        # @return [Color, nil]
        attr_reader :tab_color

        # @param worksheet [Worksheet]
        # @param options [Hash{Symbol => untyped}]
        #: (Worksheet worksheet, ?Hash[Symbol, untyped] options) -> void
        def initialize(worksheet, options = {})
          raise ArgumentError, "you must provide a worksheet" unless worksheet.is_a?(Worksheet)

          @worksheet = worksheet
          @outline_pr = nil
          @page_setup_pr = nil
          @tab_color = nil
          parse_options(options)
        end

        # @return [PageSetUpPr]
        #: () -> PageSetUpPr
        def page_setup_pr
          @page_setup_pr ||= PageSetUpPr.new
        end

        # @return [OutlinePr]
        #: () -> OutlinePr
        def outline_pr
          @outline_pr ||= OutlinePr.new
        end

        # @param v [String]
        # @return [void]
        #: (String v) -> void
        def tab_color=(v)
          @tab_color = Color.new(rgb: v)
        end

        # @param str [String]
        # @return [String]
        #: (?String str) -> String
        def to_xml_string(str = +"")
          update_properties
          str << "<sheetPr "
          serialized_attributes(str)
          str << ">"
          tab_color&.to_xml_string(str, "tabColor")
          outline_pr.to_xml_string(str) if @outline_pr
          page_setup_pr.to_xml_string(str)
          str << "</sheetPr>"
        end

        private

        # @return [void]
        #: () -> void
        def update_properties
          page_setup_pr.fit_to_page = worksheet.fit_to_page?
          return if worksheet.auto_filter.columns.empty?

          self.filter_mode = true
          self.enable_format_conditions_calculation = true
        end
      end

      # MergedCells collection.
      class MergedCells < SimpleTypedList
        # @param worksheet [Worksheet]
        #: (Worksheet worksheet) -> void
        def initialize(worksheet)
          raise ArgumentError, "you must provide a worksheet" unless worksheet.is_a?(Worksheet)

          super(String)
        end

        # @param cells [String, Array[Cell]]
        # @return [void]
        #: (String | Array[Cell] cells) -> void
        def add(cells)
          if cells.is_a?(String)
            self << cells
          elsif cells.is_a?(Array)
            self << Caxlsx.cell_range(cells, false)
          end
        end

        # @param str [String]
        # @return [String, nil]
        #: (?String str) -> String?
        def to_xml_string(str = +"")
          return if empty?

          str << "<mergeCells count='#{size}'>"
          each { |merged_cell| str << "<mergeCell ref='#{merged_cell}'></mergeCell>" }
          str << "</mergeCells>"
        end
      end

      # WorksheetDrawing connector.
      class WorksheetDrawing
        # @return [Worksheet]
        attr_reader :worksheet

        # @return [Drawing, nil]
        attr_reader :drawing

        # @param worksheet [Worksheet]
        #: (Worksheet worksheet) -> void
        def initialize(worksheet)
          raise ArgumentError, "you must provide a worksheet" unless worksheet.is_a?(Worksheet)

          @worksheet = worksheet
          @drawing = nil
        end

        # @param chart_type [Class]
        # @param options [Hash{Symbol => untyped}]
        # @return [Chart]
        #: (Class chart_type, Hash[Symbol, untyped] options) -> Chart
        def add_chart(chart_type, options)
          @drawing ||= Drawing.new(worksheet)
          drawing = @drawing
          raise "Drawing missing" unless drawing

          drawing.add_chart(chart_type, options)
        end

        # @param options [Hash{Symbol => untyped}]
        # @return [Pic]
        #: (Hash[Symbol, untyped] options) -> Pic
        def add_image(options)
          @drawing ||= Drawing.new(worksheet)
          drawing = @drawing
          raise "Drawing missing" unless drawing

          drawing.add_image(options)
        end

        # @return [Boolean]
        #: () -> bool
        def has_drawing?
          @drawing.is_a?(Drawing)
        end

        # @return [Relationship, nil]
        #: () -> Relationship?
        def relationship
          return unless has_drawing?

          drawing = @drawing
          return unless drawing

          Relationship.new(self, DRAWING_R, "../#{drawing.pn}")
        end

        # @param str [String]
        # @return [String, nil]
        #: (?String str) -> String?
        def to_xml_string(str = +"")
          return unless has_drawing?

          rel = relationship
          return unless rel

          str << "<drawing r:id='#{rel.Id}'/>"
        end
      end

      # SheetData serializer.
      class SheetData
        # @return [Worksheet]
        attr_reader :worksheet

        # @param worksheet [Worksheet]
        #: (Worksheet worksheet) -> void
        def initialize(worksheet)
          raise ArgumentError, "you must provide a worksheet" unless worksheet.is_a?(Worksheet)

          @worksheet = worksheet
        end

        # @param str [String]
        # @return [String]
        #: (?String str) -> String
        def to_xml_string(str = +"")
          str << "<sheetData>"
          worksheet.rows.each_with_index do |row, idx|
            row.to_xml_string(idx, str)
          end
          str << "</sheetData>"
        end
      end

      # The Worksheet class represents a worksheet in the workbook.
      class Worksheet
        include OptionsParser
        include SerializedAttributes

        serializable_attributes :sheet_id, :state

        # @return [Workbook]
        attr_reader :workbook

        # @return [Integer]
        attr_reader :sheet_id

        # @return [Boolean]
        attr_reader :escape_formulas

        # @return [Boolean]
        attr_reader :secure_formulas

        # @return [Boolean, nil]
        attr_accessor :preserve_spaces

        # @param wb [Workbook]
        # @param options [Hash{Symbol => untyped}]
        #: (Workbook wb, ?Hash[Symbol, untyped] options) ?{ (Worksheet) -> void } -> void
        def initialize(wb, options = {})
          self.workbook = wb
          @sheet_protection = nil
          @rows = SimpleTypedList.new(Row)
          @page_margins = nil
          @page_setup = nil
          @print_options = nil
          @header_footer = nil
          @row_breaks = RowBreaks.new
          @col_breaks = ColBreaks.new
          @auto_filter = nil
          @column_info = nil
          @sheet_format_pr = nil
          @sheet_view = nil
          @sheet_calc_pr = nil
          @sheet_pr = nil
          @dimension = nil
          @worksheet_drawing = nil
          @worksheet_comments = nil
          @tables = nil
          @pivot_tables = nil
          @hyperlinks = nil
          @protected_ranges = nil
          @conditional_formattings = nil
          @data_validations = nil
          @merged_cells = nil

          initialize_page_options(options)
          parse_options(options)
          @escape_formulas = wb.escape_formulas unless defined?(@escape_formulas)
          @secure_formulas = wb.secure_formulas unless defined?(@secure_formulas)
          @workbook.worksheets << self
          @sheet_id = index + 1
          yield self if block_given?
        end

        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (Hash[Symbol, untyped] options) -> void
        def initialize_page_options(options)
          @page_margins = PageMargins.new(options[:page_margins]) if options[:page_margins]
          @page_setup = PageSetup.new(options[:page_setup]) if options[:page_setup]
          @print_options = PrintOptions.new(options[:print_options]) if options[:print_options]
          @header_footer = HeaderFooter.new(options[:header_footer]) if options[:header_footer]
        end

        # @return [String]
        #: () -> String
        def name
          @name ||= "Sheet#{index + 1}"
        end

        # @param name [String]
        # @return [void]
        #: (String name) -> void
        def name=(name)
          validate_sheet_name(name)
          @name = Caxlsx.coder.encode(name)
        end

        # @param value [Boolean]
        # @return [Boolean]
        #: (bool value) -> bool
        def escape_formulas=(value)
          Caxlsx.validate_boolean(value)
          @escape_formulas = value
        end

        # @param value [Boolean]
        # @return [Boolean]
        #: (bool value) -> bool
        def secure_formulas=(value)
          Caxlsx.validate_boolean(value)
          @secure_formulas = value
        end

        # @param sheet_state [Symbol]
        # @return [void]
        #: (Symbol sheet_state) -> void
        def state=(sheet_state)
          RestrictionValidator.validate(:worksheet_state, %i[visible hidden very_hidden], sheet_state)
          @state = sheet_state
        end

        # @return [Symbol]
        #: () -> Symbol
        def state
          @state ||= :visible
        end

        # @return [SheetCalcPr]
        #: () -> SheetCalcPr
        def sheet_calc_pr
          @sheet_calc_pr ||= SheetCalcPr.new
        end

        # @return [SheetProtection]
        #: () ?{ (SheetProtection) -> void } -> SheetProtection
        def sheet_protection
          @sheet_protection ||= SheetProtection.new
          yield @sheet_protection if block_given?
          @sheet_protection
        end

        # @return [SheetView]
        #: () ?{ (SheetView) -> void } -> SheetView
        def sheet_view
          @sheet_view ||= SheetView.new
          yield @sheet_view if block_given?
          @sheet_view
        end

        # @return [SheetFormatPr]
        #: () -> SheetFormatPr
        def sheet_format_pr
          @sheet_format_pr ||= SheetFormatPr.new
        end

        # @return [Tables]
        #: () -> Tables
        def tables
          @tables ||= Tables.new(self)
        end

        # @return [PivotTables]
        #: () -> PivotTables
        def pivot_tables
          @pivot_tables ||= PivotTables.new(self)
        end

        # @return [ColBreaks]
        #: () -> ColBreaks
        def col_breaks
          @col_breaks ||= ColBreaks.new
        end

        # @return [RowBreaks]
        #: () -> RowBreaks
        def row_breaks
          @row_breaks ||= RowBreaks.new
        end

        # @return [WorksheetHyperlinks]
        #: () -> WorksheetHyperlinks
        def hyperlinks
          @hyperlinks ||= WorksheetHyperlinks.new(self)
        end

        # @return [Comments, nil]
        #: () -> Comments?
        def comments
          worksheet_comments.comments if worksheet_comments.has_comments?
        end

        # @return [SimpleTypedList]
        #: () -> SimpleTypedList
        def rows
          @rows ||= SimpleTypedList.new(Row)
        end

        # @yieldparam row_idx [Integer]
        # @yieldparam col_idx [Integer]
        # @return [Array[Array[Cell]]]
        #: () ?{ (Integer, Integer) -> void } -> Array[Array[Cell]]
        def cols(&)
          @rows.transpose(&)
        end

        # @return [AutoFilter]
        #: () -> AutoFilter
        def auto_filter
          @auto_filter ||= AutoFilter.new(self)
        end

        # @param v [String]
        # @return [String]
        #: (String v) -> String
        def auto_filter=(v)
          DataTypeValidator.validate("#{self.class}.auto_filter", String, v)
          auto_filter.range = v
        end

        # @return [Boolean]
        #: () -> bool
        def fit_to_page?
          return false unless @page_setup

          page_setup.fit_to_page?
        end

        # @return [Cols]
        #: () -> Cols
        def column_info
          @column_info ||= Cols.new(self)
        end

        # @return [PageMargins]
        #: () ?{ (PageMargins) -> void } -> PageMargins
        def page_margins
          @page_margins ||= PageMargins.new
          yield @page_margins if block_given?
          @page_margins
        end

        # @return [PageSetup]
        #: () ?{ (PageSetup) -> void } -> PageSetup
        def page_setup
          @page_setup ||= PageSetup.new
          yield @page_setup if block_given?
          @page_setup
        end

        # @return [PrintOptions]
        #: () ?{ (PrintOptions) -> void } -> PrintOptions
        def print_options
          @print_options ||= PrintOptions.new
          yield @print_options if block_given?
          @print_options
        end

        # @return [HeaderFooter]
        #: () ?{ (HeaderFooter) -> void } -> HeaderFooter
        def header_footer
          @header_footer ||= HeaderFooter.new
          yield @header_footer if block_given?
          @header_footer
        end

        # @return [Array[Cell]]
        #: () -> Array[Cell]
        def cells
          rows.flatten
        end

        # @param cells [String, Array[Cell]]
        # @return [void]
        #: (String | Array[Cell] cells) -> void
        def merge_cells(cells)
          merged_cells.add(cells)
        end

        # @param cells [String, Array[Cell]]
        # @return [ProtectedRange]
        #: (String | Array[Cell] cells) -> ProtectedRange
        def protect_range(cells)
          protected_ranges.add_range(cells)
        end

        # @return [Dimension]
        #: () -> Dimension
        def dimension
          @dimension ||= Dimension.new(self)
        end

        # Returns 1-based index of the first row containing cells, or nil.
        # @return [Integer, nil]
        #: () -> Integer?
        def first_row
          return nil if rows.empty?

          idx = rows.index { |r| r && !r.cells.empty? }
          idx ? idx + 1 : nil
        end

        # Returns 1-based index of the last row containing cells, or nil.
        # @return [Integer, nil]
        #: () -> Integer?
        def last_row
          return nil if rows.empty?

          idx = rows.rindex { |r| r && !r.cells.empty? }
          idx ? idx + 1 : nil
        end

        # Returns 1-based index of the first column containing cells, or nil.
        # @return [Integer, nil]
        #: () -> Integer?
        def first_column
          min_c = nil
          rows.each do |r|
            next unless r

            r.cells.each_with_index do |c, c_idx|
              next unless c

              min_c = c_idx if min_c.nil? || c_idx < min_c
            end
          end
          min_c ? min_c + 1 : nil
        end
        alias first_col first_column

        # Returns 1-based index of the last column containing cells, or nil.
        # @return [Integer, nil]
        #: () -> Integer?
        def last_column
          max_c = nil
          rows.each do |r|
            next unless r

            r.cells.each_with_index do |c, c_idx|
              next unless c

              max_c = c_idx if max_c.nil? || c_idx > max_c
            end
          end
          max_c ? max_c + 1 : nil
        end
        alias last_col last_column

        # Returns whether workbook uses 1904 date system.
        # @return [Boolean]
        #: () -> bool
        def date1904?
          @workbook&.date1904 ? true : false
        end

        # Iterates over row values directly as Arrays without constructing cell objects.
        #
        # @yield [values]
        # @yieldparam values [Array<Object>]
        # @return [Enumerator, void]
        #: () { (Array[untyped]) -> void } -> void
        #: () -> Enumerator[Array[untyped], void]
        def each_row_values(&block)
          return enum_for(:each_row_values) unless block

          rows.each do |r|
            block.call(r ? r.cells.map(&:value) : [])
          end
        end

        # @return [SheetPr]
        #: () -> SheetPr
        def sheet_pr
          @sheet_pr ||= SheetPr.new(self)
        end

        # @return [String]
        #: () -> String
        def pn
          format(WORKSHEET_PN, index + 1)
        end

        # @return [String]
        #: () -> String
        def rels_pn
          format(WORKSHEET_RELS_PN, index + 1)
        end

        # @return [String]
        #: () -> String
        def rId
          @workbook.relationships.for(self).Id
        end

        # @return [Integer]
        #: () -> Integer
        def index
          @workbook.worksheets.index(self) || 0
        end

        # @return [Drawing, nil]
        #: () -> Drawing?
        def drawing
          worksheet_drawing.drawing
        end

        # @param values [Array[untyped]]
        # @param options [Hash{Symbol => untyped}]
        # @return [Row]
        #: (?Array[untyped] values, ?Hash[Symbol, untyped] options) ?{ (Row) -> void } -> Row
        def add_row(values = [], options = {})
          row = Row.new(self, values, options)
          update_column_info(row, options.delete(:widths))
          yield row if block_given?
          row
        end
        alias << add_row

        # @param cells [String]
        # @param rules [Array[untyped], Hash{Symbol => untyped}]
        # @return [ConditionalFormattings]
        #: (String cells, Array[untyped] | Hash[Symbol, untyped] rules) -> ConditionalFormattings
        def add_conditional_formatting(cells, rules)
          cf = ConditionalFormatting.new(sqref: cells)
          cf.add_rules(rules)
          conditional_formattings << cf
          conditional_formattings
        end

        # @param cells [String]
        # @param data_validation [Hash{Symbol => untyped}]
        # @return [void]
        #: (String cells, Hash[Symbol, untyped] data_validation) -> void
        def add_data_validation(cells, data_validation)
          dv = DataValidation.new(data_validation)
          dv.sqref = cells
          data_validations << dv
        end

        # @param options [Hash{Symbol => untyped}]
        # @return [WorksheetHyperlink]
        #: (?Hash[Symbol, untyped] options) -> WorksheetHyperlink
        def add_hyperlink(options = {})
          hyperlinks.add(options)
        end

        # @param chart_type [Class]
        # @param options [Hash{Symbol => untyped}]
        # @return [Chart]
        #: (Class chart_type, ?Hash[Symbol, untyped] options) ?{ (Chart) -> void } -> Chart
        def add_chart(chart_type, options = {})
          chart = worksheet_drawing.add_chart(chart_type, options)
          yield chart if block_given?
          chart
        end

        # @param ref [String]
        # @param options [Hash{Symbol => untyped}]
        # @return [Table]
        #: (String ref, ?Hash[Symbol, untyped] options) ?{ (Table) -> void } -> Table
        def add_table(ref, options = {})
          tables << Table.new(ref, self, options)
          yield tables.last if block_given?
          tables.last
        end

        # @param ref [String]
        # @param range [String]
        # @param options [Hash{Symbol => untyped}]
        # @return [PivotTable]
        #: (String ref, String range, ?Hash[Symbol, untyped] options) ?{ (PivotTable) -> void } -> PivotTable
        def add_pivot_table(ref, range, options = {})
          pivot_tables << PivotTable.new(ref, range, self, options)
          yield pivot_tables.last if block_given?
          pivot_tables.last
        end

        # @param options [Hash{Symbol => untyped}]
        # @return [Comment]
        #: (?Hash[Symbol, untyped] options) -> Comment
        def add_comment(options = {})
          worksheet_comments.add_comment(options)
        end

        # @param options [Hash{Symbol => untyped}]
        # @return [Pic]
        #: (?Hash[Symbol, untyped] options) ?{ (Pic) -> void } -> Pic
        def add_image(options = {})
          image = worksheet_drawing.add_image(options)
          yield image if block_given?
          image
        end

        # @param cell [String, Cell]
        # @return [void]
        #: (String | Cell cell) -> void
        def add_page_break(cell)
          DataTypeValidator.validate(:worksheet_page_break, [String, Cell], cell)
          col_idx, row_idx = if cell.is_a?(String)
                               Caxlsx.name_to_indices(cell)
                             else
                               cell.pos
                             end
          col_breaks.add_break(id: col_idx) if col_idx.positive?
          row_breaks.add_break(id: row_idx)
        end

        # @param widths [Array[Numeric, nil]]
        # @return [void]
        #: (*(Numeric | nil) widths) -> void
        def column_widths(*widths)
          widths.each_with_index do |value, idx|
            next if value.nil?

            Caxlsx.validate_unsigned_numeric(value)
            find_or_create_column_info(idx).width = value
          end
        end

        # @param styles [Array[Integer, nil]]
        # @return [void]
        #: (*(Integer | nil) styles) -> void
        def column_styles(*styles)
          styles.each_with_index do |style, idx|
            next if style.nil?

            Caxlsx.validate_unsigned_int(style)
            find_or_create_column_info(idx).style = style
          end
        end

        # @param index [Integer]
        # @param style [Integer]
        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (Integer index, Integer style, ?Hash[Symbol, untyped] options) -> void
        def col_style(index, style, options = {})
          offset = options.delete(:row_offset) || 0
          cells_list = @rows[(offset..)].map { |row| row[index] }.flatten.compact
          cells_list.each { |cell| cell.style = style }
        end

        # @param index [Integer]
        # @param style [Integer]
        # @param options [Hash{Symbol => untyped}]
        # @return [void]
        #: (Integer index, Integer style, ?Hash[Symbol, untyped] options) -> void
        def row_style(index, style, options = {})
          offset = options.delete(:col_offset) || 0
          cells_list = cols[(offset..)].map { |col| col[index] }.flatten.compact
          cells_list.each { |cell| cell.style = style }
        end

        # @param cell_refs [String, Array[String]]
        # @param styles [Array[untyped]]
        # @return [void]
        #: (String | Array[String] cell_refs, *untyped styles) -> void
        def add_style(cell_refs, *styles)
          cell_refs = [cell_refs] unless cell_refs.is_a?(Array)

          cell_refs.each do |cell_ref|
            item = self[cell_ref]
            cells_list = item.is_a?(Array) ? item : [item]
            cells_list.each do |cell|
              styles.each do |style|
                cell.add_style(style)
              end
            end
          end
        end

        # @param cell_refs [String, Array[String]]
        # @param options [Hash{Symbol => untyped}, Array[Symbol], Symbol, nil]
        # @return [void]
        #: (String | Array[String] cell_refs, ?Hash[Symbol, untyped] | Array[Symbol] | Symbol | nil options) -> void
        def add_border(cell_refs, options = nil)
          border_edges = nil
          border_style = nil
          border_color = nil

          if options.is_a?(Hash)
            border_edges = options[:edges]
            border_style = options[:style]
            border_color = options[:color]
          else
            border_edges = options
          end

          cell_refs = [cell_refs] unless cell_refs.is_a?(Array)

          cell_refs.each do |cell_ref|
            item = self[cell_ref]
            cells_list = item.is_a?(Array) ? item : [item]
            BorderCreator.new(worksheet: self, cells: cells_list, edges: border_edges, style: border_style, color: border_color).draw
          end
        end

        # @param str [String]
        # @return [String]
        #: (?String str) -> String
        def to_sheet_node_xml_string(str = +"")
          add_autofilter_defined_name_to_workbook
          str << "<sheet "
          serialized_attributes(str)
          str << 'name="' << name << '" '
          str << 'r:id="' << rId << '"></sheet>'
        end

        # @param str [String]
        # @return [String]
        #: (?String str) -> String
        def to_xml_string(str = +"")
          add_autofilter_defined_name_to_workbook
          auto_filter.apply if auto_filter.range
          str << '<?xml version="1.0" encoding="UTF-8"?>'
          str << worksheet_node
          serializable_parts.each do |item|
            item&.to_xml_string(str)
          end
          str << "</worksheet>"
        end

        # @return [Relationships]
        #: () -> Relationships
        def relationships
          r = Relationships.new
          r.concat([tables.relationships,
                    worksheet_comments.relationships,
                    hyperlinks.relationships,
                    worksheet_drawing.relationship,
                    pivot_tables.relationships].flatten.compact)
        end

        # @param cell_def [String, Integer]
        # @return [Cell, Array[Cell], Row, nil]
        #: (String | Integer cell_def) -> (Cell | Array[Cell] | Row | nil)
        def [](cell_def)
          return rows[cell_def] if cell_def.is_a?(Integer)

          parts = cell_def.split(":").map { |part| name_to_cell(part) }
          if parts.size == 1
            parts.first
          elsif parts.size > 2 || parts.any?(&:nil?)
            raise ArgumentError, format(ERR_CELL_REFERENCE_INVALID, cell_def)
          else
            first, last = parts
            range(first, last)
          end
        end

        # @param name [String]
        # @return [Cell, nil]
        #: (String name) -> Cell?
        def name_to_cell(name)
          col_idx, row_idx = *Caxlsx.name_to_indices(name)
          r = rows[row_idx]
          r ? r[col_idx] : nil
        end

        # @return [Styles]
        #: () -> Styles
        def styles
          workbook.styles
        end

        # @param start_index [Integer]
        # @param end_index [Integer]
        # @param level [Integer]
        # @param collapsed [Boolean]
        # @return [void]
        #: (Integer start_index, Integer end_index, ?Integer level, ?bool collapsed) -> void
        def outline_level_rows(start_index, end_index, level = 1, collapsed = true)
          outline(rows, start_index..end_index, level, collapsed)
        end

        # @param start_index [Integer]
        # @param end_index [Integer]
        # @param level [Integer]
        # @param collapsed [Boolean]
        # @return [void]
        #: (Integer start_index, Integer end_index, ?Integer level, ?bool collapsed) -> void
        def outline_level_columns(start_index, end_index, level = 1, collapsed = true)
          outline(column_info, start_index..end_index, level, collapsed)
        end

        # @return [ProtectedRanges]
        #: () -> ProtectedRanges
        def protected_ranges
          @protected_ranges ||= ProtectedRanges.new(self)
        end

        # @return [ConditionalFormattings]
        #: () -> ConditionalFormattings
        def conditional_formattings
          @conditional_formattings ||= ConditionalFormattings.new(self)
        end

        # @return [DataValidations]
        #: () -> DataValidations
        def data_validations
          @data_validations ||= DataValidations.new(self)
        end

        # @return [MergedCells]
        #: () -> MergedCells
        def merged_cells
          @merged_cells ||= MergedCells.new(self)
        end

        # @return [String]
        #: () -> String
        def worksheet_node
          "<worksheet xmlns=\"#{XML_NS}\" xmlns:r=\"#{XML_NS_R}\" xml:space=\"#{xml_space}\">"
        end

        # @return [SheetData]
        #: () -> SheetData
        def sheet_data
          @sheet_data ||= SheetData.new(self)
        end

        # @return [WorksheetDrawing]
        #: () -> WorksheetDrawing
        def worksheet_drawing
          @worksheet_drawing ||= WorksheetDrawing.new(self)
        end

        # @return [WorksheetComments]
        #: () -> WorksheetComments
        def worksheet_comments
          @worksheet_comments ||= WorksheetComments.new(self)
        end

        # @param index [Integer]
        # @return [Col]
        #: (Integer index) -> Col
        def find_or_create_column_info(index)
          column_info[index] ||= Col.new(index + 1, index + 1)
        end

        # Converts worksheet to an immutable Xlsxrb::Elements::Worksheet.
        #
        # @return [Xlsxrb::Elements::Worksheet]
        #: () -> Xlsxrb::Elements::Worksheet
        def to_xlsxrb
          sorted_rows = rows.compact.each_with_index.map do |row, r_idx|
            row.to_xlsxrb(r_idx)
          end

          merged_cells_data = merged_cells.to_a if @merged_cells && !@merged_cells.empty?
          auto_filter_data = auto_filter.range if @auto_filter&.range

          page_margins_data = if @page_margins
                                {
                                  left: @page_margins.left,
                                  right: @page_margins.right,
                                  top: @page_margins.top,
                                  bottom: @page_margins.bottom,
                                  header: @page_margins.header,
                                  footer: @page_margins.footer
                                }.compact
                              end

          page_setup_data = if @page_setup
                              {
                                orientation: @page_setup.orientation,
                                paper_size: @page_setup.paper_size,
                                scale: @page_setup.scale,
                                fit_to_width: @page_setup.fit_to_width,
                                fit_to_height: @page_setup.fit_to_height
                              }.compact
                            end

          print_options_data = if @print_options
                                 {
                                   grid_lines: @print_options.grid_lines,
                                   headings: @print_options.headings,
                                   horizontal_centered: @print_options.horizontal_centered,
                                   vertical_centered: @print_options.vertical_centered
                                 }.compact
                               end

          header_footer_data = if @header_footer
                                 {
                                   different_first: @header_footer.different_first,
                                   different_odd_even: @header_footer.different_odd_even,
                                   odd_header: @header_footer.odd_header,
                                   odd_footer: @header_footer.odd_footer,
                                   even_header: @header_footer.even_header,
                                   even_footer: @header_footer.even_footer,
                                   first_header: @header_footer.first_header,
                                   first_footer: @header_footer.first_footer
                                 }.compact
                               end

          sheet_protection_data = if @sheet_protection
                                    sp = @sheet_protection
                                    {
                                      sheet: sp.sheet,
                                      allow_objects: sp.objects.nil? ? nil : !sp.objects,
                                      allow_scenarios: sp.scenarios.nil? ? nil : !sp.scenarios,
                                      allow_format_cells: sp.format_cells.nil? ? nil : !sp.format_cells,
                                      allow_format_columns: sp.format_columns.nil? ? nil : !sp.format_columns,
                                      allow_format_rows: sp.format_rows.nil? ? nil : !sp.format_rows,
                                      allow_insert_columns: sp.insert_columns.nil? ? nil : !sp.insert_columns,
                                      allow_insert_rows: sp.insert_rows.nil? ? nil : !sp.insert_rows,
                                      allow_insert_hyperlinks: sp.insert_hyperlinks.nil? ? nil : !sp.insert_hyperlinks,
                                      allow_delete_columns: sp.delete_columns.nil? ? nil : !sp.delete_columns,
                                      allow_delete_rows: sp.delete_rows.nil? ? nil : !sp.delete_rows,
                                      allow_select_locked_cells: sp.select_locked_cells.nil? ? nil : !sp.select_locked_cells,
                                      allow_sort: sp.sort.nil? ? nil : !sp.sort,
                                      allow_auto_filter: sp.auto_filter.nil? ? nil : !sp.auto_filter,
                                      allow_pivot_tables: sp.pivot_tables.nil? ? nil : !sp.pivot_tables,
                                      allow_select_unlocked_cells: sp.select_unlocked_cells.nil? ? nil : !sp.select_unlocked_cells,
                                      legacy_password_hash: sp.password
                                    }.compact
                                  end

          sheet_view_data = nil
          split_pane_data = nil
          freeze_pane_data = nil
          selection_data = nil
          if @sheet_view
            sheet_view_data = {
              show_grid_lines: @sheet_view.show_grid_lines,
              show_row_column_headers: @sheet_view.show_row_col_headers,
              show_ruler: @sheet_view.show_ruler,
              show_outline_symbols: @sheet_view.show_outline_symbols,
              view: @sheet_view.view,
              tab_selected: @sheet_view.tab_selected,
              zoom_scale: @sheet_view.zoom_scale
            }.compact
            pane = @sheet_view.instance_variable_get(:@pane)
            if pane
              if %w[split frozenSplit].include?(pane.state)
                split_pane_data = {
                  x_split: pane.x_split,
                  y_split: pane.y_split,
                  top_left_cell: pane.top_left_cell,
                  active_pane: pane.active_pane,
                  state: pane.state
                }.compact
              else
                freeze_pane_data = {
                  column: pane.x_split,
                  row: pane.y_split,
                  top_left_cell: pane.top_left_cell,
                  active_pane: pane.active_pane,
                  state: pane.state
                }.compact
              end
            end
            if @sheet_view.selections && !@sheet_view.selections.empty?
              selection_data = @sheet_view.selections.each_value.map do |sel|
                {
                  pane: sel.pane,
                  active_cell: sel.active_cell,
                  active_cell_id: sel.active_cell_id,
                  sqref: sel.sqref
                }.compact
              end
            end
          end

          cf_data = if @conditional_formattings && !@conditional_formattings.empty?
                      @conditional_formattings.flat_map do |cf|
                        sqref = cf.sqref
                        cf.rules.map do |rule|
                          h = {
                            sqref: sqref,
                            type: rule.type,
                            operator: rule.operator,
                            formulas: rule.formula ? Array(rule.formula) : nil,
                            dxf_id: rule.dxfId,
                            priority: rule.priority,
                            stop_if_true: rule.stopIfTrue,
                            above_average: rule.aboveAverage,
                            percent: rule.percent,
                            bottom: rule.bottom,
                            text: rule.text,
                            time_period: rule.timePeriod,
                            rank: rule.rank,
                            std_dev: rule.stdDev,
                            equal_average: rule.equalAverage
                          }
                          if rule.instance_variable_get(:@color_scale) && rule.color_scale
                            cs = rule.color_scale
                            cs_cfvos = cs.value_objects.map { |c| { type: c.type, val: c.val } }
                            cs_colors = cs.colors.map { |c| c.rgb || "FF000000" }
                            h[:color_scale] = { cfvo: cs_cfvos, colors: cs_colors }
                          end
                          if rule.instance_variable_get(:@data_bar) && rule.data_bar
                            db = rule.data_bar
                            db_cfvos = db.value_objects.map { |c| { type: c.type, val: c.val } }
                            h[:data_bar] = {
                              min_length: db.min_length,
                              max_length: db.max_length,
                              show_value: db.show_value,
                              cfvo: db_cfvos,
                              color: db.color&.rgb || "FF5A8DD4"
                            }
                          end
                          if rule.instance_variable_get(:@icon_set) && rule.icon_set
                            is = rule.icon_set
                            is_cfvos = is.interpolationPoints.map { |pt| { type: "percent", val: pt } }
                            h[:icon_set] = {
                              icon_set: is.iconSet,
                              percent: is.percent,
                              reverse: is.reverse,
                              show_value: is.showValue,
                              cfvo: is_cfvos
                            }
                          end
                          h.compact
                        end
                      end
                    else
                      []
                    end

          dv_data = if @data_validations && !@data_validations.empty?
                      @data_validations.map do |dv|
                        {
                          sqref: dv.sqref,
                          formula1: dv.formula1,
                          formula2: dv.formula2,
                          type: dv.type,
                          operator: dv.operator,
                          allow_blank: dv.allowBlank,
                          show_input_message: dv.showInputMessage,
                          show_error_message: dv.showErrorMessage,
                          hide_drop_down: dv.showDropDown,
                          ime_mode: (dv.respond_to?(:imeMode) ? dv.imeMode : nil),
                          error_style: dv.errorStyle,
                          error_title: dv.errorTitle,
                          error: dv.error,
                          prompt_title: dv.promptTitle,
                          prompt: dv.prompt
                        }.compact
                      end
                    else
                      []
                    end

          sheet_comments = if @worksheet_comments&.has_comments?
                             @worksheet_comments.comments.map do |c|
                               { ref: c.ref, author: c.author, text: c.text }
                             end
                           else
                             []
                           end

          sheet_hyperlinks = if @hyperlinks && !@hyperlinks.empty?
                               @hyperlinks.map do |h|
                                 { ref: h.ref, location: h.location, display: h.display, tooltip: h.tooltip, target: h.target }
                               end
                             else
                               []
                             end

          images_data = if @worksheet_drawing&.has_drawing? && (drw = @worksheet_drawing.drawing)
                          drw.images.map do |img|
                            raw_data = if img.image_src && File.file?(img.image_src)
                                         File.binread(img.image_src)
                                       else
                                         +""
                                       end
                            img_ext = img.image_src ? File.extname(img.image_src).delete_prefix(".").downcase : "png"
                            img_ext = "png" if img_ext.empty?
                            fname = img.image_src ? File.basename(img.image_src) : "image.#{img_ext}"
                            mime = Xlsxrb::Elements::Image::MIME_TYPES[img_ext] || "image/png"
                            Xlsxrb::Elements::Image.new(
                              filename: fname,
                              name: img.name,
                              description: img.descr,
                              content_type: mime,
                              data: raw_data,
                              from_column: img.anchor.from.col,
                              from_row: img.anchor.from.row,
                              width_emu: img.width ? (img.width * 9525).round : nil,
                              height_emu: img.height ? (img.height * 9525).round : nil
                            )
                          end
                        end

          cols_data = if @column_info.nil? || @column_info.empty?
                        []
                      else
                        @column_info.map do |col|
                          col_style = col.style if col.style&.positive?
                          col_unmapped = {}
                          col_unmapped[:style_index] = col_style if col_style
                          col_unmapped[:min] = col.min if col.min
                          col_unmapped[:max] = col.max if col.max
                          Xlsxrb::Elements::Column.new(
                            index: [(col.min || 1) - 1, 0].max,
                            end_index: [(col.max || col.min || 1) - 1, 0].max,
                            width: col.width,
                            hidden: col.hidden || false,
                            outline_level: col.outline_level,
                            custom_width: col.custom_width || false,
                            best_fit: col.best_fit || false,
                            collapsed: col.collapsed || false,
                            style_index: col_style,
                            unmapped_data: col_unmapped
                          )
                        end
                      end

          tables_data = if @tables && !@tables.empty?
                          @tables.map do |tbl|
                            {
                              ref: tbl.ref,
                              name: tbl.name,
                              display_name: tbl.name.to_s.gsub(/\s/, "_"),
                              style: tbl.table_style_info&.name
                            }.compact
                          end
                        else
                          []
                        end

          drw = @worksheet_drawing&.drawing
          charts_data = drw ? drw.charts.map(&:to_chart_options) : []

          dim_str = rows.empty? ? nil : dimension.sqref
          sheet_props = {}
          if @sheet_pr
            sheet_props[:code_name] = @sheet_pr.code_name if @sheet_pr.code_name
            sheet_props[:tab_color] = @sheet_pr.tab_color.rgb if @sheet_pr.tab_color&.rgb
            sheet_props[:fit_to_page] = @sheet_pr.page_setup_pr.fit_to_page if @sheet_pr.page_setup_pr && !@sheet_pr.page_setup_pr.fit_to_page.nil?
          end
          sheet_props[:fit_to_page] = true if fit_to_page?
          outline_source = @sheet_pr&.instance_variable_get(:@outline_pr) || @outline_pr
          if outline_source
            sheet_props[:summary_below] = outline_source.summary_below unless outline_source.summary_below.nil?
            sheet_props[:summary_right] = outline_source.summary_right unless outline_source.summary_right.nil?
            sheet_props[:apply_styles] = outline_source.apply_styles unless outline_source.apply_styles.nil?
          end
          sheet_props[:show_outline_symbols] = @sheet_view.show_outline_symbols if @sheet_view&.show_outline_symbols

          Xlsxrb::Elements::Worksheet.new(
            name: Caxlsx.coder.decode(name),
            rows: sorted_rows,
            columns: cols_data,
            charts: charts_data,
            tables: tables_data,
            conditional_formats: cf_data,
            data_validations: dv_data,
            merged_cells: merged_cells_data,
            auto_filter: auto_filter_data,
            page_margins: page_margins_data,
            page_setup: page_setup_data,
            print_options: print_options_data,
            header_footer: header_footer_data,
            sheet_protection: sheet_protection_data,
            images: images_data,
            state: state,
            comments: sheet_comments,
            hyperlinks: sheet_hyperlinks,
            date1904: date1904?,
            dimension: dim_str,
            sheet_view: sheet_view_data,
            freeze_pane: freeze_pane_data,
            split_pane: split_pane_data,
            selection: selection_data,
            sheet_properties: sheet_props.empty? ? nil : sheet_props
          )
        end

        # Builds a Worksheet instance from an immutable Xlsxrb::Elements::Worksheet.
        #
        # @param xlsxrb_sheet [Xlsxrb::Elements::Worksheet]

        private

        # @return [Symbol, String]
        #: () -> (Symbol | String)
        def xml_space
          workbook.xml_space
        end

        # @param collection [untyped]
        # @param range [Range[Integer]]
        # @param level [Integer]
        # @param collapsed [Boolean]
        # @return [void]
        #: (untyped collection, Range[Integer] range, ?Integer level, ?bool collapsed) -> void
        def outline(collection, range, level = 1, collapsed = true)
          range.each do |idx|
            item = collection[idx]
            if item
              item.outline_level = level
              item.hidden = collapsed
            end
            sheet_view.show_outline_symbols = true
          end
        end

        # @param name [String]
        # @return [void]
        #: (String name) -> void
        def validate_sheet_name(name)
          DataTypeValidator.validate(:worksheet_name, String, name)
          raise ArgumentError, ERR_SHEET_NAME_EMPTY if name.empty?

          char_length = name.encode("utf-16")[1..].encode("utf-16").bytesize / 2
          raise ArgumentError, format(ERR_SHEET_NAME_TOO_LONG, name) if char_length > WORKSHEET_MAX_NAME_LENGTH && Caxlsx.validate_sheet_name_length

          raise ArgumentError, format(ERR_SHEET_NAME_CHARACTER_FORBIDDEN, name) if WORKSHEET_NAME_FORBIDDEN_CHARS.any? { |char| name.include?(char) }

          name_encoded = Caxlsx.coder.encode(name)
          sheet_names = @workbook.worksheets.reject { |s| s == self }.map(&:name)
          return unless sheet_names.include?(name_encoded)

          raise ArgumentError, format(ERR_DUPLICATE_SHEET_NAME, name)
        end

        # @return [Array[untyped]]
        #: () -> Array[untyped]
        def serializable_parts
          [sheet_pr, dimension, sheet_view, sheet_format_pr, column_info,
           sheet_data, sheet_calc_pr, @sheet_protection, protected_ranges,
           auto_filter, merged_cells, conditional_formattings,
           data_validations, hyperlinks, print_options, page_margins,
           page_setup, header_footer, row_breaks, col_breaks, worksheet_drawing, worksheet_comments,
           tables]
        end

        # @param first [Cell]
        # @param last [Cell]
        # @return [Array[Cell]]
        #: (Cell first, Cell last) -> Array[Cell]
        def range(first, last)
          raise ArgumentError, ERR_CELL_REFERENCE_INVALID if first.nil? || last.nil?

          cells_result = []
          first_row = first.row&.row_index || 0
          last_row = last.row&.row_index || 0
          first_col = first.index || 0
          last_col = last.index || 0

          rows[(first_row..last_row)].each do |r|
            r[(first_col..last_col)].each do |c|
              cells_result << c
            end
          end
          cells_result
        end

        # @param v [Workbook]
        # @return [Workbook]
        #: (Workbook v) -> Workbook
        def workbook=(v)
          DataTypeValidator.validate("Worksheet.workbook", Workbook, v)
          @workbook = v
        end

        # @param row [Row]
        # @param widths [Array[Numeric, Symbol, nil], nil]
        # @return [void]
        #: (Row row, ?Array[Numeric | Symbol | nil]? widths) -> void
        def update_column_info(row, widths = nil)
          row.cells.each_with_index do |cell, idx|
            w = widths ? widths[idx] : nil
            col = find_or_create_column_info(idx)
            col.update_width(cell, w, workbook.use_autowidth)
          end
        end

        # @return [void]
        #: () -> void
        def add_autofilter_defined_name_to_workbook
          return unless auto_filter.range

          workbook.defined_names.add_defined_name(
            auto_filter.defined_name,
            name: "_xlnm._FilterDatabase",
            local_sheet_id: index,
            hidden: true
          )
        end
      end
    end
  end
end
