# frozen_string_literal: true

# rbs_inline: enabled

require "date"
require "stringio"
require "xlsxrb"
require_relative "worksheet"
require_relative "row"
require_relative "cell"
require_relative "formula"
require_relative "color"
require_relative "styles"
require_relative "defined_names"
require_relative "shared_strings"

module Xlsxrb
  module Adapters
    module RubyXL
      # Represents a calculation chain cell entry (<c> inside <calcChain>).
      class CalculationChainCell
        attr_accessor :ref #: Reference?
        attr_accessor :sheet_id #: Integer?
        attr_accessor :in_child_chain #: bool?
        attr_accessor :new_dep_level #: bool?
        attr_accessor :new_thread #: bool?
        attr_accessor :array #: bool?

        #: (?ref: Reference?, ?sheet_id: Integer?, ?in_child_chain: bool?, ?new_dep_level: bool?, ?new_thread: bool?, ?array: bool?) -> void
        def initialize(ref: nil, sheet_id: nil, in_child_chain: nil, new_dep_level: nil, new_thread: nil, array: nil)
          @ref = ref
          @sheet_id = sheet_id
          @in_child_chain = in_child_chain
          @new_dep_level = new_dep_level
          @new_thread = new_thread
          @array = array
        end
      end

      # Represents a workbook calculation chain (<calcChain>).
      class CalculationChain
        attr_accessor :cells #: Array[CalculationChainCell]

        #: (?Hash[Symbol, untyped] params) -> void
        def initialize(params = {})
          @cells = params[:cells] || []
        end
      end

      # Represents a root container compatible with RubyXL root object.
      class Root
        attr_reader :workbook #: Workbook

        # @param workbook [Workbook]
        #: (Workbook workbook) -> void
        def initialize(workbook)
          @workbook = workbook
        end

        # @return [Array[Object]]
        #: () -> Array[untyped]
        def collect_related_objects
          objs = []
          container = @workbook.shared_strings_container
          objs << container if container && !container.empty?
          objs
        end
      end

      # Represents a mutable workbook wrapper compatible with RubyXL::Workbook.
      class Workbook
        [Enumerable].each { |m| include m }

        APPLICATION = "Microsoft Macintosh Excel"
        APPVERSION  = "12.0000"

        DATE1904 = DateTime.new(1904, 1, 1)
        DATE1899 = DateTime.new(1899, 12, 30) # 1899-12-31 - 1 day
        MARCH_1_1900 = 61
        SHEET_NAME_FORBIDDEN_CHARS = %r{[\\/:?*\[\]]}
        SHEET_NAME_FORBIDDEN_NAMES = %w[History].freeze

        attr_accessor :worksheets #: Array[Worksheet]
        attr_accessor :shared_strings #: Array[String]
        attr_accessor :shared_strings_container #: SharedStringsTable
        attr_accessor :styles #: Hash[untyped, untyped]
        attr_accessor :unmapped_data #: Hash[untyped, untyped]
        attr_accessor :stylesheet #: Stylesheet
        attr_accessor :creator #: String?
        attr_accessor :modifier #: String?
        attr_accessor :created_at #: Time?
        attr_accessor :modified_at #: Time?
        attr_accessor :title #: String?
        attr_accessor :company #: String
        attr_accessor :application #: String
        attr_accessor :filepath #: String?
        attr_accessor :appversion #: String
        attr_accessor :date1904 #: bool
        attr_accessor :defined_names #: DefinedNames
        attr_accessor :calc_pr #: CalculationProperties
        attr_accessor :calculation_chain #: CalculationChain?
        attr_accessor :book_views #: Array[WorkbookView]
        # Accepted for RubyXL compatibility. xlsxrb does not carry <mc:AlternateContent>, so it is never written.
        attr_accessor :mc_alternate_content #: untyped
        attr_accessor :source_element #: Xlsxrb::Elements::Workbook?

        # Calculation settings (<calcPr>).
        CalculationProperties = Struct.new(:full_calc_on_load)
        # Workbook window settings (<workbookView>).
        WorkbookView = Struct.new(:active_tab, :first_sheet, :show_sheet_tabs, :tab_ratio)
        # Workbook properties (<workbookPr>).
        WorkbookProperties = Struct.new(:code_name, :date1904)

        attr_writer :workbook_properties #: WorkbookProperties?

        # Returns whether workbook uses 1904 date system.
        # @return [Boolean]
        #: () -> bool
        def date1904?
          @date1904 ? true : false
        end

        # Returns root container compatible with RubyXL::Workbook#root.
        #
        # @return [Root]
        #: () -> Root
        def root
          Root.new(self)
        end

        # Creates a new Workbook from an existing Xlsxrb::Elements::Workbook.
        #
        # @param xlsxrb_workbook [Xlsxrb::Elements::Workbook]
        # @return [Workbook]
        #: (Xlsxrb::Elements::Workbook xlsxrb_workbook) -> Workbook
        def self.from_xlsxrb(xlsxrb_workbook)
          wb = xlsxrb_workbook
          known_styles = wb.styles ? wb.styles.cell_formats.size : 0
          unstyled_dates = {}.compare_by_identity #: Hash[Cell, String]

          adapter_sheets = wb.sheets.map do |sheet|
            ws = Worksheet.new(
              sheet_name: sheet.name,
              columns: sheet.columns || [],
              charts: sheet.charts || [],
              unmapped_data: sheet.unmapped_data || {}
            )
            ws.source_element = sheet
            ws.data_validations = (sheet.data_validations || sheet.unmapped_data&.dig(:facade, :data_validations) || []).dup
            ws.state = Worksheet.rubyxl_state(sheet.state) if sheet.respond_to?(:state)
            ws.conditional_formatting = sheet.conditional_formats.dup if sheet.respond_to?(:conditional_formats) && sheet.conditional_formats&.any?
            ws.sheet_format_pr = sheet.sheet_format.to_h if sheet.respond_to?(:sheet_format) && sheet.sheet_format && !sheet.sheet_format.empty?
            ws.sheet_views = sheet.sheet_view.to_h if sheet.respond_to?(:sheet_view) && sheet.sheet_view && !sheet.sheet_view.empty?
            ws.sheet_properties = sheet.sheet_properties.to_h if sheet.respond_to?(:sheet_properties) && sheet.sheet_properties && !sheet.sheet_properties.empty?
            ws.sheet_calc_pr = sheet.sheet_calculation_properties.to_h.transform_keys(full_calculation_on_load: :full_calc_on_load) if sheet.respond_to?(:sheet_calculation_properties) && sheet.sheet_calculation_properties
            ws.ignored_errors = sheet.ignored_errors.dup if sheet.respond_to?(:ignored_errors) && sheet.ignored_errors&.any?
            ws.phonetic_properties = sheet.phonetic_properties.dup if sheet.respond_to?(:phonetic_properties) && sheet.phonetic_properties
            ws.background_image = sheet.background_image if sheet.respond_to?(:background_image) && sheet.background_image
            if ws.sheet_properties&.any?
              sp = ws.sheet_properties
              fit_to_page_val = sp[:fit_to_page]
              page_setup_pr = Worksheet::PageSetupProperties.new(fit_to_page: fit_to_page_val) unless fit_to_page_val.nil?
              tab_color_val = sp[:tab_color]
              tab_color_str = if tab_color_val.is_a?(Hash)
                                tab_color_val[:rgb] || tab_color_val[:theme]&.to_s
                              elsif tab_color_val.respond_to?(:rgb)
                                tab_color_val.rgb
                              else
                                tab_color_val
                              end
              ws.sheet_pr = Worksheet::WorksheetProperties.new(
                code_name: sp[:code_name],
                tab_color: tab_color_str,
                page_set_up_pr: page_setup_pr
              )
            end

            # Load column styles and widths into ColumnRanges (cols)
            if sheet.columns && !sheet.columns.empty?
              sheet.columns.each do |c|
                min = c.unmapped_data&.[](:min) || (c.index + 1)
                max = (c.end_index ? c.end_index + 1 : nil) || c.unmapped_data&.[](:max) || (c.index + 1)
                cr = ws.cols.get_range(c.index)
                cr.min = min
                cr.max = max
                cr.width = c.width if c.width
                cr.custom_width = true if c.custom_width?
                cr.hidden = true if c.hidden?
                cr.outline_level = c.outline_level if c.outline_level
                cr.collapsed = true if c.collapsed?
                cr.style_index = c.style_index if c.style_index
              end
            end

            # Load merged_cells if present in unmapped_data or worksheet
            merged_list = sheet.merged_cells || sheet.unmapped_data&.dig(:facade, :merge_cells) || sheet.unmapped_data&.dig(:merged_cells)
            if merged_list && !merged_list.empty?
              ws.merged_cells = MergedCells.new
              merged_list.each do |mc_ref|
                ws.merged_cells << MergedCell.new(ref: mc_ref.to_s)
              end
            end

            sheet.rows.each do |row|
              adapter_row = ws.add_row(
                row.index,
                height: row.height,
                hidden: row.hidden?,
                custom_height: row.custom_height?,
                collapsed: row.collapsed?,
                outline_level: row.outline_level,
                style_index: row.style_index || 0
              )

              row.cells.each do |cell|
                datatype = case cell.value
                           when String
                             if cell.raw_value && cell.raw_value =~ /\A\d+\z/ && wb.shared_strings&.[](cell.raw_value.to_i) == cell.value
                               DataType::SHARED_STRING
                             else
                               DataType::RAW_STRING
                             end
                           when Xlsxrb::Elements::RichText then DataType::INLINE_STRING
                           when TrueClass, FalseClass then DataType::BOOLEAN
                           end
                raw_val = cell.raw_value
                if raw_val.nil? && !cell.value.nil?
                  raw_val = case cell.value
                            when true then "1"
                            when false then "0"
                            else cell.value.to_s
                            end
                end
                adapter_cell = Cell.new(
                  worksheet: ws,
                  row: cell.row_index,
                  column: cell.column_index,
                  value: cell.value,
                  raw_value: raw_val,
                  formula: cell.formula,
                  style_index: cell.style_index,
                  datatype: datatype
                )
                adapter_row[cell.column_index] = adapter_cell
                unstyled_dates[adapter_cell] = cell.number_format if cell.number_format && (cell.style_index || known_styles) >= known_styles && cell.value.is_a?(Numeric) && cell.date_format?
              end
            end

            ws
          end

          instance = new(adapter_sheets)
          instance.source_element = wb
          instance.shared_strings = wb.shared_strings || []
          instance.shared_strings.each { |s| instance.shared_strings_container.add(s) }
          instance.styles = wb.styles || {}
          instance.stylesheet = Stylesheet.from_xlsxrb(wb.styles || {})
          give_date_formats(unstyled_dates)
          instance.unmapped_data = wb.unmapped_data || {}

          # Load metadata / core properties if present
          cp = wb.core_properties&.to_h
          cp = wb.unmapped_data&.[](:core_properties) if (cp.nil? || cp.empty?) && wb.unmapped_data
          if cp.is_a?(Hash) && !cp.empty?
            instance.creator = cp[:creator]&.to_s
            instance.modifier = (cp[:last_modified_by] || cp[:modifier])&.to_s
            instance.created_at = cp[:created] if cp[:created].is_a?(Time)
            instance.created_at ||= cp[:created_at] if cp[:created_at].is_a?(Time)
            instance.modified_at = cp[:modified] if cp[:modified].is_a?(Time)
            instance.modified_at ||= cp[:modified_at] if cp[:modified_at].is_a?(Time)
            instance.title = cp[:title]&.to_s
          end
          ap = wb.app_properties&.to_h
          instance.company = ap[:company].to_s if ap.is_a?(Hash) && ap[:company]
          raw_dns = wb.defined_names || wb.unmapped_data&.[](:defined_names)
          if raw_dns.is_a?(Array) && !raw_dns.empty?
            instance.defined_names = DefinedNames.new
            raw_dns.each do |raw_dn|
              dn = raw_dn.is_a?(Hash) ? raw_dn : raw_dn.to_h
              name = dn[:name] || dn["name"]
              ref = dn[:value] || dn["value"] || dn[:reference] || dn["reference"]
              local_id = dn[:local_sheet_id] || dn["local_sheet_id"]
              hidden = dn.key?(:hidden) ? dn[:hidden] : dn["hidden"]
              instance.defined_names << DefinedName.new(name: name, reference: ref, local_sheet_id: local_id, hidden: hidden)
            end
          end

          instance.date1904 = true if wb.sheets.any? { |s| s.respond_to?(:date1904?) && s.date1904? }

          active_tab = wb.respond_to?(:active_sheet_index) ? wb.active_sheet_index : nil
          first_sheet = wb.respond_to?(:first_sheet_index) ? wb.first_sheet_index : nil
          show_sheet_tabs = wb.respond_to?(:show_sheet_tabs?) ? wb.show_sheet_tabs? : nil
          tab_ratio = wb.respond_to?(:tab_ratio) ? wb.tab_ratio : nil
          instance.book_views = [WorkbookView.new(
            active_tab: active_tab,
            first_sheet: first_sheet,
            show_sheet_tabs: show_sheet_tabs,
            tab_ratio: tab_ratio
          )]
          instance.calc_pr = CalculationProperties.new(full_calc_on_load: true) if wb.respond_to?(:full_calculation_on_load?) && wb.full_calculation_on_load?
          instance.workbook_properties = WorkbookProperties.new(code_name: wb.code_name, date1904: wb.date1904?) if wb.respond_to?(:code_name) && wb.code_name

          instance
        end

        # Gives the dates of a workbook that does not hold their style the number format that xlsxrb gives them. xlsxrb
        # holds a date as its serial number, which RubyXL shows as a date only with such a format.
        #: (Hash[Cell, String] formats) -> void
        def self.give_date_formats(formats)
          style_indexes = {} #: Hash[String, Integer]
          formats.each do |cell, format|
            cell.style_index = nil
            cell.style_index = style_indexes[format] ||= cell.set_number_format(format)
          end
        end
        private_class_method :give_date_formats

        # @param worksheets [Array<Worksheet>]
        # @param shared_strings [Array<String>]
        # @param styles [Hash]
        # @param unmapped_data [Hash]
        # @param creator [String, nil]
        # @param modifier [String, nil]
        # @param created_at [Time, nil]
        # @param modified_at [Time, nil]
        # @param company [String]
        # @param application [String]
        # @param appversion [String]
        # @param date1904 [Boolean]
        #: (?Array[Worksheet] worksheets, ?shared_strings: Array[String], ?styles: Hash[untyped, untyped], ?unmapped_data: Hash[untyped, untyped], ?creator: String?, ?modifier: String?, ?created_at: Time?, ?modified_at: Time?, ?company: String, ?application: String, ?appversion: String, ?date1904: bool) -> void
        def initialize(worksheets = [], shared_strings: [], styles: {}, unmapped_data: {},
                       creator: nil, modifier: nil, created_at: nil, modified_at: nil,
                       company: "", application: APPLICATION, appversion: APPVERSION, date1904: false)
          @worksheets = if worksheets.nil? || worksheets.empty?
                          [Worksheet.new(workbook: self, sheet_name: "Sheet1")]
                        else
                          worksheets.dup
                        end
          @worksheets.each { |ws| ws.workbook = self }
          @shared_strings = shared_strings.dup
          @shared_strings_container = SharedStringsTable.new
          @shared_strings.each { |s| @shared_strings_container.add(s) }
          @styles = styles.dup
          @stylesheet = Stylesheet.from_xlsxrb(styles)
          @unmapped_data = unmapped_data.dup
          @creator = creator
          @modifier = modifier
          @created_at = created_at || Time.now
          @modified_at = modified_at || Time.now
          @title = nil
          @company = company
          @application = application
          @appversion = appversion
          @date1904 = date1904
          @defined_names = DefinedNames.new
          @calc_pr = CalculationProperties.new
          @calculation_chain = nil
          @book_views = [WorkbookView.new]
          @workbook_properties = WorkbookProperties.new(date1904: date1904)
          @mc_alternate_content = nil
          @source_element = nil
        end

        # @return [WorkbookProperties]
        def workbook_properties
          @workbook_properties ||= WorkbookProperties.new(date1904: date1904?)
        end

        # Iterates through worksheets.
        #
        # @yieldparam worksheet [Worksheet]
        # @return [Enumerator, self]
        #: () ?{ (Worksheet) -> void } -> (self | Enumerator[Worksheet, void])
        def each(&)
          return to_enum(:each) unless block_given?

          @worksheets.each(&)
          self
        end

        # Returns the names of all worksheets in the workbook.
        #
        # @return [Array<String>]
        #: () -> Array[String]
        def sheet_names
          @worksheets.map(&:sheet_name)
        end

        # Accesses a worksheet by index (Integer) or sheet name (String/Symbol).
        #
        # @param idx_or_name [Integer, String, Symbol]
        # @return [Worksheet, nil]
        #: (Integer | String | Symbol idx_or_name) -> Worksheet?
        def [](idx_or_name)
          case idx_or_name
          when Integer
            @worksheets[idx_or_name]
          when String, Symbol
            target_name = idx_or_name.to_s
            @worksheets.find { |ws| ws.sheet_name == target_name }
          end
        end

        # Adds a new worksheet with the given name.
        # Enforces Excel limits: max 31 chars, no forbidden chars [ ] * ? / \.
        #
        # @param name [String, nil]
        # @return [Worksheet]
        #: (?String? name) -> Worksheet
        def add_worksheet(name = nil)
          if name.nil? || name.to_s.empty?
            i = 1
            loop do
              candidate = "Sheet#{i}"
              unless self[candidate]
                name = candidate
                break
              end
              i += 1
            end
          end
          validate_sheet_name!(name)

          sheet = Worksheet.new(workbook: self, sheet_name: name)
          @worksheets << sheet
          sheet
        end

        # Validates worksheet name against Excel limits.
        #
        # @param name [String]
        # @return [void]
        #: (String name) -> void
        def validate_sheet_name!(name)
          raise "Worksheet name '#{name}' contains forbidden characters" if name =~ SHEET_NAME_FORBIDDEN_CHARS
          raise "Worksheet name '#{name}' is forbidden" if SHEET_NAME_FORBIDDEN_NAMES.any? { |f| f.casecmp?(name) }
        end
        private :validate_sheet_name!

        # --- Stylesheet Accessors and Convenience Methods ---

        # @return [Array<XF>]
        #: () -> Array[XF]
        def cell_xfs
          @stylesheet.cell_xfs
        end

        # @return [Array<Font>]
        #: () -> Array[Font]
        def fonts
          @stylesheet.fonts
        end

        # @return [Array<Fill>]
        #: () -> Array[Fill]
        def fills
          @stylesheet.fills
        end

        # @return [Array<Border>]
        #: () -> Array[Border]
        def borders
          @stylesheet.borders
        end

        # Returns fill RGB color for a given XF.
        #
        # @param xf [XF]
        # @return [String]
        #: (XF xf) -> String
        def get_fill_color(xf)
          fill = fills[xf.fill_id || 0]
          fill&.fill_color || "ffffff"
        end

        # @param new_fill [Fill]
        # @param old_xf [XF]
        # @return [XF]
        #: (Fill new_fill, XF old_xf) -> XF
        def register_new_fill(new_fill, old_xf)
          new_xf = old_xf.dup
          new_xf.apply_fill = true
          fill_id = fills.find_index { |f| f == new_fill }
          if fill_id.nil?
            fill_id = fills.size
            fills << new_fill
          end
          new_xf.fill_id = fill_id
          new_xf
        end

        # @param new_font [Font]
        # @param old_xf [XF]
        # @return [XF]
        #: (Font new_font, XF old_xf) -> XF
        def register_new_font(new_font, old_xf)
          new_xf = old_xf.dup
          new_xf.apply_font = true
          font_id = fonts.find_index { |f| f == new_font }
          if font_id.nil?
            font_id = fonts.size
            fonts << new_font
          end
          new_xf.font_id = font_id
          new_xf
        end

        # @param new_xf [XF]
        # @return [Integer]
        #: (XF new_xf) -> Integer
        def register_new_xf(new_xf)
          xf_id = cell_xfs.find_index { |x| x == new_xf }
          if xf_id.nil?
            xf_id = cell_xfs.size
            cell_xfs << new_xf
          end
          xf_id
        end

        # Modifies alignment in stylesheet for a given style_index.
        #
        # @param style_index [Integer, nil]
        # @yieldparam alignment [Alignment]
        # @return [Integer]
        #: (Integer? style_index) { (Alignment) -> void } -> Integer
        def modify_alignment(style_index, &)
          old_xf = cell_xfs[style_index || 0] || cell_xfs[0]
          new_xf = old_xf.dup
          new_xf.alignment = old_xf.alignment ? old_xf.alignment.dup : Alignment.new

          yield(new_xf.alignment)
          new_xf.apply_alignment = true

          register_new_xf(new_xf)
        end

        # Modifies fill in stylesheet for a given style_index.
        #
        # @param style_index [Integer, nil]
        # @param rgb [String]
        # @return [Integer]
        #: (Integer? style_index, String rgb) -> Integer
        def modify_fill(style_index, rgb)
          old_xf = cell_xfs[style_index || 0] || cell_xfs[0]
          new_fill = Fill.new(pattern_type: "solid", fg_color: rgb)
          new_xf = register_new_fill(new_fill, old_xf)
          register_new_xf(new_xf)
        end

        # Modifies border in stylesheet for a given style_index.
        #
        # @param style_index [Integer, nil]
        # @param direction [Symbol, String]
        # @param weight [String]
        # @param diagonals [untyped]
        # @return [Integer]
        #: (Integer? style_index, Symbol | String direction, String weight, ?untyped diagonals) -> Integer
        def modify_border(style_index, direction, weight, diagonals = nil)
          old_xf = cell_xfs[style_index || 0] || cell_xfs[0]
          new_xf = old_xf.dup
          old_border = borders[new_xf.border_id || 0] || borders[0]
          new_border = old_border.dup

          new_border.set_edge_style(direction, weight, diagonals)

          border_id = borders.find_index { |b| b == new_border }
          if border_id.nil?
            border_id = borders.size
            borders << new_border
          end
          new_border_id = border_id
          new_xf.border_id = new_border_id
          new_xf.apply_border = true

          register_new_xf(new_xf)
        end

        # Modifies border color in stylesheet for a given style_index.
        #
        # @param style_index [Integer, nil]
        # @param direction [Symbol, String]
        # @param color [String]
        # @return [Integer]
        #: (Integer? style_index, Symbol | String direction, String color) -> Integer
        def modify_border_color(style_index, direction, color)
          old_xf = cell_xfs[style_index || 0] || cell_xfs[0]
          new_xf = old_xf.dup
          old_border = borders[new_xf.border_id || 0] || borders[0]
          new_border = old_border.dup

          new_border.set_edge_color(direction, color)

          border_id = borders.find_index { |b| b == new_border }
          if border_id.nil?
            border_id = borders.size
            borders << new_border
          end
          new_border_id = border_id
          new_xf.border_id = new_border_id
          new_xf.apply_border = true

          register_new_xf(new_xf)
        end

        # --- Date & Numeric Conversion ---

        # @return [DateTime]
        #: () -> DateTime
        def base_date
          @date1904 ? DATE1904 : DATE1899
        end

        # Converts Date, DateTime, or Time into Excel numeric serial date.
        #
        # @param date [Date, DateTime, Time]
        # @return [Float]
        #: (Date | DateTime | Time date) -> Float
        def date_to_num(date)
          case date
          when DateTime, Date
            serial_to_f(date.ajd - base_date.ajd)
          when Time
            serial_to_f((date.to_r - base_date.to_time.to_r) / 86_400)
          else
            date.to_f
          end
        end

        # Converts an exact serial number into a Float. Rational#to_f rounds the numerator and
        # the denominator first when they are long, so convert the days and the time apart.
        #
        # @param serial [Rational]
        # @return [Float]
        #: (Rational serial) -> Float
        def serial_to_f(serial)
          days, time = serial.divmod(1)
          days + time.to_f
        end
        private :serial_to_f

        # Converts Excel numeric serial date into DateTime.
        #
        # @param num [Numeric, nil]
        # @return [DateTime, nil]
        #: (Numeric? num) -> (Date | DateTime)?
        def num_to_date(num)
          return nil if num.nil?

          n = num.to_f
          n += 1 if n < MARCH_1_1900 && !@date1904

          dateparts = n.divmod(1)
          base_date + dateparts[0] + Rational((dateparts[1] * 86_400).round(6), 86_400)
        end

        # --- Defined Names ---

        # @param name [String]
        # @param reference [String]
        # @return [DefinedName]
        #: (String name, String reference) -> DefinedName
        def define_new_name(name, reference)
          @defined_names ||= DefinedNames.new
          entry = DefinedName.new(name: name, reference: reference)
          @defined_names << entry
          entry
        end

        # @param name [String]
        # @return [DefinedName, nil]
        #: (String name) -> DefinedName?
        def get_defined_name(name)
          @defined_names&.find { |n| n.name == name }
        end

        # Calculate password hash from string for use in 'password' fields.
        # https://www.openoffice.org/sc/excelfileformat.pdf
        #
        # @param pwd [String]
        # @return [String]
        #: (String pwd) -> String
        def password_hash(pwd)
          hsh = 0
          pwd.reverse.each_char do |c|
            hsh ^= c.ord
            hsh <<= 1
            hsh -= 0x7fff if hsh > 0x7fff
          end

          (hsh ^ pwd.length ^ 0xCE4B).to_s(16)
        end

        # Converts the mutable adapter model into an immutable Xlsxrb::Elements::Workbook.
        #
        # @return [Xlsxrb::Elements::Workbook]
        #: () -> Xlsxrb::Elements::Workbook
        def to_xlsxrb
          elements_sheets = @worksheets.map(&:to_xlsxrb)

          styles_hash = @stylesheet.to_xlsxrb_hash

          merged_unmapped = @unmapped_data.dup
          merged_unmapped.delete(:facade)
          base_wb_props = merged_unmapped.delete(:workbook_properties)

          core_props = @source_element&.core_properties ? @source_element.core_properties.to_h : {}
          if @creator || @modifier || @created_at || @modified_at || @title
            created_str = @created_at&.utc&.strftime("%Y-%m-%dT%H:%M:%SZ")
            modified_str = @modified_at&.utc&.strftime("%Y-%m-%dT%H:%M:%SZ")
            core_props = core_props.merge({
              creator: @creator,
              last_modified_by: @modifier,
              created: created_str,
              modified: modified_str,
              title: @title
            }.compact)
          end
          dns = if @defined_names && !@defined_names.empty?
                  @defined_names.map do |dn|
                    entry = { name: dn.name, value: dn.reference }
                    entry[:local_sheet_id] = dn.local_sheet_id if dn.local_sheet_id
                    entry[:hidden] = dn.hidden unless dn.hidden.nil?
                    entry
                  end
                elsif @source_element&.defined_names
                  @source_element.defined_names
                end
          app_props = @source_element&.app_properties ? @source_element.app_properties.to_h : {}
          app_props = app_props.merge(company: @company) if @company && !@company.empty?
          custom_props = @source_element&.custom_properties
          wb_protection = @source_element&.workbook_protection

          wb_props = workbook_properties_for_xlsxrb(base_wb_props)
          wb_view = workbook_view_for_xlsxrb
          calc_props = calc_properties_for_xlsxrb

          sst = @shared_strings_container
          sst_strings = sst && !sst.empty? ? sst.strings.map(&:to_s) : @shared_strings

          Xlsxrb::Elements::Workbook.new(
            sheets: elements_sheets,
            shared_strings: sst_strings,
            styles: styles_hash,
            unmapped_data: merged_unmapped,
            defined_names: dns,
            core_properties: core_props.empty? ? nil : core_props,
            app_properties: app_props.empty? ? nil : app_props,
            custom_properties: custom_props && !custom_props.empty? ? custom_props : nil,
            workbook_protection: wb_protection,
            workbook_properties: wb_props.empty? ? nil : wb_props,
            workbook_view: wb_view.empty? ? nil : wb_view,
            calculation_properties: calc_props.empty? ? nil : calc_props,
            date1904: date1904?
          )
        end

        # Merges the RubyXL-style workbook settings into xlsxrb workbook properties.
        #
        # @param base [Hash, nil] Workbook properties read from the source file.
        # @return [Hash]
        #: (Hash[Symbol, untyped]? base) -> Hash[Symbol, untyped]
        def workbook_properties_for_xlsxrb(base)
          source_props = @source_element&.workbook_properties&.to_h
          props = (base || source_props || { update_links: :never }).dup
          props.delete(:active_sheet)
          props.delete(:active_sheet_index)
          props.delete(:first_sheet)
          props.delete(:first_sheet_index)
          props.delete(:show_sheet_tabs)
          props.delete(:tab_ratio)
          props.delete(:full_calculation_on_load)
          props[:code_name] = @workbook_properties.code_name if @workbook_properties&.code_name
          props
        end

        # Builds xlsxrb workbook view settings from RubyXL book views.
        #
        # @return [Hash]
        #: () -> Hash[Symbol, untyped]
        def workbook_view_for_xlsxrb
          source_view = @source_element&.workbook_view
          view_props = source_view ? source_view.to_h.dup : {}
          if (view = @book_views&.first)
            view_props[:active_sheet_index] = view.active_tab unless view.active_tab.nil?
            view_props[:first_sheet_index] = view.first_sheet unless view.first_sheet.nil?
            view_props[:show_sheet_tabs] = ValueConversion.flag(view.show_sheet_tabs) unless view.show_sheet_tabs.nil?
            view_props[:tab_ratio] = view.tab_ratio unless view.tab_ratio.nil?
          end
          view_props
        end

        # Builds xlsxrb calculation properties from RubyXL calc_pr.
        #
        # @return [Hash]
        #: () -> Hash[Symbol, untyped]
        def calc_properties_for_xlsxrb
          source_calc = @source_element&.calculation_properties
          calc_props = source_calc ? source_calc.to_h.dup : {}
          calc_props[:full_calculation_on_load] = true if @calc_pr&.full_calc_on_load
          calc_props
        end

        # Writes workbook out to an XLSX file.
        # Trims sheet names exceeding 31 characters to 31 characters as per Excel compatibility.
        #
        # @param filepath [String, IO, nil]
        # @return [void]
        #: (?String | IO | nil filepath) -> void
        def write(filepath = nil)
          dest = filepath || @filepath
          raise ArgumentError, "write requires filepath" unless dest

          @worksheets.each do |ws|
            validate_sheet_name!(ws.sheet_name)
            ws.sheet_name = ws.sheet_name[0..30] if ws.sheet_name && ws.sheet_name.length > 31
          end
          Xlsxrb.write(dest, to_xlsxrb)
        end
        alias save write

        # Exports workbook as a binary StringIO stream.
        #
        # @return [StringIO]
        #: () -> StringIO
        def stream
          @worksheets.each do |ws|
            validate_sheet_name!(ws.sheet_name)
            ws.sheet_name = ws.sheet_name[0..30] if ws.sheet_name && ws.sheet_name.length > 31
          end
          binary = Xlsxrb.write(to_xlsxrb)
          io = StringIO.new(binary)
          io.binmode
          io
        end

        # Inspect representation.
        #
        # @return [String]
        #: () -> String
        def inspect
          "#<#{self.class.name} worksheets_count=#{@worksheets.size}>"
        end
      end
    end
  end
end
