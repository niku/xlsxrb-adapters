# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    module Caxlsx
      # Package manages OOXML serialization and validation.
      class Package
        include OptionsParser

        # @return [App]
        attr_reader :app

        # @return [Core]
        attr_reader :core

        # @param options [Hash{Symbol => untyped}]
        #: (?Hash[Symbol, untyped] options) ?{ (Package) -> void } -> void
        def initialize(options = {})
          @workbook = nil
          @core = Core.new
          @app = App.new
          @core.creator = options[:author] if options[:author]
          @core.created = options[:created_at] if options[:created_at]
          parse_options(options)
          yield self if block_given?
        end

        # @param v [Boolean]
        # @return [Boolean]
        #: (bool v) -> bool
        def use_autowidth=(v)
          Caxlsx.validate_boolean(v)
          workbook.use_autowidth = v
        end

        # @return [Boolean, nil]
        #: () -> bool?
        def use_shared_strings
          workbook.use_shared_strings
        end

        # @param v [Boolean]
        # @return [Boolean]
        #: (bool v) -> bool
        def use_shared_strings=(v)
          Caxlsx.validate_boolean(v)
          workbook.use_shared_strings = v
        end

        # @return [Workbook]
        #: () ?{ (Workbook) -> void } -> Workbook
        def workbook
          @workbook ||= Workbook.new
          yield @workbook if block_given?
          @workbook
        end

        # @param workbook [Workbook]
        # @return [Workbook]
        #: (Workbook workbook) -> Workbook
        def workbook=(workbook)
          DataTypeValidator.validate(:Package_workbook, Workbook, workbook)
          @workbook = workbook
        end

        # Serializes the workbook to disk.
        #
        # @param output [String]
        # @param options [Hash{Symbol => untyped}, Boolean]
        # @param secondary_options [Hash{Symbol => untyped}, nil]
        # @return [Boolean]
        #: (String output, ?Hash[Symbol, untyped] | bool options, ?Hash[Symbol, untyped]? secondary_options) -> bool
        def serialize(output, options = {}, secondary_options = nil)
          confirm_valid, zip_command, password = parse_serialize_options(options, secondary_options)
          workbook.apply_styles unless workbook.styles_applied
          return false if confirm_valid && !validate.empty?

          ZipCommand.new(zip_command) if zip_command && Caxlsx.const_defined?(:ZipCommand, false)

          wb_elements = to_xlsxrb
          Xlsxrb.write(output, wb_elements)

          if password && !password.empty?
            require_ooxml_crypt!
            OoxmlCrypt.encrypt_file(output, password, output)
          end

          true
        end

        # Serializes the workbook to a StringIO instance.
        #
        # @param old_confirm_valid [Boolean, nil]
        # @param confirm_valid [Boolean]
        # @param password [String, nil]
        # @return [StringIO, Boolean]
        #: (?bool? old_confirm_valid, ?confirm_valid: bool, ?password: String?) -> (StringIO | false)
        def to_stream(old_confirm_valid = nil, confirm_valid: false, password: nil)
          confirm_valid = old_confirm_valid unless old_confirm_valid.nil?
          workbook.apply_styles unless workbook.styles_applied
          return false if confirm_valid && !validate.empty?

          wb_elements = to_xlsxrb
          binary = Xlsxrb.write(wb_elements)

          if password && !password.empty?
            require_ooxml_crypt!
            binary = OoxmlCrypt.encrypt(binary, password)
          end

          io = StringIO.new(binary)
          io.binmode
          io
        end

        # Validates package contents.
        #
        # @return [Array[untyped]]
        #: () -> Array[untyped]
        def validate
          return [] unless Caxlsx.const_defined?(:ContentType, false)

          errors = []
          parts.each do |part|
            schema = part[:schema]
            next if schema.nil? || !File.exist?(schema.to_s)

            errors.concat validate_single_doc(schema.to_s, part[:doc].to_xml_string)
          end
          errors
        end

        # @param file_name [String]
        # @param password [String]
        # @return [Boolean]
        #: (String file_name, String password) -> bool
        def encrypt(_file_name, _password)
          false
        end

        # Converts Package to an immutable Xlsxrb::Elements::Workbook.
        #
        # @return [Xlsxrb::Elements::Workbook]
        #: () -> Xlsxrb::Elements::Workbook
        def to_xlsxrb
          wb_elements = workbook.to_xlsxrb

          created_str = @core.created&.utc&.strftime("%Y-%m-%dT%H:%M:%SZ")
          modified_str = @core.modified&.utc&.strftime("%Y-%m-%dT%H:%M:%SZ")

          core_props = {
            creator: @core.creator,
            last_modified_by: @core.last_modified_by,
            created: created_str,
            modified: modified_str,
            title: @core.title
          }.compact

          app_props = {
            company: @app.company,
            app_name: @app.application,
            app_version: @app.app_version
          }.compact

          Xlsxrb::Elements::Workbook.new(
            sheets: wb_elements.sheets,
            shared_strings: wb_elements.shared_strings,
            styles: wb_elements.styles,
            defined_names: wb_elements.defined_names,
            core_properties: core_props.empty? ? nil : core_props,
            app_properties: app_props.empty? ? nil : app_props,
            workbook_properties: wb_elements.workbook_properties,
            workbook_view: wb_elements.workbook_view,
            calculation_properties: wb_elements.calculation_properties,
            date1904: wb_elements.date1904?,
            unmapped_data: wb_elements.unmapped_data
          )
        end

        private

        # @return [Array[Hash[Symbol, untyped]]]
        #: () -> Array[Hash[Symbol, untyped]]
        def parts
          doc_parts = [
            { entry: "xl/#{STYLES_PN}", doc: workbook.styles, schema: SML_XSD },
            { entry: "xl/#{THEME_PN}", doc: workbook.theme, schema: Caxlsx.const_get(:THEME_XSD) },
            { entry: CORE_PN, doc: @core, schema: CORE_XSD },
            { entry: APP_PN, doc: @app, schema: APP_XSD },
            { entry: WORKBOOK_RELS_PN, doc: workbook.relationships, schema: RELS_XSD },
            { entry: WORKBOOK_PN, doc: workbook, schema: SML_XSD }
          ]

          workbook.drawings.each do |drawing|
            doc_parts << { entry: "xl/#{drawing.rels_pn}", doc: drawing.relationships, schema: RELS_XSD }
            doc_parts << { entry: "xl/#{drawing.pn}", doc: drawing, schema: DRAWING_XSD }
          end

          workbook.tables.each do |table|
            doc_parts << { entry: "xl/#{table.pn}", doc: table, schema: SML_XSD }
          end

          workbook.pivot_tables.each do |pivot_table|
            cache_def = pivot_table.cache_definition
            doc_parts << { entry: "xl/#{pivot_table.rels_pn}", doc: pivot_table.relationships, schema: RELS_XSD }
            doc_parts << { entry: "xl/#{pivot_table.pn}", doc: pivot_table }
            doc_parts << { entry: "xl/#{cache_def.pn}", doc: cache_def }
          end

          workbook.comments.each do |comment|
            next if comment.empty?

            doc_parts << { entry: "xl/#{comment.pn}", doc: comment, schema: SML_XSD }
            doc_parts << { entry: "xl/#{comment.vml_drawing.pn}", doc: comment.vml_drawing, schema: nil }
          end

          workbook.charts.each do |chart|
            doc_parts << { entry: "xl/#{chart.pn}", doc: chart, schema: DRAWING_XSD }
          end

          workbook.images.each do |image|
            doc_parts << { entry: "xl/#{image.pn}", path: image.image_src } unless image.remote?
          end

          doc_parts << { entry: "xl/#{SHARED_STRINGS_PN}", doc: workbook.shared_strings, schema: SML_XSD } if use_shared_strings

          workbook.worksheets.each do |sheet|
            doc_parts << { entry: "xl/#{sheet.rels_pn}", doc: sheet.relationships, schema: RELS_XSD }
            doc_parts << { entry: "xl/#{sheet.pn}", doc: sheet, schema: SML_XSD }
          end

          [
            { entry: CONTENT_TYPES_PN, doc: content_types, schema: CONTENT_TYPES_XSD },
            { entry: RELS_PN, doc: relationships, schema: RELS_XSD },
            *doc_parts.sort_by { |part| part[:entry].to_s }.reverse
          ]
        end

        # @param schema_path [String]
        # @param xml [String]
        # @return [Array[untyped]]
        #: (String schema_path, String xml) -> Array[untyped]
        def validate_single_doc(schema_path, xml)
          require "nokogiri"
          schema = Nokogiri::XML::Schema(File.open(schema_path))
          doc = Nokogiri::XML(xml)
          schema.validate(doc)
        end

        # @return [untyped]
        #: () -> untyped
        def content_types
          c_types = base_content_types
          override_klass = Caxlsx.const_get(:Override)
          default_klass = Caxlsx.const_get(:Default)

          workbook.drawings.each do |drawing|
            c_types << override_klass.new(PartName: "/xl/#{drawing.pn}", ContentType: DRAWING_CT)
          end
          workbook.charts.each do |chart|
            c_types << override_klass.new(PartName: "/xl/#{chart.pn}", ContentType: CHART_CT)
          end
          workbook.tables.each do |table|
            c_types << override_klass.new(PartName: "/xl/#{table.pn}", ContentType: TABLE_CT)
          end
          workbook.pivot_tables.each do |pivot_table|
            c_types << override_klass.new(PartName: "/xl/#{pivot_table.pn}", ContentType: PIVOT_TABLE_CT)
            c_types << override_klass.new(PartName: "/xl/#{pivot_table.cache_definition.pn}", ContentType: PIVOT_TABLE_CACHE_DEFINITION_CT)
          end
          workbook.comments.each do |comment|
            next if comment.empty?

            c_types << override_klass.new(PartName: "/xl/#{comment.pn}", ContentType: COMMENT_CT)
          end
          c_types << default_klass.new(Extension: "vml", ContentType: VML_DRAWING_CT) unless workbook.comments.empty?
          workbook.worksheets.each do |sheet|
            c_types << override_klass.new(PartName: "/xl/#{sheet.pn}", ContentType: WORKSHEET_CT)
          end
          exts = workbook.images.map { |image| image.extname.downcase }.uniq
          exts.each do |ext|
            ct = if JPEG_EXS.include?(ext)
                   JPEG_CT
                 elsif ext == GIF_EX
                   GIF_CT
                 elsif ext == PNG_EX
                   PNG_CT
                 end
            c_types << default_klass.new(ContentType: ct, Extension: ext)
          end
          c_types << override_klass.new(PartName: "/xl/#{SHARED_STRINGS_PN}", ContentType: SHARED_STRINGS_CT) if use_shared_strings
          c_types
        end

        # @return [untyped]
        #: () -> untyped
        def base_content_types
          content_type_klass = Caxlsx.const_get(:ContentType)
          default_klass = Caxlsx.const_get(:Default)
          override_klass = Caxlsx.const_get(:Override)

          c_types = content_type_klass.new
          c_types << default_klass.new(ContentType: RELS_CT, Extension: RELS_EX)
          c_types << default_klass.new(Extension: XML_EX, ContentType: XML_CT)
          c_types << override_klass.new(PartName: "/#{APP_PN}", ContentType: APP_CT)
          c_types << override_klass.new(PartName: "/#{CORE_PN}", ContentType: CORE_CT)
          c_types << override_klass.new(PartName: "/xl/#{STYLES_PN}", ContentType: STYLES_CT)
          c_types << override_klass.new(PartName: "/xl/#{THEME_PN}", ContentType: THEME_CT)
          c_types << override_klass.new(PartName: "/#{WORKBOOK_PN}", ContentType: WORKBOOK_CT)
          c_types.lock
          c_types
        end

        # @return [Relationships]
        #: () -> Relationships
        def relationships
          rels = Relationships.new
          rels << Relationship.new(self, WORKBOOK_R, WORKBOOK_PN)
          rels << Relationship.new(self, CORE_R, CORE_PN)
          rels << Relationship.new(self, APP_R, APP_PN)
          rels.lock
          rels
        end

        # @param options [Hash{Symbol => untyped}, Boolean]
        # @param secondary_options [Hash{Symbol => untyped}, nil]
        # @return [Array[untyped]]
        #: (Hash[Symbol, untyped] | bool options, ?Hash[Symbol, untyped]? secondary_options) -> Array[untyped]
        def parse_serialize_options(options, secondary_options = nil)
          if options.is_a?(Hash)
            opts = options.dup
            opts.merge!(secondary_options) if secondary_options
            invalid_keys = opts.keys - %i[confirm_valid zip_command password]
            raise ArgumentError, "Invalid keyword arguments: #{invalid_keys}" unless invalid_keys.empty?

            [opts.fetch(:confirm_valid, false), opts.fetch(:zip_command, nil), opts.fetch(:password, nil)]
          else
            parse_serialize_options((secondary_options || {}).merge(confirm_valid: options), nil)
          end
        end

        #: () -> void
        def require_ooxml_crypt!
          return if defined?(OoxmlCrypt)

          raise "Axlsx encryption requires ooxml_crypt gem"
        end
      end
    end
  end
end
