# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    module RubyXL
      # Lightweight wrapper for data validation providing both RubyXL object-style access
      # (.type, .sqref) and Hash-style access ([:type], [:sqref]).
      class DataValidation
        attr_accessor :type, :sqref, :formula1, :formula2, :operator, :allow_blank,
                      :show_input_message, :show_error_message, :show_drop_down, :ime_mode,
                      :error_style, :error_title, :error, :prompt_title, :prompt, :unmapped_attributes

        def initialize(attributes = {})
          attrs = attributes.is_a?(Hash) ? attributes : attributes.to_h
          raw_type = attrs[:type] || attrs["type"]
          @type = raw_type&.to_s
          @sqref = attrs[:sqref] || attrs["sqref"]
          @formula1 = attrs[:formula1] || attrs["formula1"]
          @formula2 = attrs[:formula2] || attrs["formula2"]
          raw_op = attrs[:operator] || attrs["operator"]
          @operator = raw_op&.to_s
          @allow_blank = attrs[:allow_blank] || attrs["allow_blank"]
          @show_input_message = attrs[:show_input_message] || attrs["show_input_message"]
          @show_error_message = attrs[:show_error_message] || attrs["show_error_message"]
          @show_drop_down = attrs[:show_drop_down] || attrs["show_drop_down"] || attrs[:showDropDown] || attrs["showDropDown"] || attrs[:hide_drop_down] || attrs["hide_drop_down"]
          raw_ime = attrs[:ime_mode] || attrs["ime_mode"] || attrs[:imeMode] || attrs["imeMode"]
          @ime_mode = raw_ime&.to_s
          raw_err_style = attrs[:error_style] || attrs["error_style"] || attrs[:errorStyle] || attrs["errorStyle"]
          @error_style = raw_err_style&.to_s
          @error_title = attrs[:error_title] || attrs["error_title"]
          @error = attrs[:error] || attrs["error"]
          @prompt_title = attrs[:prompt_title] || attrs["prompt_title"]
          @prompt = attrs[:prompt] || attrs["prompt"]
          known_keys = %i[type sqref formula1 formula2 operator allow_blank show_input_message
                          show_error_message show_drop_down showDropDown hide_drop_down ime_mode imeMode
                          error_style errorStyle error_title error prompt_title prompt]
          @unmapped_attributes = attrs.reject do |k, _|
            sym = k.to_s.to_sym
            known_keys.include?(sym)
          end
        end

        def [](key)
          k = key.to_s.to_sym
          if respond_to?(k) && !%i[[] []= to_h to_xlsxrb].include?(k)
            public_send(k)
          else
            @unmapped_attributes[key]
          end
        end

        def []=(key, val)
          setter = :"#{key}="
          if respond_to?(setter)
            public_send(setter, val)
          else
            @unmapped_attributes[key] = val
          end
        end

        def to_h
          h = {
            type: @type,
            sqref: @sqref,
            formula1: @formula1,
            formula2: @formula2,
            operator: @operator,
            allow_blank: @allow_blank,
            show_input_message: @show_input_message,
            show_error_message: @show_error_message,
            show_drop_down: @show_drop_down,
            ime_mode: @ime_mode,
            error_title: @error_title,
            error: @error,
            prompt_title: @prompt_title,
            prompt: @prompt
          }.compact
          h.merge!(@unmapped_attributes) if @unmapped_attributes && !@unmapped_attributes.empty?
          h
        end

        def to_xlsxrb
          h = {
            type: ValueConversion.symbol(@type),
            sqref: @sqref,
            formula1: @formula1,
            formula2: @formula2,
            operator: ValueConversion.symbol(@operator),
            allow_blank: ValueConversion.flag(@allow_blank),
            show_input_message: ValueConversion.flag(@show_input_message),
            show_error_message: ValueConversion.flag(@show_error_message),
            hide_drop_down: ValueConversion.flag(@show_drop_down),
            ime_mode: ValueConversion.symbol(@ime_mode),
            error_style: ValueConversion.symbol(@error_style),
            error_title: @error_title,
            error: @error,
            prompt_title: @prompt_title,
            prompt: @prompt
          }.compact
          h.merge!(@unmapped_attributes) if @unmapped_attributes && !@unmapped_attributes.empty?
          h
        end
      end
    end
  end
end
