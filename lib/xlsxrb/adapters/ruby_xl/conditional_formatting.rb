# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Adapters
    module RubyXL
      # Lightweight wrapper for conditional formatting providing both RubyXL object-style access
      # (.sqref, .type) and Hash-style access ([:sqref], [:type]).
      class ConditionalFormatting
        attr_accessor :sqref, :type, :operator, :formula, :priority, :stop_if_true,
                      :style_index, :format_id, :dxf_id, :rules, :above_average, :bottom,
                      :equal_average, :percent, :rank, :std_dev, :text, :time_period,
                      :color_scale, :data_bar, :icon_set, :dxf, :unmapped_attributes

        def initialize(attributes = {})
          attrs = attributes.is_a?(Hash) ? attributes : attributes.to_h
          read = lambda do |*names|
            key = names.flat_map { |name| [name, name.to_s] }.find { |name| !attrs[name].nil? }
            attrs[key] if key
          end
          @sqref = read.call(:sqref)
          @type = read.call(:type)
          @operator = read.call(:operator)
          @formula = read.call(:formula, :formulas)
          @priority = read.call(:priority)
          @stop_if_true = read.call(:stop_if_true)
          @style_index = read.call(:style_index)
          @format_id = read.call(:format_id, :dxf_id, :differential_format_id)
          @dxf_id = @format_id
          @rules = read.call(:rules)
          @above_average = read.call(:above_average)
          @bottom = read.call(:bottom)
          @equal_average = read.call(:equal_average)
          @percent = read.call(:percent)
          @rank = read.call(:rank)
          @std_dev = read.call(:std_dev, :standard_deviation)
          @text = read.call(:text)
          @time_period = read.call(:time_period)
          @color_scale = read.call(:color_scale)
          @data_bar = read.call(:data_bar)
          @icon_set = read.call(:icon_set)
          @dxf = read.call(:dxf)
          known_keys = %i[
            sqref type operator formula formulas priority stop_if_true style_index format_id dxf_id differential_format_id rules
            above_average bottom equal_average percent rank std_dev standard_deviation text time_period
            color_scale data_bar icon_set dxf
          ]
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
            sqref: @sqref,
            type: @type,
            operator: @operator,
            formula: @formula,
            priority: @priority,
            stop_if_true: @stop_if_true,
            style_index: @style_index,
            format_id: @format_id,
            dxf_id: @dxf_id,
            rules: @rules,
            above_average: @above_average,
            bottom: @bottom,
            equal_average: @equal_average,
            percent: @percent,
            rank: @rank,
            std_dev: @std_dev,
            text: @text,
            time_period: @time_period,
            color_scale: @color_scale,
            data_bar: @data_bar,
            icon_set: @icon_set,
            dxf: @dxf
          }.compact
          h.merge!(@unmapped_attributes) if @unmapped_attributes && !@unmapped_attributes.empty?
          h
        end

        def to_xlsxrb
          h = {
            sqref: @sqref,
            type: ValueConversion.symbol(@type),
            operator: ValueConversion.symbol(@operator),
            formulas: @formula ? Array(@formula) : nil,
            priority: @priority,
            stop_if_true: ValueConversion.flag(@stop_if_true),
            differential_format_id: @dxf_id,
            above_average: ValueConversion.flag(@above_average),
            bottom: ValueConversion.flag(@bottom),
            equal_average: ValueConversion.flag(@equal_average),
            percent: ValueConversion.flag(@percent),
            rank: @rank,
            standard_deviation: @std_dev,
            text: @text,
            time_period: ValueConversion.symbol(@time_period),
            color_scale: @color_scale,
            data_bar: @data_bar,
            icon_set: @icon_set
          }.compact
          h.merge!(@unmapped_attributes) if @unmapped_attributes && !@unmapped_attributes.empty?
          h
        end
      end
    end
  end
end
