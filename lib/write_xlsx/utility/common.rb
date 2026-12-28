# -*- coding: utf-8 -*-
# frozen_string_literal: true

module Writexlsx
  module Utility
    module Common
      PERL_TRUE_VALUES   = [false, nil, 0, "0", "", [], {}].freeze

      #
      # return perl's boolean result
      #
      def ptrue?(value)
        !PERL_TRUE_VALUES.include?(value)
      end

      def check_parameter(params, valid_keys, method)
        invalids = params.keys - valid_keys
        unless invalids.empty?
          raise WriteXLSXOptionParameterError,
                "Unknown parameter '#{invalids.join(", ")}' in #{method}."
        end
        true
      end

      def absolute_char(absolute)
        absolute ? '$' : ''
      end

      def float_to_str(float)
        return '' unless float

        if float == float.to_i
          float.to_i.to_s
        else
          float.to_s
        end
      end

      def put_deprecate_message(method)
        warn("Warning: calling deprecated method #{method}. This method will be removed in a future release.")
      end

      #
      # Return the length of a string in UTF-16 code units.
      #
      def utf16_length(string)
        return string.bytesize if string.ascii_only?

        string.encode(Encoding::UTF_16LE).bytesize / 2
      end

      #
      # Truncate a string to the specified number of UTF-16
      # code units without splitting a Unicode character.
      #
      def utf16_truncate(string, max_length)
        return string[0, max_length] if string.ascii_only? &&
                                        string.length > max_length

        return string if string.length <= max_length / 2 ||
                         utf16_length(string) <= max_length

        length = 0
        index = 0

        string.each_char do |char|
          length += utf16_length(char)
          break if length > max_length

          index += 1
        end

        string[0, index]
      end

      #
      # Check for characters that Excel does not allow in
      # defined names and table names.
      #
      def invalid_name_chars?(name)
        return true if name.nil? || name.empty?

        invalid = %r{[ !"\#$%&'()*+,\-/:;<=>@\[\]\^`{|}~\x00-\x1f\u007f-\u009f]}u

        name.match?(invalid) || name.match?(/\A[\p{Nd}.?]/u)
      end
    end
  end
end
