# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'write_xlsx/package/xml_writer_simple'
require 'write_xlsx/utility/xml_primitives'

module Writexlsx
  module Package
    class SharedStrings
      include Writexlsx::Utility::XmlPrimitives

      PRESERVE_SPACE_ATTRIBUTES = ['xml:space', 'preserve'].freeze

      attr_reader :strings

      def initialize
        @writer        = Package::XMLWriterSimple.new
        @strings       = [] # string table
        @strings_index = {} # string table index
        @rich_strings_index = {} # rich string table index
        @rich_indexes = {} # indexes of rich strings
        @count         = 0 # count
        @str_unique    = 0
      end

      #
      # Rich strings are stored as ready-made XML and written without escaping,
      # so they are kept apart from plain strings, even ones with the same content.
      #
      def index(string, params = {})
        add(string, params[:rich]) unless params[:only_query]
        strings_index(params[:rich])[string]
      end

      def add(string, rich = false)
        table = strings_index(rich)
        unless table[string]
          str = string.frozen? ? string : string.freeze
          @strings << str
          @str_unique += 1
          table[str] = @strings.size - 1
          @rich_indexes[table[str]] = true if rich
        end
        @count += 1
      end

      def string(index)
        @strings[index]
      end

      def rich_string?(index)
        @rich_indexes.key?(index)
      end

      def empty?
        @strings.empty?
      end

      def set_xml_writer(filename)
        @writer.set_xml_writer(filename)
      end

      def assemble_xml_file
        write_xml_declaration do
          # Write the sst table.
          write_sst { write_sst_strings }
        end
      end

      private

      def strings_index(rich)
        rich ? @rich_strings_index : @strings_index
      end

      #
      # Write the <sst> element.
      #
      def write_sst(&block)
        schema       = 'http://schemas.openxmlformats.org'

        attributes =
          [
            ['xmlns',       schema + '/spreadsheetml/2006/main'],
            ['count',       total_count],
            ['uniqueCount', unique_count]
          ]

        @writer.tag_elements('sst', attributes, &block)
      end

      #
      # Write the sst string elements.
      #
      def write_sst_strings
        @strings.each_with_index { |string, index| write_si(string, rich_string?(index)) }
      end

      #
      # Write the <si> element.
      #
      def write_si(string, rich = false)
        attributes = []

        # Excel escapes control characters with _xHHHH_ and also escapes any
        # literal strings of that type by encoding the leading underscore. So
        # "\0" -> _x0000_ and "_x0000_" -> _x005F_x0000_.
        # The following substitutions deal with those cases.

        # Escape the escape.
        string = string.gsub(/(_x[0-9a-fA-F]{4}_)/, '_x005F\1')

        # Convert control character to the _xHHHH_ escape.
        string = string.gsub(/[\x00-\x08\x0B-\x1F]/) do |char|
          sprintf("_x%04X_", char.ord)
        end

        # Convert character to \xC2\xxx or \xC3\xxx
        string = add_c2_c3(string) if string.bytesize == 1 && 0x80 <= string.ord && string.ord <= 0xFF

        # Add attribute to preserve leading or trailing whitespace.
        attributes << PRESERVE_SPACE_ATTRIBUTES if string =~ /\A\s|\s\Z/

        # Write any rich strings without further tags.
        if rich
          @writer.si_rich_element(string)
        else
          @writer.si_element(string, attributes)
        end
      end

      def add_c2_c3(string)
        num = string.ord
        if 0x80 <= num && num < 0xC0
          0xC2.chr + num.chr
        else
          0xC3.chr + (num - 0x40).chr
        end
      end

      def total_count
        @count
      end

      def unique_count
        @str_unique
      end
    end
  end
end
