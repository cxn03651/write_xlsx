# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'tmpdir'
require 'zip'

class TestUtf16Strings < Minitest::Test
  def test_write_string_in_default_mode
    check_write_string(false)
  end

  def test_write_string_in_optimization_mode
    check_write_string(true)
  end

  private

  def check_write_string(optimization)
    string = '😀' * 16_384
    expected = '😀' * 16_383

    Dir.mktmpdir do |dir|
      filename = File.join(dir, 'utf16.xlsx')

      workbook = WriteXLSX.new(
        filename,
        optimization: optimization
      )

      worksheet = workbook.add_worksheet
      worksheet.write_string('A1', string)

      workbook.close

      path = if optimization
               'xl/worksheets/sheet1.xml'
             else
               'xl/sharedStrings.xml'
             end

      Zip::File.open(filename) do |zip|
        xml = zip.read(path).force_encoding(Encoding::UTF_8)

        assert_predicate xml, :valid_encoding?
        assert_includes xml, "<t>#{expected}</t>"
        refute_includes xml, string
      end
    end
  end
end
