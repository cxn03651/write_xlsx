# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx'
require 'stringio'

class TestNumFormatZero < Minitest::Test
  def test_num_format_0_is_written_as_built_in_format_1
    ['0', 0, '1', 1].each do |num_format|
      assert_includes(
        cell_xfs(num_format),
        '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
        num_format.inspect
      )
    end
  end

  def test_other_num_formats_with_zeros
    { 'General' => 0, '00' => 164, '0.0' => 164, '10' => 10 }.each do |num_format, index|
      assert_includes(cell_xfs(num_format), %(<xf numFmtId="#{index}" fontId="0"), num_format)
      refute_includes(cell_xfs(num_format), '<xf numFmtId="1" ', num_format)
    end
  end

  def test_num_format_0_in_a_conditional_format
    xml = styles_xml do |workbook, worksheet|
      worksheet.conditional_formatting(
        'A1',
        type:     'cell',
        criteria: '>',
        value:    5,
        format:   workbook.add_format(num_format: '0')
      )
    end

    assert_includes(xml, '<dxf><numFmt numFmtId="1" formatCode="0"/></dxf>')
  end

  private

  def cell_xfs(num_format)
    xml = styles_xml do |workbook, worksheet|
      worksheet.write(0, 0, 1234.5, workbook.add_format(num_format: num_format))
    end
    xml[%r{<cellXfs.*</cellXfs>}m]
  end

  def styles_xml
    io       = StringIO.new
    workbook = WriteXLSX.new(io)
    yield(workbook, workbook.add_worksheet)
    workbook.close

    Zip::File.open_buffer(io.string.b).read('xl/styles.xml').gsub(">\n<", '><')
  end
end
