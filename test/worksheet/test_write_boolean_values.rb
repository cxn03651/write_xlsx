# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx'
require 'stringio'

class TestWriteBooleanValues < Minitest::Test
  def setup
    @workbook = WriteXLSX.new(StringIO.new)
    @worksheet = @workbook.add_worksheet('')
  end

  def test_write
    @worksheet.write(0, 0, true)
    @worksheet.write(0, 1, false)
    @worksheet.write('C1', false)

    assert_equal('<c r="A1" t="b"><v>1</v></c>', cell_xml(0, 0))
    assert_equal('<c r="B1" t="b"><v>0</v></c>', cell_xml(0, 1))
    assert_equal('<c r="C1" t="b"><v>0</v></c>', cell_xml(0, 2))
  end

  def test_write_row_and_col
    @worksheet.write_row(0, 0, [1, false, nil, true])
    @worksheet.write_col(1, 0, [false, true])

    assert_equal('<c r="B1" t="b"><v>0</v></c>', cell_xml(0, 1))
    assert_nil(cell(0, 2))
    assert_equal('<c r="D1" t="b"><v>1</v></c>', cell_xml(0, 3))
    assert_equal('<c r="A2" t="b"><v>0</v></c>', cell_xml(1, 0))
    assert_equal('<c r="A3" t="b"><v>1</v></c>', cell_xml(2, 0))
  end

  def test_table_data
    @worksheet.add_table(0, 0, 2, 1, data: [['a', false], ['b', true]])

    assert_equal('<c r="B2" t="b"><v>0</v></c>', cell_xml(1, 1))
    assert_equal('<c r="B3" t="b"><v>1</v></c>', cell_xml(2, 1))
  end

  def test_text_format_writes_a_string
    text = @workbook.add_format(num_format: 49)
    @worksheet.write(0, 0, true, text)
    @worksheet.write(0, 1, false, text)

    assert_equal('true', cell(0, 0).raw_string)
    assert_equal('false', cell(0, 1).raw_string)
  end

  def test_write_string_writes_the_text
    @worksheet.write_string(0, 0, true)
    @worksheet.write_string(0, 1, false)

    assert_equal('true', cell(0, 0).raw_string)
    assert_equal('false', cell(0, 1).raw_string)
  end

  def test_optimization_mode
    io        = StringIO.new
    workbook  = WriteXLSX.new(io, optimization: true)
    worksheet = workbook.add_worksheet
    worksheet.write_row(0, 0, [true, false])
    worksheet.write(1, 0, false)
    workbook.close

    xml = Zip::File.open_buffer(io.string).read('xl/worksheets/sheet1.xml')

    assert_includes(xml, '<c r="A1" t="b"><v>1</v></c><c r="B1" t="b"><v>0</v></c>')
    assert_includes(xml, '<c r="A2" t="b"><v>0</v></c>')
  end

  def test_update_format_keeps_the_boolean
    @worksheet.write_row(0, 0, [true, false])
    @worksheet.update_range_format_with_params(0, 0, 0, 1, bold: 1)

    assert_equal('<c r="A1" s="1" t="b"><v>1</v></c>', cell_xml(0, 0))
    assert_equal('<c r="B1" s="1" t="b"><v>0</v></c>', cell_xml(0, 1))
  end

  private

  def cell(row, col)
    row_data = @worksheet.instance_variable_get(:@cell_data_store)[row]
    row_data && row_data[col]
  end

  def cell_xml(row, col)
    writer = @worksheet.instance_variable_get(:@writer)
    before = writer.string.size
    cell(row, col).write_cell(@worksheet, row, row, col)
    writer.string[before..-1]
  end
end
