# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionCondFormat23 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true)
  end

  def test_cond_format23
    @xlsx = 'cond_format23.xlsx'
    workbook  = WriteXLSX.new(@io)
    worksheet = workbook.add_worksheet

    # We manually set the indices to get the same order as the target file.
    format1 = workbook.add_format(bg_color: '#FF0000', dxf_index: 2)
    format2 = workbook.add_format(bg_color: '#0000FF', dxf_index: 0)
    format3 = workbook.add_format(bg_color: '#008000', dxf_index: 1)

    (0..4).each do |row|
      worksheet.write(row, 0, 1)
      worksheet.write(row, 1, row)
    end

    worksheet.conditional_formatting(
      'A1:A5',
      {
        type:     'cell',
        format:   format1,
        criteria: '>',
        value:    5
      }
    )

    worksheet.conditional_formatting(
      'A1:B5',
      {
        type:     'cell',
        format:   format2,
        criteria: '>',
        value:    0
      }
    )

    worksheet.conditional_formatting(
      'A1:A5',
      {
        type:     'cell',
        format:   format3,
        criteria: '>',
        value:    0
      }
    )

    workbook.close
    compare_for_regression
  end
end
