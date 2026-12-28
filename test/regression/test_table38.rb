# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionTable36 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true) if @tempfile
  end

  def test_table38
    @xlsx = 'table38.xlsx'
    workbook  = WriteXLSX.new(@io)
    worksheet = workbook.add_worksheet

    worksheet.write(1, 0, 1)
    worksheet.write(2, 0, 2)
    worksheet.write(3, 0, 3)
    worksheet.write(4, 0, 4)
    worksheet.write(5, 0, 5)

    worksheet.write(1, 1, 10)
    worksheet.write(2, 1, 15)
    worksheet.write(3, 1, 20)
    worksheet.write(4, 1, 10)
    worksheet.write(5, 1, 15)

    # Set the column width to match the target worksheet.
    worksheet.set_column('A:B', 10.288)

    # Add the table.
    worksheet.add_table(
      'A1:B6',
      {
        description: 'Alt text',
        title:       'Alt title'
      }
    )

    workbook.close
    compare_for_regression
  end
end
