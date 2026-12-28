# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionTable36 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true) if @tempfile
  end

  def test_table37
    @xlsx = 'table37.xlsx'
    workbook  = WriteXLSX.new(@io)
    worksheet = workbook.add_worksheet
    chart     = workbook.add_chart(type: 'column', embedded: 1)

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

    # For testing, copy the randomly generated axis ids in the target xlsx file.
    chart.instance_variable_set(:@axis_ids, [88157568, 89138304])

    chart.add_series(
      name:       '=Sheet1!$B$1',
      categories: '=Sheet1!$A$2:$A$6',
      values:     '=Sheet1!$B$2:$B$6'
    )

    chart.set_title(none: 1)

    worksheet.insert_chart('E9', chart)

    # Add the table.
    worksheet.add_table('A1:B6')

    workbook.close
    compare_for_regression
  end
end
