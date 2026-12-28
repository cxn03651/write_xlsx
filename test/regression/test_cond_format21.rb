# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionCondFormat21 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true)
  end

  def test_cond_format21
    @xlsx = 'cond_format21.xlsx'
    workbook  = WriteXLSX.new(@io)
    worksheet = workbook.add_worksheet
    worksheet.set_paper(9)

    worksheet.write('A1', 10)
    worksheet.write('A2', 20)
    worksheet.write('A3', 30)
    worksheet.write('A4', 40)

    worksheet.conditional_formatting(
      'A1',
      {
        type:     'cell',
        criteria: '>',
        value:    1
      }
    )

    worksheet.conditional_formatting(
      'A4',
      {
        type:     'cell',
        criteria: '>',
        value:    4
      }
    )

    workbook.close
    compare_for_regression(
      nil,
      { 'xl/workbook.xml' => ['<workbookView'] }
    )
  end
end
