# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionTabColor03 < Minitest::Test
  def setup
    setup_dir_var
  end

  def test_tab_color03
    @xlsx = 'tab_color03.xlsx'
    workbook    = WriteXLSX.new(@io)
    worksheet   = workbook.add_worksheet

    worksheet.set_portrait
    worksheet.vertical_dpi = 200

    worksheet.fit_to_pages(1, 1)
    worksheet.outline_settings(1, 0, 1, 0)

    worksheet.write('A1', 'Foo')
    worksheet.tab_color = 'red'

    workbook.close
    compare_for_regression
  end
end
