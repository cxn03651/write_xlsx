# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionImage59 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true)
  end

  def test_image59
    @xlsx = 'image59.xlsx'
    workbook  = WriteXLSX.new(@io)
    worksheet = workbook.add_worksheet

    worksheet.insert_image('E9', 'test/regression/images/red_topdown_32x32.bmp')

    workbook.close
    compare_for_regression
  end
end
