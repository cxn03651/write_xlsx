# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionBackground08 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true)
  end

  def test_background08
    @xlsx = 'background08.xlsx'
    workbook  = WriteXLSX.new(@io)
    worksheet = workbook.add_worksheet

    # Use different images for the worksheet image and the background, to
    # check that each one is linked to the correct image file.
    worksheet.insert_image('E9', 'test/regression/images/red.png')
    worksheet.set_background('test/regression/images/logo.jpg')

    workbook.close
    compare_for_regression(
      [],
      'xl/worksheets/sheet1.xml' => ['<pageSetup']
    )
  end
end
