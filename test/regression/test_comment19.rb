# -*- coding: utf-8 -*-

require 'helper'

class TestRegressionComment19 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true)
  end

  def test_comment19
    @xlsx = 'comment19.xlsx'
    workbook  = WriteXLSX.new(@io)
    worksheet = workbook.add_worksheet

    # Test author names in non-alphabetical order.
    worksheet.write_comment(0, 0, 'Some text', author: 'John')
    worksheet.write_comment(1, 0, 'Some text', author: 'Zed')
    worksheet.write_comment(2, 0, 'Some text', author: 'Alice')
    worksheet.write_comment(3, 0, 'Some text')

    # Set the author to match the target XLSX file.
    worksheet.comments_author = 'John'

    workbook.close
    compare_for_regression
  end
end
