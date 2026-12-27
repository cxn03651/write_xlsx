# -*- coding: utf-8 -*-

#
# Tests the output of Excel::Writer::XLSX against Excel generated files.
#
# Copyright 2000-2023, John McNamara, jmcnamara@cpan.org
#
# Conver to ruby by Hideo NAKAMURA, nakamura.hideo@gmail.com
#

require 'helper'

class TestRegressionEmbedImage14 < Minitest::Test
  def setup
    setup_dir_var
  end

  def teardown
    @tempfile.close(true)
  end

  def test_embed_image14
    @xlsx = 'embed_image14.xlsx'
    workbook   = WriteXLSX.new(@io)
    worksheet1 = workbook.add_worksheet
    worksheet2 = workbook.add_worksheet

    # An image on a worksheet before the embedded image shouldn't affect the
    # embedded image's cell metadata index or its image file.
    worksheet1.insert_image('E9', 'test/regression/images/red.png')

    worksheet2.embed_image(0, 0, 'test/regression/images/blue.png')

    workbook.close
    compare_for_regression
  end
end
