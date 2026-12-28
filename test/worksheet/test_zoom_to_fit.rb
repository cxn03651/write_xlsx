# -*- coding: utf-8 -*-

require 'helper'

class TestZoomToFit < Minitest::Test
  def setup
    @workbook = WriteXLSX.new(StringIO.new(''.dup))
  end

  def test_chartsheet_zoom_to_fit
    chart = @workbook.add_chart(type: 'bar')
    chart.set_zoom_to_fit

    assert_includes sheet_view_xml(chart), 'zoomToFit="1"'
  end

  def test_chartsheet_default_zoom
    chart = @workbook.add_chart(type: 'bar')

    refute_includes sheet_view_xml(chart), 'zoomToFit='
  end

  def test_worksheet_zoom_to_fit_has_no_effect
    worksheet = @workbook.add_worksheet
    worksheet.set_zoom_to_fit

    refute_includes sheet_view_xml(worksheet), 'zoomToFit='
  end

  private

  def sheet_view_xml(sheet)
    sheet.__send__(:write_sheet_view)
    sheet.instance_variable_get(:@writer).string
  end
end
