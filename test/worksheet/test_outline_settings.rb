# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx'
require 'stringio'

class TestOutlineSettings < Minitest::Test
  def setup
    @workbook = WriteXLSX.new(StringIO.new)
    @worksheet = @workbook.add_worksheet('')
  end

  def test_default_settings_keep_outline_symbols_visible
    @worksheet.outline_settings

    assert_equal('<sheetView workbookViewId="0"/>', sheet_view)
    assert_equal('<sheetPr><outlinePr/></sheetPr>', sheet_pr)
  end

  def test_symbols_above_and_left_keep_outline_symbols_visible
    @worksheet.outline_settings(1, 0, 0, 0)

    assert_equal('<sheetView workbookViewId="0"/>', sheet_view)
    assert_equal('<sheetPr><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr>', sheet_pr)
  end

  def test_auto_style
    @worksheet.outline_settings(1, 1, 1, 1)

    assert_equal('<sheetView workbookViewId="0"/>', sheet_view)
    assert_equal('<sheetPr><outlinePr applyStyles="1"/></sheetPr>', sheet_pr)
  end

  def test_hidden_outline_symbols
    @worksheet.outline_settings(0)

    assert_equal('<sheetView showOutlineSymbols="0" workbookViewId="0"/>', sheet_view)
    assert_equal('<sheetPr><outlinePr showOutlineSymbols="0"/></sheetPr>', sheet_pr)
  end

  private

  def sheet_view
    xml_of(:write_sheet_view)
  end

  def sheet_pr
    xml_of(:write_sheet_pr)
  end

  def xml_of(method)
    writer = @worksheet.instance_variable_get(:@writer)
    before = writer.string.size
    @worksheet.__send__(method)
    writer.string[before..-1]
  end
end
