# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx'

class TestStringMarkup < Minitest::Test
  MARKUP = '<r><t>a</t></r></is></c><c r="B1"><f>1+1</f></c><c r="C1" t="inlineStr"><is><r><t>b</t></r>'
  SST_MARKUP = '<r><t>a</t></r></si><si><t>INJECTED</t></si><si><r><t>b</t></r>'
  MULTILINE_MARKUP = "first line\n#{MARKUP}\nlast line"

  def test_plain_string_that_looks_like_rich_markup_is_escaped_inline
    [MARKUP, MULTILINE_MARKUP].each do |string|
      sheet = sheet_xml(optimization: true) do |worksheet|
        worksheet.write_string(0, 0, string)
        worksheet.write_string(1, 0, 'second')
      end

      assert_equal(%w[A1 A2], cell_refs(sheet))
      refute_includes(sheet, '<f>')
      assert_includes(sheet, escape(string))
    end
  end

  def test_plain_string_that_looks_like_rich_markup_is_escaped_in_shared_strings
    [SST_MARKUP, MULTILINE_MARKUP].each do |string|
      sst = shared_strings_xml do |worksheet|
        worksheet.write_string(0, 0, string)
        worksheet.write_string(1, 0, 'second')
      end

      assert_equal(2, sst.scan('<si>').size)
      assert_includes(sst, 'uniqueCount="2"')
      assert_includes(sst, escape(string))
    end
  end

  def test_rich_string_is_written_as_rich_text_inline
    sheet = sheet_xml(optimization: true) { |worksheet, bold| worksheet.write_rich_string(0, 0, 'a', bold, 'b') }

    assert_match(%r{<c r="A1" t="inlineStr"><is><r><t>a</t></r><r><rPr><b/>.*?</rPr><t>b</t></r></is></c>}, sheet)
  end

  def test_rich_string_is_written_as_rich_text_in_shared_strings
    sst = shared_strings_xml { |worksheet, bold| worksheet.write_rich_string(0, 0, 'a', bold, 'b') }

    assert_match(%r{<si><r><t>a</t></r><r><rPr><b/>.*?</rPr><t>b</t></r></si>}, sst)
  end

  def test_plain_string_does_not_share_an_entry_with_identical_rich_markup
    rich_markup = shared_strings_xml { |worksheet, bold| worksheet.write_rich_string(0, 0, 'a', bold, 'b') }[%r{<si>(.*?)</si>}, 1]

    sst = shared_strings_xml do |worksheet, bold|
      worksheet.write_rich_string(0, 0, 'a', bold, 'b')
      worksheet.write_string(1, 0, rich_markup)
    end

    assert_equal(["<si>#{rich_markup}</si>", "<si><t>#{escape(rich_markup)}</t></si>"], sst.scan(%r{<si>.*?</si>}))
  end

  def test_updating_the_format_keeps_a_rich_string_rich
    [true, false].each do |optimization|
      output = build(optimization: optimization) do |worksheet, bold|
        worksheet.write_rich_string(0, 0, 'a', bold, 'b')
        worksheet.update_format_with_params(0, 0, italic: 1)
      end
      zip = Zip::File.open_buffer(output)
      xml = optimization ? zip.read('xl/worksheets/sheet1.xml') : zip.read('xl/sharedStrings.xml')

      assert_match(%r{<r><t>a</t></r><r><rPr><b/>}, xml)
      refute_includes(xml, '&lt;r&gt;')
    end
  end

  def test_updating_the_format_keeps_a_string_that_looks_like_a_formula_a_string
    [true, false].each do |optimization|
      sheet = sheet_xml(optimization: optimization) do |worksheet|
        worksheet.write_string(0, 0, '=1+1')
        worksheet.update_format_with_params(0, 0, italic: 1)
      end

      refute_includes(sheet, '<f>')
    end
  end

  private

  def build(optimization:)
    output = StringIO.new
    workbook = WriteXLSX.new(output, optimization: optimization)
    worksheet = workbook.add_worksheet
    yield worksheet, workbook.add_format(bold: 1)
    workbook.close
    output.string
  end

  def sheet_xml(optimization:, &block)
    Zip::File.open_buffer(build(optimization: optimization, &block)).read('xl/worksheets/sheet1.xml')
  end

  def shared_strings_xml(&block)
    Zip::File.open_buffer(build(optimization: false, &block)).read('xl/sharedStrings.xml')
  end

  def cell_refs(sheet)
    sheet.scan(/<c r="([A-Z]+\d+)"/).flatten
  end

  def escape(string)
    string.gsub('&', '&amp;').gsub('<', '&lt;').gsub('>', '&gt;')
  end
end
