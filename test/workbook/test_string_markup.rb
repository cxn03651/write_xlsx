# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx'
require 'rexml/document'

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

  def test_rich_string_in_a_table_cell
    output = build(optimization: false) do |worksheet, bold|
      worksheet.add_table('A1:B2', data: [[nil, 85]])
      worksheet.write_rich_string('A2', bold, 'Smith', ', Emma')
    end

    Zip::File.open_buffer(output) do |zip|
      table = REXML::Document.new(zip.read('xl/tables/table1.xml'))
      sheet = REXML::Document.new(zip.read('xl/worksheets/sheet1.xml'))
      strings = REXML::Document.new(zip.read('xl/sharedStrings.xml'))
      index = Integer(sheet.elements["//c[@r='A2'][@t='s']/v"].text, 10)
      name = strings.get_elements('sst/si').fetch(index)
      bold_text = name.get_elements("r[rPr/b[not(@val) or @val='1' or @val='true']]/t")
      score = sheet.elements["//c[@r='B2']"]

      assert_equal('A1:B2', table.root.attributes['ref'])
      assert_equal(['Smith', ', Emma'], name.get_elements('r/t').map(&:text))
      assert_equal(['Smith'], bold_text.map(&:text))
      assert_includes([nil, 'n'], score.attributes['t'])
      assert_equal('85', score.elements['v'].text)
    end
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
