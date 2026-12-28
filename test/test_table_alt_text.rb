# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'tmpdir'
require 'zip'
require 'rexml/document'

class TestTableAltText < Minitest::Test
  def test_title_only
    attributes = alt_text_attributes(title: 'Alt title')

    assert_equal({ 'altText' => 'Alt title' }, attributes)
  end

  def test_empty_alt_text
    assert_nil alt_text_attributes(title: '', description: '')
  end

  def test_no_alt_text
    assert_nil alt_text_attributes({})
  end

  def test_xml_special_characters
    title = 'Sales & Costs'
    description = 'Values < 100 and "estimated"'

    attributes = alt_text_attributes(
      title:       title,
      description: description
    )

    assert_equal(
      {
        'altText'        => title,
        'altTextSummary' => description
      },
      attributes
    )
  end

  def test_unicode_alt_text
    attributes = alt_text_attributes(
      title:       '市町村別人口',
      description: '年齢階級別の人口統計'
    )

    assert_equal(
      {
        'altText'        => '市町村別人口',
        'altTextSummary' => '年齢階級別の人口統計'
      },
      attributes
    )
  end

  private

  def alt_text_attributes(options)
    Dir.mktmpdir do |dir|
      filename = File.join(dir, 'table_alt_text.xlsx')

      workbook = WriteXLSX.new(filename)
      worksheet = workbook.add_worksheet
      worksheet.add_table('A1:B3', options)
      workbook.close

      Zip::File.open(filename) do |zip|
        xml = zip.read('xl/tables/table1.xml')
        document = REXML::Document.new(xml)

        namespaces = {
          's'   => 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
          'x14' => 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
        }

        element = REXML::XPath.first(
          document,
          '/s:table/s:extLst/s:ext/x14:table',
          namespaces
        )

        next nil unless element

        element.attributes.each_attribute.to_h do |attribute|
          [attribute.name, attribute.value]
        end
      end
    end
  end
end
