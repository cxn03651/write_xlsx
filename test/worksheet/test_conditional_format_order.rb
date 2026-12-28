# frozen_string_literal: true

require 'minitest/autorun'
require 'tmpdir'
require 'zip'
require 'rexml/document'
require 'write_xlsx'

class TestConditionalFormatOrder < Minitest::Test
  def test_conditional_formats_follow_insertion_order
    assert_equal(
      [
        ['B1:B5', [1, 3]],
        ['A1:B5', [2]]
      ],
      conditional_format_order
    )
  end

  private

  def conditional_format_order
    Dir.mktmpdir do |dir|
      filename = File.join(dir, 'conditional_formats.xlsx')

      workbook = WriteXLSX.new(filename)
      worksheet = workbook.add_worksheet

      worksheet.conditional_formatting(
        'B1:B5', type: 'cell', criteria: '>', value: 5
      )

      worksheet.conditional_formatting(
        'A1:B5', type: 'cell', criteria: '>', value: 0
      )

      worksheet.conditional_formatting(
        'B1:B5', type: 'cell', criteria: '<', value: 3
      )

      workbook.close

      Zip::File.open(filename) do |zip|
        xml = zip.read('xl/worksheets/sheet1.xml')
        document = REXML::Document.new(xml)

        namespaces = {
          's' => 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        }

        REXML::XPath.match(
          document,
          '/s:worksheet/s:conditionalFormatting',
          namespaces
        ).map do |element|
          priorities = REXML::XPath.match(
            element, 's:cfRule', namespaces
          ).map { |rule| rule.attributes['priority'].to_i }

          [element.attributes['sqref'], priorities]
        end
      end
    end
  end
end
