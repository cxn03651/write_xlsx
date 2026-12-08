# frozen_string_literal: true

require 'helper'
require 'tmpdir'

class TestSharedStringsControlCharacters < Minitest::Test
  def test_mixed_control_characters_are_escaped_individually
    Dir.mktmpdir do |dir|
      path = File.join(dir, 'control_characters.xlsx')
      workbook = WriteXLSX.new(path)
      workbook.add_worksheet.write_string(0, 0, "a\rb\vc\x01d")
      workbook.close

      shared_strings = Zip::File.open(path) { |zip| zip.read('xl/sharedStrings.xml') }

      assert_includes(shared_strings, '<si><t>a_x000D_b_x000B_c_x0001_d</t></si>')
    end
  end
end
