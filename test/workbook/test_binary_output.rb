# frozen_string_literal: true

require 'helper'
require 'write_xlsx'
require 'stringio'
require 'zip'

class TestBinaryOutput < Minitest::Test
  def test_stringio_output_is_binary
    [false, true].each do |optimization|
      io = StringIO.new

      workbook = WriteXLSX.new(io, optimization: optimization)
      worksheet = workbook.add_worksheet
      worksheet.write('A1', 'Hello')
      workbook.close

      assert_equal(Encoding::BINARY, io.string.encoding)
      assert_predicate(io.string, :valid_encoding?)

      Zip::File.open_buffer(io.string) do |zip|
        assert_includes(
          zip.read('xl/worksheets/sheet1.xml'),
          '<c r="A1"'
        )
      end
    end
  end
end
