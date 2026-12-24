# -*- coding: utf-8 -*-

require 'helper'
require 'write_xlsx'
require 'stringio'

class MockObject
  attr_reader :col, :row, :x_offset, :y_offset, :scaled_width, :scaled_height, :anchor

  def initialize(col, row, x_offset, y_offset, scaled_width, scaled_height, anchor = nil)
    @col           = col
    @row           = row
    @x_offset      = x_offset
    @y_offset      = y_offset
    @scaled_width  = scaled_width
    @scaled_height = scaled_height
    @anchor        = anchor
  end
end

class TestPositionObject < Minitest::Test
  def setup
    @workbook = WriteXLSX.new(StringIO.new)
    @worksheet = @workbook.add_worksheet('')
  end

  def test_position_object_emus_01
    params = MockObject.new(4, 8, 0, 0, 480, 288)
    result = @worksheet.__send__("position_object_emus", params)
    expected = [4, 8, 0, 0, 11, 22, 304800, 76200, 2438400, 1524000]

    assert_equal(expected, result)
  end

  def test_position_object_emus_02
    @worksheet.set_column('L:L', 3.86)
    params = MockObject.new(4, 8, 0, 0, 480, 288)
    result = @worksheet.__send__("position_object_emus", params)
    expected = [4, 8, 0, 0, 12, 22, 0, 76200, 2438400, 1524000]

    assert_equal(expected, result)
  end

  def test_position_object_emus_03
    @worksheet.set_column('L:L', 3.86)
    @worksheet.set_row(22, 6)
    params = MockObject.new(4, 8, 0, 0, 480, 288)
    result = @worksheet.__send__("position_object_emus", params)
    expected = [4, 8, 0, 0, 12, 23, 0, 0, 2438400, 1524000]

    assert_equal(expected, result)
  end

  def test_position_object_emus_04
    params = MockObject.new(4, 8, 0, 0, 32, 32)
    result = @worksheet.__send__("position_object_emus", params)
    expected = [4, 8, 0, 0, 4, 9, 304800, 114300, 2438400, 1524000]

    assert_equal(expected, result)
  end

  def test_position_object_emus_05
    params = MockObject.new(4, 8, 2, 3, 72, 72)
    result = @worksheet.__send__("position_object_emus", params)
    expected = [4, 8, 19050, 28575, 5, 11, 95250, 142875, 2457450, 1552575]

    assert_equal(expected, result)
  end

  def test_position_object_emus_06
    params = MockObject.new(5, 1, 2, 3, 99, 69)
    result = @worksheet.__send__("position_object_emus", params)
    expected = [5, 1, 19050, 28575, 6, 4, 352425, 114300, 3067050, 219075]

    assert_equal(expected, result)
  end

  # x_abs and y_abs of an object, which is 64 pixels per column to the right and
  # 20 pixels per row down if no sizes have been set.
  def absolute_position(row, col, anchor = nil)
    @worksheet.position_object_pixels(col, row, 0, 0, 10, 10, anchor).last(2)
  end

  def test_absolute_position_follows_later_size_changes
    @worksheet.set_row(2, 30)
    @worksheet.set_column(1, 1, 10)

    assert_equal([331, 220], absolute_position(10, 5))

    @worksheet.set_row(4, 30)
    @worksheet.set_column(3, 3, 10)

    assert_equal([342, 240], absolute_position(10, 5))
    assert_equal([139, 80], absolute_position(3, 2))

    @worksheet.set_default_row(30)

    assert_equal([342, 400], absolute_position(10, 5))

    @worksheet.write(0, 0, 'a long text in the first column')
    @worksheet.autofit

    assert_operator(absolute_position(10, 5).first, :>, 342)
  end

  def test_absolute_position_of_hidden_rows_and_columns_depends_on_anchor
    @worksheet.set_row(2, 15, nil, 1)
    @worksheet.set_column(1, 1, 10, nil, 1)

    assert_equal([256, 180], absolute_position(10, 5, 2))
    assert_equal([331, 200], absolute_position(10, 5, 4))
    assert_equal([256, 180], absolute_position(10, 5, 2))
  end

  def test_absolute_positions_do_not_add_up_all_row_sizes_for_every_object
    calls = 0
    @worksheet.define_singleton_method(:size_row) do |*args|
      calls += 1
      super(*args)
    end

    1_000.times do |row|
      @worksheet.set_row(row, 30)

      assert_equal(40 * row, absolute_position(row, 0).last)
    end

    assert_operator(calls, :<, 10_000)
  end
end
