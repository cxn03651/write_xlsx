# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx/utility/common'

class TestUtf16 < Minitest::Test
  include Writexlsx::Utility::Common

  def test_utf16_length
    assert_equal 0, utf16_length('')
    assert_equal 3, utf16_length('abc')
    assert_equal 3, utf16_length('日本語')
    assert_equal 2, utf16_length('😀')
    assert_equal 2, utf16_length('𠮷')
    assert_equal 4, utf16_length('A😀B')
    assert_equal 4, utf16_length('𠮷野家')
    assert_equal 2, utf16_length("e\u0301")
  end

  def test_utf16_truncate_ascii
    assert_equal 'abc', utf16_truncate('abcde', 3)
  end

  def test_utf16_truncate_bmp
    assert_equal '日本', utf16_truncate('日本語', 2)
  end

  def test_utf16_truncate_supplementary_characters
    assert_equal '😀😀', utf16_truncate('😀😀😀', 4)
    assert_equal '😀😀', utf16_truncate('😀😀😀', 5)
    assert_equal '', utf16_truncate('😀', 1)
    assert_equal '😀', utf16_truncate('😀', 2)
  end

  def test_utf16_truncate_mixed_characters
    assert_equal 'A', utf16_truncate('A😀B', 2)
    assert_equal 'A😀', utf16_truncate('A😀B', 3)
    assert_equal 'A😀B', utf16_truncate('A😀B', 4)
  end

  def test_utf16_truncate_cell_limit
    assert_equal(
      ('😀' * 16_383) + 'a',
      utf16_truncate(('😀' * 16_383) + 'ab', 32_767)
    )

    assert_equal(
      '😀' * 16_383,
      utf16_truncate('😀' * 16_384, 32_767)
    )
  end

  def test_utf16_truncate_does_not_modify_input
    string = 'A😀B'

    assert_equal 'A😀', utf16_truncate(string, 3)
    assert_equal 'A😀B', string
  end

  def test_invalid_name_chars
    [
      nil, '', '1name', '.name', '?name',
      'a b', 'a/b', 'a:b', 'a-b',
      "a\nb", "a\tb", "a\u007F"
    ].each do |name|
      assert invalid_name_chars?(name), "Expected #{name.inspect} to be invalid"
    end
  end

  def test_valid_name_chars
    [
      'Name', '_Name', 'Name_1',
      'Name.1', '日本語', '😀',
      '𠮷野家', '😀name'
    ].each do |name|
      refute invalid_name_chars?(name), "Expected #{name.inspect} to be invalid"
    end
  end
end
