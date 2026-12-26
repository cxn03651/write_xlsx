# frozen_string_literal: true

require 'minitest/autorun'
require 'write_xlsx/utility/date_time'

class Test1900LeapDay < Minitest::Test
  include Writexlsx::Utility::DateTime

  def date_1904?
    false
  end

  def test_1900_leap_day_adjustment
    dates = {
      '1900-02-27T12:00:00' => 58.5,
      '1900-02-28T00:00:00' => 59,
      '1900-02-28T06:00:00' => 59.25,
      '1900-02-28T12:00:00' => 59.5,
      '1900-02-28T18:00:00' => 59.75,
      '1900-02-29T00:00:00' => 60,
      '1900-02-29T12:00:00' => 60.5,
      '1900-03-01T00:00:00' => 61,
      '1900-03-01T12:00:00' => 61.5
    }

    dates.each do |date, expected|
      assert_equal(expected, convert_date_time(date), date)
    end
  end
end
