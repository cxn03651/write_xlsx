# frozen_string_literal: true

require 'minitest/autorun'
require 'write_xlsx/image_property'

class TestImageProperty < Minitest::Test
  IMAGE_DIR = File.expand_path('../regression/images', __dir__)

  def test_png_32x32
    assert_image_properties('red.png', 'png', 32, 32)
  end

  def test_png_64x20
    assert_image_properties('red_64x20.png', 'png', 64, 20)
  end

  def test_top_down_bmp_32x32
    assert_image_properties(
      'red_topdown_32x32.bmp', 'bmp', 32, 32
    )
  end

  def test_top_down_bmp_20x12
    assert_image_properties(
      'red_topdown_20x12.bmp', 'bmp', 20, 12
    )
  end

  def test_gif_with_large_dimensions
    assert_image_properties(
      'black_40000x45000.gif', 'gif', 40_000, 45_000
    )
  end

  private

  def assert_image_properties(filename, type, width, height)
    path = File.join(IMAGE_DIR, filename)
    image = Writexlsx::ImageProperty.new(path)

    assert_equal type, image.type
    assert_equal width, image.width
    assert_equal height, image.height
    assert_equal 96, image.x_dpi
    assert_equal 96, image.y_dpi
  end
end
