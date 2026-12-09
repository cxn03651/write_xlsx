# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx'

class TestOptimization < Minitest::Test
  def test_off_by_default
    workbook = WriteXLSX.new(StringIO.new)

    refute_predicate(workbook, :optimization?)
  end

  def test_constructor_option
    assert_predicate(WriteXLSX.new(StringIO.new, optimization: true), :optimization?)
    assert_predicate(WriteXLSX.new(StringIO.new, optimization: 1), :optimization?)
    refute_predicate(WriteXLSX.new(StringIO.new, optimization: false), :optimization?)
    refute_predicate(WriteXLSX.new(StringIO.new, optimization: 0), :optimization?)
  end

  def test_set_optimization
    workbook = WriteXLSX.new(StringIO.new)
    workbook.set_optimization

    assert_predicate(workbook, :optimization?)

    workbook.set_optimization(false)

    refute_predicate(workbook, :optimization?)
  end

  def test_set_optimization_after_add_worksheet
    workbook = WriteXLSX.new(StringIO.new)
    workbook.add_worksheet

    assert_raises(RuntimeError) { workbook.set_optimization }
  end

  def test_only_the_current_row_is_kept_in_memory
    workbook  = WriteXLSX.new(StringIO.new, optimization: true)
    worksheet = workbook.add_worksheet

    cell_data_store = worksheet.instance_variable_get(:@cell_data_store)
    worksheet.write('A1', 'Foo')
    worksheet.write('A2', 'Bar')
    worksheet.write('B2', 123)

    # The written row is released, the store itself is reused.
    assert_same(cell_data_store, worksheet.instance_variable_get(:@cell_data_store))
    assert_nil(cell_data_store[0])
    refute_nil(cell_data_store[1])
    assert_equal([1], cell_data_store.each_row.map { |row_num, _row_data| row_num })
    assert_empty(workbook.shared_strings)

    workbook.close
  end

  def test_writes_to_already_written_rows_are_ignored
    workbook  = WriteXLSX.new(StringIO.new, optimization: true)
    worksheet = workbook.add_worksheet

    worksheet.write('A2', 'Foo')

    assert_equal(-2, worksheet.write_comment('A1', 'Some text'))
    assert_equal(-2, worksheet.set_row(0, 30))
    assert_equal(-2, worksheet.merge_range('A1:B1', 'Merged', workbook.add_format))

    workbook.close
  end

  def test_add_table_is_not_supported
    workbook  = WriteXLSX.new(StringIO.new, optimization: true)
    worksheet = workbook.add_worksheet

    # Kernel#warn prints nothing when warnings are disabled, e.g. with ruby -W0.
    verbose = $VERBOSE
    $VERBOSE = false
    _, err = capture_io do
      assert_equal(-1, worksheet.add_table('B3:F7'))
    end

    assert_match(/add_table\(\) isn't supported/, err)

    workbook.close
  ensure
    $VERBOSE = verbose
  end

  def test_chartsheet_is_not_optimized
    workbook   = WriteXLSX.new(StringIO.new, optimization: true)
    chartsheet = workbook.add_chart(type: 'column')

    refute_predicate(chartsheet, :optimization?)
    assert_nil(chartsheet.instance_variable_get(:@cell_data_file))

    workbook.close
  end

  def test_temporary_file_is_removed_after_close
    workbook  = WriteXLSX.new(StringIO.new, optimization: true)
    worksheet = workbook.add_worksheet
    worksheet.write('A1', 'Foo')
    path = worksheet.instance_variable_get(:@cell_data_file).path

    assert_path_exists(path)

    workbook.close

    refute_path_exists(path)
  end

  def test_temporary_file_is_created_in_the_work_dir_of_the_workbook
    Dir.mktmpdir do |tempdir|
      workbook  = WriteXLSX.new(StringIO.new, optimization: true, tempdir: tempdir)
      worksheet = workbook.add_worksheet
      path      = worksheet.instance_variable_get(:@cell_data_file).path

      assert_equal(workbook.work_dir, File.dirname(path))
      assert_equal(tempdir, File.dirname(workbook.work_dir))

      workbook.close

      assert_empty(Dir.children(tempdir))
    end
  end

  def test_workbooks_sharing_a_tempdir_keep_their_rows_apart
    Dir.mktmpdir do |tempdir|
      output_a   = StringIO.new
      output_b   = StringIO.new
      workbook_a = WriteXLSX.new(output_a, optimization: true, tempdir: tempdir)
      workbook_b = WriteXLSX.new(output_b, optimization: true, tempdir: tempdir)

      workbook_a.add_worksheet.write('A1', 'Workbook A')
      worksheet_b = workbook_b.add_worksheet
      worksheet_b.write('A1', 'Only in workbook B')
      worksheet_b.write('A2', 'Flushes row 1')

      workbook_a.close

      assert_equal(['Workbook A'], inline_strings(output_a))

      workbook_b.close

      assert_equal(['Only in workbook B', 'Flushes row 1'], inline_strings(output_b))
      assert_empty(Dir.children(tempdir))
    end
  end

  def test_set_tempdir_after_add_worksheet
    workbook = WriteXLSX.new(StringIO.new, optimization: true)
    workbook.add_worksheet

    assert_raises(RuntimeError) { workbook.set_tempdir(Dir.tmpdir) }

    workbook.close
  end

  private

  def inline_strings(output)
    Zip::File.open_buffer(output.string) do |zip|
      assert_equal(['xl/worksheets/sheet1.xml'], zip.entries.map(&:name).grep(%r{\Axl/worksheets/}))
      assert_empty(zip.entries.map(&:name).grep(/write_xlsx/))

      return zip.read('xl/worksheets/sheet1.xml').scan(%r{<is><t>(.*?)</t></is>}).flatten
    end
  end
end
