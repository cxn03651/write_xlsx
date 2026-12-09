# -*- coding: utf-8 -*-
# frozen_string_literal: true

require 'helper'
require 'write_xlsx'

class TestTempdir < Minitest::Test
  def test_default_tempdir_is_the_system_temp_dir
    workbook = WriteXLSX.new(StringIO.new)
    workbook.add_worksheet
    work_dir = workbook.work_dir

    assert_equal(File.expand_path(Dir.tmpdir), File.expand_path(File.dirname(work_dir)))

    workbook.close

    refute_path_exists(work_dir)
  end

  def test_other_files_in_the_tempdir_are_left_alone
    Dir.mktmpdir do |tempdir|
      other_file = File.join(tempdir, 'other.txt')
      File.write(other_file, 'other')
      output   = StringIO.new
      workbook = WriteXLSX.new(output, tempdir: tempdir)
      workbook.add_worksheet.write('A1', 'Foo')
      workbook.close

      entries = Zip::File.open_buffer(output.string).map(&:name)

      refute_includes(entries, 'other.txt')
      assert_equal(['other.txt'], Dir.children(tempdir))
    end
  end

  def test_tempdir_is_created_when_missing
    Dir.mktmpdir do |root|
      tempdir  = File.join(root, 'missing', 'tempdir')
      filename = File.join(root, 'test.xlsx')
      workbook = WriteXLSX.new(filename, tempdir: tempdir)
      workbook.add_worksheet.write('A1', 'Foo')
      workbook.close

      assert_path_exists(filename)
      assert_empty(Dir.children(tempdir))
    end
  end

  def test_set_tempdir_after_add_worksheet_without_optimization
    Dir.mktmpdir do |tempdir|
      workbook = WriteXLSX.new(StringIO.new)
      workbook.add_worksheet
      workbook.set_tempdir(tempdir)

      assert_equal(tempdir, File.dirname(workbook.work_dir))

      workbook.close
    end
  end

  def test_work_dir_is_removed_when_close_fails
    Dir.mktmpdir do |tempdir|
      workbook = WriteXLSX.new(StringIO.new, optimization: true, tempdir: tempdir)
      workbook.add_worksheet.write('A1', 'Foo')

      workbook.define_singleton_method(:prepare_metadata) { raise 'broken' }

      assert_raises(RuntimeError) { workbook.close }

      assert_empty(Dir.children(tempdir))
    end
  end

  def test_forked_process_leaves_the_work_dir_alone
    skip('fork is not supported') unless Process.respond_to?(:fork)

    Dir.mktmpdir do |tempdir|
      output   = StringIO.new
      workbook = WriteXLSX.new(output, optimization: true, tempdir: tempdir)
      workbook.add_worksheet.write('A1', 'Foo')

      # The child runs the inherited finalizers when it exits.
      Process.wait(fork { exit 0 })

      assert_path_exists(workbook.work_dir)

      workbook.add_worksheet.write('A1', 'Bar')
      workbook.close

      assert_equal(%w[xl/worksheets/sheet1.xml xl/worksheets/sheet2.xml],
                   Zip::File.open_buffer(output.string).map(&:name).grep(%r{\Axl/worksheets/}).sort)
    end
  end

  def test_relative_tempdir_survives_chdir
    Dir.mktmpdir do |root|
      Dir.chdir(root) do
        output = StringIO.new
        workbook = WriteXLSX.new(
          output, optimization: true, tempdir: './temp'
        )
        workbook.add_worksheet.write('A1', 'Test')

        work_dir = File.expand_path(workbook.work_dir)

        Dir.mkdir('another')
        Dir.chdir('another') { workbook.close }

        refute_path_exists(work_dir)
        assert_empty(Dir.children('temp'))

        Zip::File.open_buffer(output.string) do |zip|
          assert_includes(zip.read('xl/worksheets/sheet1.xml'), 'Test')
        end
      end
    end
  end
end
