# Changelog

All notable changes to write_xlsx will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/).
Historical release dates and version numbers are retained from the original Changes file.

## [Unreleased]

## [1.16.1] - 2026-12-31

### Fixed

- Ensure binary-mode output when writing workbooks to IO objects,
  fixing compatibility with rubyzip 3.10.2 when using `StringIO`.

- Fix `num_format: '0'` to use Excel's built-in integer
  display format instead of General, including in
  conditional formatting.
  Thanks to @conorbronsdon. ([#140](https://github.com/cxn03651/write_xlsx/pull/140))

## [1.16.0] - 2026-12-29

### Added

- Add the `set_zoom_to_fit()` method for chartsheets to automatically adjust the zoom
  level to fit the Excel window.
- Add the title and description options to `add_table()` to support alternative text for
  tables and improve accessibility.

### Changed

- Improve validation of defined names and table names, including Excel's 255-character
  limit.
- Add length checks for custom property names, data validation strings and hyperlink
  tooltips.
- Note: false is now written as an Excel boolean FALSE instead of a blank cell. Use nil
  for blank cells. Thanks to Claniel. (PR [#139](https://github.com/cxn03651/write_xlsx/pull/139), fixes [#125](https://github.com/cxn03651/write_xlsx/issues/125))

### Fixed

- Fix an issue where `start_page=` (set_start_page) had no effect unless another page
  setup option was specified.
- Fix an issue with top-down BMP images where a negative bitmap height was incorrectly
  interpreted as an unsigned integer.
- Fix conditional formatting rule priorities for repeated ranges by preserving the order
  in which ranges are added.
- Fix Excel string length checks to use UTF-16 code units, correctly handling emojis and
  other supplementary Unicode characters.
- Fix `write()` to correctly handle Ruby boolean values. This also applies to
  `write_row()`, `write_col()`, and table data.
- Preserve boolean cell types when updating cell formats and fix `write_string()` with
  boolean arguments.

## [1.15.8] - 2026-12-25

### Fixed

- Fix an issue where calling `outline_settings()` incorrectly hid the outline symbols
  regardless of the visible setting. Also fix the handling of 0 for the `auto_style`
  parameter. ([#124](https://github.com/cxn03651/write_xlsx/issues/124), [#138](https://github.com/cxn03651/write_xlsx/pull/138)) Thanks to @thekuddlekoala.

## [1.15.7] - 2026-12-24

### Changed

- Improve performance when positioning comments, images, charts, shapes and buttons by
  caching cumulative row and column offsets. ([#133](https://github.com/cxn03651/write_xlsx/issues/133), [#137](https://github.com/cxn03651/write_xlsx/pull/137)) Thanks to @vikashagarwal.

### Fixed

- Fix a NoMethodError in `set_column_pixels()` when numeric column indices are used on
  Ruby 3.2 and later.

## [1.15.6] - 2026-12-24

### Changed

- Improve performance when writing large numbers of hyperlinks by maintaining a running
  count instead of recounting all existing hyperlinks on each `write_url()` call. ([#132](https://github.com/cxn03651/write_xlsx/issues/132),
  [#136](https://github.com/cxn03651/write_xlsx/pull/136)) Thanks to @vikashagarwal.

## [1.15.5] - 2026-12-10

### Fixed

- Preserve the original string cell type when updating its format.

### Security

- Fix how plain text and rich text are distinguished when writing shared and inline
  strings. Plain text is now escaped consistently in both default and optimization
  modes. See
  [GHSA-j637-hm3c-vcc2](https://github.com/cxn03651/write_xlsx/security/advisories/GHSA-j637-hm3c-vcc2).

## [1.15.4] - 2026-12-09

### Changed

- Improve temporary directory cleanup, including failed close operations, garbage
  collection, forked processes, and changes to the current working directory.
- In optimization mode, `set_tempdir()` must now be called before adding the first
  worksheet. ([#135](https://github.com/cxn03651/write_xlsx/pull/135)) Thanks to @mgruner.

### Fixed

- Fix temporary file handling in optimization mode to respect the configured tempdir.
- Use a separate working directory for each workbook to prevent unintended inclusion or
  deletion of unrelated files. The configured tempdir itself is no longer removed when
  the workbook is closed.

## [1.15.3] - 2026-12-08

### Removed

- Remove the obsolete `Style/OneClassPerFile` setting from .rubocop.yml.

### Fixed

- Fix an issue where different control characters in the same shared string were all
  escaped using the code point of the first control character. ([#134](https://github.com/cxn03651/write_xlsx/issues/134))

## [1.15.2] - 2026-12-08

### Added

- Add an opt-in optimization mode to reduce memory usage when writing large XLSX files.
  Enable it with `WriteXLSX.new(path, optimization: true)` or call
  `workbook.set_optimization` before adding the first worksheet. In this mode, write
  data in ascending row order. Flushed rows cannot be modified, and `add_table` is
  unavailable. ([#130](https://github.com/cxn03651/write_xlsx/issues/130), [#131](https://github.com/cxn03651/write_xlsx/pull/131)) Thanks to @mgruner and @dai199.

## [1.15.1] - 2026-09-16

### Fixed

- fix multiline string formula misdetection

## [1.15.0] - 2026-03-20

### Added

- Add the option to position custom data labels in the same way that the data labels can
  be positioned for the entire series.
- Add border, fill, gradient and pattern formatting options for chart titles and also
  chart axis titles.

### Changed

- Added documentation for the Worksheet `autofit()` method.

### Fixed

- Fix failed match for range string in conditional format. Strings used in a cell
  equality must be quoted. In order to ensure this there is a check for
  non-range/non-numeric strings. However this test wasn't anchored properly and gave a
  false positive.
- Fixed an issue where `set_row()` with the default height of 15 was ignored if
  `set_default_row()` was also used.
- Fixed issue with 0 DPI in PNG images.

## [1.13.0] - 2026-03-12

### Fixed

- fix sheet name quoting with upstream Perl implementation.

## [1.12.3] - 2025-10-28

### Fixed

- fix compatibility with rubyzip 3.x

## [1.12.2] - 2025-09-08

### Changed

- Fix Update gemspec: require rubyzip ~> 2.4.0

## [1.12.1] - 2024-04-12

### Added

- Added support for embedding images into worksheets with worksheet `embed_image()`.
  This can be useful if you are building up a spreadsheet of products with a column of
  images for each product. Embedded images move with the cell so they can be used in
  worksheet tables or data ranges that will be sorted or filterd. This functionality is
  the equivalent of Excel's menu option to insert an image using the option to "Place in
  Cell" which is available in Excel 365 versions from 2023 onwards.
- Added support for Excel 365 `IMAGE()` future.
- Added trendline equation formatting for Charts.
- Added support for leader lines to all chart types.
- Added chart option to display `N/A` as empty cells.
- Add support for `invert_if_negative` color option in Charts.
- Added worksheet `very_hidden` method to hide a worksheet in a way that it can only be
  unhidden by VBA.

### Fixed

- Fixed indentation and alignment property mismatch.
- Fix issue where a horizontal alignment format was ignored if the indentation was also
  set.

## [1.11.2] - 2023-12-26

### Added

- Add support for custom table total functions.
- Add chart option to display N/A as empty cells.
- Add support for leader lines to all chart types.
- add `Worksheet#very_hidden` method.
- Add add trendline equation formatting for chart.

### Fixed

- Fix issue where header images in chartsheets weren't displayed.
- Fix issue where column formulas were overwritten by table data

## [1.11.1] - 2023-08-09

### Fixed

- Fixed issue [#110](https://github.com/cxn03651/write_xlsx/issues/110). Redefining costant Struct::ColInfo

## [1.11.0] - 2023-05-06

### Added

- Added support for simulated worksheet `autofit()`.
- Add `quote_prefix` format property.

### Changed

- Refactored internal column property handling to allow column ranges to be overridden
  (a common UX expectation).

### Fixed

- Fix for duplicate number formats. Issue #283(excel-write-xlsx)
- Add fix for worksheets with tables and background images.
- Replace/fix the worksheet protection password algorithm so that is works correctly for
  strings over 24 chars.

## [1.10.2] - 2023-02-16

### Changed

- Memory usage optimization.

### Fixed

- Fixed issue [#104](https://github.com/cxn03651/write_xlsx/issues/104). `Worksheet#write` Ruby 3.2 removed `Object#=~` making it impossible
  to write Date objects

## [1.10.1] - 2023-01-31

### Fixed

- Fixed PR [#99](https://github.com/cxn03651/write_xlsx/pull/99). Remove range `[1..]` style to work on Ruby 2.5.

## [1.10.0] - 2023-01-29

### Added

- Added support for new Excel 365 dynamic functions.

### Changed

- Ruby version 2.5.0 or later are required.

## [1.09.5] - 2023-01-18

### Fixed

- Fixed issue [#92](https://github.com/cxn03651/write_xlsx/issues/92). `Worksheet#write` raises with Time instance token.

## [1.09.4] - 2022-09-02

### Removed

- Remove zip-zip dependency.

### Fixed

- Fix: `Object#=~` is called on Integer; it always returns nil

## [1.09.3] - 2022-07-08

### Fixed

- Fixed issue [#47](https://github.com/cxn03651/write_xlsx/issues/47). Dealing with NAN

## [1.09.2] - 2022-02-14

### Fixed

- Fixed issue [#79](https://github.com/cxn03651/write_xlsx/issues/79). `Worksheet#write` calls the write_number when multi-line string has a
  line with only numbers.

## [1.09.1] - 2021-11-27

### Added

- Added `Worksheet#keep_leading_zeros` method to handle '001' as string in
  `Worksheet#write`, write_row, and write_col method.

## [1.09.0] - 2021-11-26

### Added

- Added support for background images in worksheets. See `set_background()`.
- Added support for GIF image files (and in Excel 365, animated GIF files).
- Added support for pixel sizing in `set_row()` and `set_column()` via new functions
  called `set_row_pixels()` and `set_column_pixels()`.

## [1.08.0] - 2021-11-19

### Added

- Added ability to add accessibility options "description" and "decorative" to images
  via `insert_image()`.
- Added the workbook `read_only_recommended()` method to set the Excel "Read-only
  Recommended" option that is available when saving a file.
- Added option to set a chart crossing to 'min' as well as the existing 'max' option.
  The 'min' option isn't available in the Excel interface but can be enabled via VBA.
- Added option to unprotect ranges in protected worksheets.
- Added `ignore_errors()` worksheet method to ignore Excel worksheet errors/warnings in
  user defined ranges.

### Changed

- Added check, and warning, for worksheet tables with no data row.  Either with or
  without a header row.

### Fixed

- Fixed issue where pattern formats without colours where given a default black fill
  colour.
- Fix issue where custom chart data labels didn't inherit the position for the data
  labels in the series.
- Fixed issue with relative url links in images.
- Fixed issue where headers/footers were restricted to 254 characters instead of 255.

## [1.07.0] - 2021-02-17

### Added

- Added support for Border, Fill, Pattern and Gradient formatting to chart data labels
  and chart custom data labels.

## [1.06.0] - 2021-02-15

### Fixed

- Fix for issue where array formulas weren't included in the output file for certain
  ranges/conditions.

## [1.05.0] - 2021-02-15

### Added

- Added support for custom data labels in charts.

### Removed

- Remove ruby-1.9.3 travil CI check.

## [1.04.0] - 2021-02-14

### Added

- Added support for "stacked" and "percent_stacked" Line charts.

### Fixed

- Fix for worksheet objects (charts and images) that are inserted with an offset that
  starts in a hidden cell.
- Removed error in `add_worksheet()` for sheet name "History" which is a reserved name
  in English version of Excel. However, this is an allowed worksheet name in some Excel
  variants so the warning has been turned into a documentation note instead.

## [1.03.0] - 2021-02-13

### Fixed

- Fix for duplicate images being copied to an Excel::Writer::XLSX file. Excel uses an
  optimization where it only stores one copy of a repeated/duplicate image in a
  workbook. WriteXLSX didn't do this which meant that the file size would increase when
  then was a large number of repeated images. This release fixes that issue and
  replicates Excel's behaviour.

## [1.02.0] - 2021-02-12

### Added

- Added support for hyperlinks in worksheet images.

### Changed

- Increased allowable url length from 255 to 2079 characters, as allowed in more recent
  versions of Excel.

## [1.01.0] - 2021-02-08

### Added

- Added support for stacked and East Asian vertical chart fonts.
- Added option to control positioning of charts or images when cells are resized.
- Added support for combining Pie/Doughnut charts.

### Fixed

- Fixed sizing of cell comment boxes when they cross columns/rows that have size changes
  that occur after the comment is written. Comments should now behave like other
  worksheet objects such as images and charts.
- Fix for structured reference in chart ranges.

## [1.00.0] - 2021-01-23

### Fixed

- Fixed issue where images that started in hidden rows/columns weren't placed correctly
  in the worksheet.

## [0.99.0] - 2021-01-08

### Added

- Added font and font_size parameters to `write_comment()`.
- Allow formulas in date field of `data_validation()`.
- Added top_left chart legend position.
- Added legend formatting options.
- Added `set_tab_ratio()` method to set the ratio between the worksheet tabs and the
  horizontal slider.
- Added worksheet `hide_row_col_headers()` method to turn off worksheet row and column
  headings.
- Add functionality to align chart category axis labels.

### Fixed

- Fix for issue with special characters in worksheet table functions.
- Fix handling of 'num_format': '0' in duplicate formats.

## 0.98.0 - 2021-01-03

### Fixed

- fixed for autofilter rule with blanks plus another filter.

## [0.97.0] - 2021-01-02

### Added

- Added Excel 2010 data bar features such as solid fills and control over the display of
  negative values.

### Changed

- Added default formatting for hyperlinks if none is specified. The format is the Excel
  hyperlink style so links change colour after they are clicked.

### Fixed

- Fixed missing plotarea formatting in pie/doughnut charts.

## 0.96.0 - 2020-12-31

### Added

- Added icon sets to conditional formatting.

## 0.95.0 - 2020-12-30

### Added

- Added workbook `set_size()` method.

## 0.94.0 - 2020-12-30

### Added

- Added font support to chart tables.

## 0.93.0 - 2020-12-30

### Added

- Added trendline properties: intercept, display_equation and display_r_squared.

## 0.92.0 - 2020-12-30

### Fixed

- Fix for insert_image issue when handling images with zero dpi.

## 0.91.0 - 2020-12-30

### Added

- Add `set_custom_property()` workbook method to set custom document properties.

## [0.90.0] - 2020-12-28

### Added

- Added `worksheet_by_name()` workbook method to retrieve a worksheet in a workbook by
  name.

### Fixed

- Fixed issue where internal file creation and modification dates where in the local
  timezone instead of UTC.
- Fixed issue with "external:" urls with space in sheetname.
- Fixed issue where Unicode full-width number strings were treated as numbers in
  `write()`.

## [0.89.0] - 2020-12-27

### Added

- Added `write_boolean()` worksheet method to write Excel boolean values.

## [0.88.0] - 2020-12-26

### Added

- Added transparency option to solid fills in chart areas.
- Added options to configure chart axis tick placement.

## [0.87.0] - 2020-12-26

### Added

- Added chart pattern and gradient fills.
- Added option to set chart tick interval.
- Added support for table header formatting and a fix for wrapped lines in the header.

### Changed

- Add checks for valid and non-duplicate worksheet table names.
- use minitest instead of test-unit

## [0.86.0] - 2020-11-01

### Added

- Added hyperlink_base document property.
- Added option to allow data validation input messages with the ‘any’ validate
  parameter.
- Added "stop if true" feature to conditional formatting.
- Added better support and documentation for html colours throughout the module.

### Changed

- Allow hyperlinks longer than 255 characters when the link and anchor are each less
  than or equal to 255 characters.

### Deprecated

- The use of the Excel97 colour palette is supported for backward compatibility but
  deprecated.

### Fixed

- Fix for images with negative offsets.

## [0.85.11] - 2020-10-23

### Added

- Added `Worksheet#update_range_format_with_params`

## [0.85.10] - 2020-10-23

### Fixed

- Fix frozen string litterals problems in `Format#set_align`

## [0.85.9] - 2020-09-07

### Changed

- apply pull-request [#59](https://github.com/cxn03651/write_xlsx/pull/59) and [#60](https://github.com/cxn03651/write_xlsx/pull/60)

## [0.85.8] - 2020-09-03

### Changed

- apply pull-request [#58](https://github.com/cxn03651/write_xlsx/pull/58) and [#52](https://github.com/cxn03651/write_xlsx/pull/52)

## [0.85.7] - 2019-06-20

### Changed

- apply pull-request [#26](https://github.com/cxn03651/write_xlsx/pull/26)

## [0.85.6] - 2019-02-10

### Fixed

- Fix work well in ms windows.

## [0.85.5] - 2018-04-29

### Added

- Added option to store hyperlink strings as string (strings_to_urls: false).

## [0.85.4] - 2018-04-29

### Added

- Added option to store hyperlink strings as string (urls_as_strings).

## [0.85.3] - 2018-01-07

### Fixed

- Fix hide first sheet problem [#37](https://github.com/cxn03651/write_xlsx/issues/37)

## [0.85.2] - 2017-11-05

### Fixed

- Fix frozen string litterals problems [#30](https://github.com/cxn03651/write_xlsx/pull/30)

## [0.85.1] - 2017-05-19

### Fixed

- Fix for missing method `Workbook#set_tempdir`

## 0.85.0 - 2016-06-01

### Fixed

- Fix url encoding of links to external files and dirs.

## [0.84.0] - 2016-03-11

### Added

- Added support for chart axis display units (thousands, million, etc.).
- Added option to set printing in black and white.
- Added chart styles example.
- Added gradient fill support.
- Added support for clustered charts.
- Added support for boolean error codes.

## [0.83.0] - 2015-04-12

### Added

- Added option to combine two different chart types. For example to create a Pareto
  chart.

## 0.82.0 - 2015-04-12

### Added

- Added extra documentation on how to handle VBA macros and added automatic and manual
  setting of workbook and worksheet VBA codenames.
- Added column funtion_value option to add_table to allow function value to be set.
- Allow explicit text categories in charts.

### Fixed

- Fix for `set_start_page()` for values > 1.
- Fix to copy user defined chart properties, such as trendlines, so that they aren't
  overwritten.
- Fix for column/bar gap/overlap on y2 axis.

## [0.81.1] - 2014-12-28

### Changed

- use test-unit gem instead of test/unit.

## [0.81.0] - 2014-12-04

### Added

- Add chart axis line and fill properties.

## [0.80.0] - 2014-11-30

### Added

- Chart Data Label enhancements. Added number formatting, font handling
  (Excel::Writer::XLSX issue #106), separator (Same issue #107) and legend key.
- Added chart specific handling of data label positions since not all positions are
  available for all chart types. Excel::Writer::XLSX Issue #110.

## [0.79.0] - 2014-11-29

### Added

- Added option to add images to headers and footers.
- Added option to not scale heaader/footer with page.

### Fixed

- Fixed issue where non 96dpi images weren’t scaled properly in Excel.
- Fix for issue where X axis title formula was overwritten by the Y axis title.

## [0.78.0] - 2014-11-22

### Added

- Added Doughnut chart with set_rotation and set_hole_size methods.
- Added set_rotation method to Pie charts.
- Added set_calc_mode method to control automatic calculation of formulas when worksheet
  is opened.

## [0.77.2] - 2014-08-19

### Fixed

- Fix for issue [#16](https://github.com/cxn03651/write_xlsx/issues/16).

## [0.77.1] - 2014-07-02

### Fixed

- Fix for issue [#14](https://github.com/cxn03651/write_xlsx/pull/14). thanks leonid-pavlov.

## [0.77.0] - 2014-05-12

### Fixed

- Fix for incorrect chart offsets in `insert_chart()` and `set_size()`.

## [0.76.3] - 2014-04-10

### Changed

- dependency must be written in gemspec

## [0.76.2] - 2014-04-10

### Changed

- use same rubyzip routine both in ruby-2+, 1.9+ and 1.8

### Fixed

- Fix for issue [#8](https://github.com/cxn03651/write_xlsx/issues/8)

## [0.76.1] - 2014-03-21

### Fixed

- Fix for issue [#7](https://github.com/cxn03651/write_xlsx/issues/7)

## [0.76.0] - 2014-01-31

### Added

- Added date axis handling to charts.
- Added support for non-contiguous chart ranges.

### Fixed

- Fix to remove duplicate `set_column()` entries.

## [0.75.0] - 2013-12-09

### Added

- Added interval unit option for category axes.

### Fixed

- Fix for axis name font rotation.
- Fix for several minor issues with Pie chart legends.

## [0.74.0] - 2013-11-18

### Added

- Added `Chart#set_title` option to turn off automatic title.
- Allow positioning of plotarea, legend, title and axis names.

### Changed

- Improved defined name validation. Allow utf8 character etc.

### Fixed

- Fix for modification of user params in conditional_formatting.

## [0.73.0] - 2013-11-13

### Added

- Added custom error bar option to charts.

### Fixed

- Fix for tables added in non-sequential order.
- Fix for scatter charts with markers on non-marker series.
- Fix for charts with star style markers

## [0.72.3.beta1] - 2013-09-21

### Changed

- speed up when script handles large number of cells.

## [0.72.2] - 2013-09-07

### Fixed

- work well with rubyzip 1.0.0

## [0.72.1] - 2013-09-06

### Changed

- specify rubyzip version : `<1.0.0`

## [0.72.0] - 2013-09-03

### Fixed

- Fix for charts and images that cross rows and columns that are hidden or formatted but
  which don't have size changes.
- Fix : `Worksheet#write` bug when using A1 notation and blank token.

## [0.71.0] - 2013-09-02

### Fixed

- Fixed issue in image handling.
- Added fix to ensure formula calculation on load regardless of Excel version.

## [0.70.0] - 2013-07-13

### Added

- Added Chart line smoothing option.

### Fixed

- Fix for rendering images that are the same size as cell boundaries.
- Fix for inaccurate column width calculation.

## [0.69.0] - 2013-06-30

### Added

- Added chart font rotation property. Mainly for use with data axes to make the display
  more compact.

### Fixed

- Fix for issue where shapes on one worksheet corrupted charts on a subsequent
  worksheet.
- Fix for issue where add_button invalidated cell comments in the same workbook.
- Fix for set_selection with cell range.
- Fix for issue with image scaling.

## [0.65.1] - 2013-03-23

### Fixed

- Bug fix for non-integer image scaling.
- Bug fix in `Worksheet#set_first_sheet`
- Bug fix in `Worksheet#`start_page=`()`

## [0.65.0] - 2013-03-23

### Added

- Added options to format series Gap/Overlap for Bar/Column charts.

### Fixed

- Bug fix in `Worksheet#write_formula` (write_formula change original formula string)
- Bug fix in `Worksheet#set_column` (failure when parameter level is out of range)

## [0.64.1] - 2013-03-06

### Fixed

- Bug fix in handling utf-8 string under ruby 1.8.7 (examples/demo.rb failed under ruby
  1.8.7)
- fix in `Worksheet#set_h_pagebreaks`

## [0.64.0] - 2013-03-05

### Added

- Added the option to format individual points in a chart series. This allows Pie chart
  segments to be formatted.

## [0.63.0] - 2013-03-05

### Added

- Added Chart data tools such as:
  - Error Bars
  - Up-Down Bars
  - High-Low Lines
  - Drop Lines.
  See the `chart_data_tools.rb` example.

## [0.62.0] - 2013-02-24

### Added

- Added option for adding a data table to a Chart X-axis. See output from
  chart_data_table.rb example.

## [0.61.0] - 2013-02-23

### Added

- Added `Worksheet#set_default_row` method to set worksheet default values for rows.
- Added `Chart#size` method to set the chart dimensions.

### Changed

- Allow a cell url string to be over written with a number or formula using a second
  `write()` call to the same cell. The url remains intact.

## [0.60.0] - 2013-02-19

### Added

- Added Excel form buttons via the worksheet `insert_button()` method. This allows the
  user to tie the button to an embedded macro imported using `add_vba_project()`. The
  portal to the dungeon dimensions is now fully open.

### Fixed

- bug fix in `Worksheet#write_url`
- bug fix in bin/vba_extract.rb

## [0.59.0] - 2013-02-17

### Added

- Added macro support via VBA projects extracted from existing Excel xlsm files. User
  defined functions can be called from worksheets and macros can be called by the user
  but they cannot, currently, be linked to form elements such as buttons.

## [0.58.0] - 2013-02-10

### Added

- Added chart area and plot area formatting.

## [0.57.0] - 2013-02-10

### Added

- Add major and minor axis chart gridline formatting.

## [0.56.0] - 2013-02-09

### Fixed

- Fix for issue where chart creation order had to be the same as the insertion order or
  charts would be out of sync.
- Fixed issue where gridlines didn't work in Scatter and Stock charts.

## [0.55.0] - 2013-02-09

### Added

- Added Sparklines.

## [0.54.0] - 2013-02-07

### Added

- Added font manipulation to Charts.
- Added number formats to Chart axes.
- Added Radar Charts.

## [0.51.0] - 2012-11-30

### Added

- Impliment Shape, Table as welll as Excel::Write::XLSX-0.51

## [0.0.4] - 2012-02-14

### Fixed

- Fix for x-axis major/minor units in scatter charts.(CPAN_0.46)

## [0.0.3] - 2012-01-25

### Added

- alignment format support. see examples/formats.rb

## [0.0.1] - 2012-01-20

### Added

- initial release

[Unreleased]: https://github.com/cxn03651/write_xlsx/compare/v1.16.1...HEAD
[1.16.1]: https://github.com/cxn03651/write_xlsx/compare/v1.16.0...v1.16.1
[1.16.0]: https://github.com/cxn03651/write_xlsx/compare/v1.15.8...v1.16.0
[1.15.8]: https://github.com/cxn03651/write_xlsx/compare/v1.15.7...v1.15.8
[1.15.7]: https://github.com/cxn03651/write_xlsx/compare/v1.15.6...v1.15.7
[1.15.6]: https://github.com/cxn03651/write_xlsx/compare/v1.15.5...v1.15.6
[1.15.5]: https://github.com/cxn03651/write_xlsx/compare/v1.15.4...v1.15.5
[1.15.4]: https://github.com/cxn03651/write_xlsx/compare/v1.15.3...v1.15.4
[1.15.3]: https://github.com/cxn03651/write_xlsx/compare/v1.15.2...v1.15.3
[1.15.2]: https://github.com/cxn03651/write_xlsx/compare/v1.15.1...v1.15.2
[1.15.1]: https://github.com/cxn03651/write_xlsx/compare/v1.15.0...v1.15.1
[1.15.0]: https://github.com/cxn03651/write_xlsx/compare/v1.13.0...v1.15.0
[1.13.0]: https://github.com/cxn03651/write_xlsx/compare/v1.12.3...v1.13.0
[1.12.3]: https://github.com/cxn03651/write_xlsx/compare/v1.12.2...v1.12.3
[1.12.2]: https://github.com/cxn03651/write_xlsx/compare/v1.12.1...v1.12.2
[1.12.1]: https://github.com/cxn03651/write_xlsx/compare/v1.11.2...v1.12.1
[1.11.2]: https://github.com/cxn03651/write_xlsx/compare/v1.11.1...v1.11.2
[1.11.1]: https://github.com/cxn03651/write_xlsx/compare/v1.11.0...v1.11.1
[1.11.0]: https://github.com/cxn03651/write_xlsx/compare/v1.10.2...v1.11.0
[1.10.2]: https://github.com/cxn03651/write_xlsx/compare/v1.10.1...v1.10.2
[1.10.1]: https://github.com/cxn03651/write_xlsx/compare/v1.10.0...v1.10.1
[1.10.0]: https://github.com/cxn03651/write_xlsx/compare/v1.09.5...v1.10.0
[1.09.5]: https://github.com/cxn03651/write_xlsx/compare/v1.09.4...v1.09.5
[1.09.4]: https://github.com/cxn03651/write_xlsx/compare/v1.09.3...v1.09.4
[1.09.3]: https://github.com/cxn03651/write_xlsx/compare/v1.09.2...v1.09.3
[1.09.2]: https://github.com/cxn03651/write_xlsx/compare/v1.09.1...v1.09.2
[1.09.1]: https://github.com/cxn03651/write_xlsx/compare/v1.09.0...v1.09.1
[1.09.0]: https://github.com/cxn03651/write_xlsx/compare/v1.08.0...v1.09.0
[1.08.0]: https://github.com/cxn03651/write_xlsx/compare/v1.07.0...v1.08.0
[1.07.0]: https://github.com/cxn03651/write_xlsx/compare/v1.06.0...v1.07.0
[1.06.0]: https://github.com/cxn03651/write_xlsx/compare/v1.05.0...v1.06.0
[1.05.0]: https://github.com/cxn03651/write_xlsx/compare/v1.04.0...v1.05.0
[1.04.0]: https://github.com/cxn03651/write_xlsx/compare/v1.03.0...v1.04.0
[1.03.0]: https://github.com/cxn03651/write_xlsx/compare/v1.02.0...v1.03.0
[1.02.0]: https://github.com/cxn03651/write_xlsx/compare/v1.01.0...v1.02.0
[1.01.0]: https://github.com/cxn03651/write_xlsx/compare/v1.00.0...v1.01.0
[1.00.0]: https://github.com/cxn03651/write_xlsx/compare/v0.99.0...v1.00.0
[0.99.0]: https://github.com/cxn03651/write_xlsx/tree/v0.99.0
[0.97.0]: https://github.com/cxn03651/write_xlsx/tree/v0.97.0
[0.90.0]: https://github.com/cxn03651/write_xlsx/compare/v0.89.0...v0.90.0
[0.89.0]: https://github.com/cxn03651/write_xlsx/compare/v0.88.0...v0.89.0
[0.88.0]: https://github.com/cxn03651/write_xlsx/compare/v0.87.0...v0.88.0
[0.87.0]: https://github.com/cxn03651/write_xlsx/compare/v0.86.0...v0.87.0
[0.86.0]: https://github.com/cxn03651/write_xlsx/compare/v0.85.11...v0.86.0
[0.85.11]: https://github.com/cxn03651/write_xlsx/compare/v0.85.10...v0.85.11
[0.85.10]: https://github.com/cxn03651/write_xlsx/compare/v0.85.9...v0.85.10
[0.85.9]: https://github.com/cxn03651/write_xlsx/compare/v0.85.8...v0.85.9
[0.85.8]: https://github.com/cxn03651/write_xlsx/compare/v0.85.7...v0.85.8
[0.85.7]: https://github.com/cxn03651/write_xlsx/compare/v0.85.6...v0.85.7
[0.85.6]: https://github.com/cxn03651/write_xlsx/compare/v0.85.5...v0.85.6
[0.85.5]: https://github.com/cxn03651/write_xlsx/compare/v0.85.4...v0.85.5
[0.85.4]: https://github.com/cxn03651/write_xlsx/compare/v0.85.3...v0.85.4
[0.85.3]: https://github.com/cxn03651/write_xlsx/compare/v0.85.2...v0.85.3
[0.85.2]: https://github.com/cxn03651/write_xlsx/compare/v0.85.1...v0.85.2
[0.85.1]: https://github.com/cxn03651/write_xlsx/tree/v0.85.1
[0.84.0]: https://github.com/cxn03651/write_xlsx/compare/v0.83.0...v0.84.0
[0.83.0]: https://github.com/cxn03651/write_xlsx/tree/v0.83.0
[0.81.1]: https://github.com/cxn03651/write_xlsx/compare/v0.81.0...v0.81.1
[0.81.0]: https://github.com/cxn03651/write_xlsx/compare/v0.80.0...v0.81.0
[0.80.0]: https://github.com/cxn03651/write_xlsx/compare/v0.79.0...v0.80.0
[0.79.0]: https://github.com/cxn03651/write_xlsx/compare/v0.78.0...v0.79.0
[0.78.0]: https://github.com/cxn03651/write_xlsx/compare/v0.77.2...v0.78.0
[0.77.2]: https://github.com/cxn03651/write_xlsx/compare/v0.77.1...v0.77.2
[0.77.1]: https://github.com/cxn03651/write_xlsx/compare/v0.77.0...v0.77.1
[0.77.0]: https://github.com/cxn03651/write_xlsx/compare/v0.76.3...v0.77.0
[0.76.3]: https://github.com/cxn03651/write_xlsx/compare/v0.76.2...v0.76.3
[0.76.2]: https://github.com/cxn03651/write_xlsx/compare/v0.76.1...v0.76.2
[0.76.1]: https://github.com/cxn03651/write_xlsx/compare/v0.76.0...v0.76.1
[0.76.0]: https://github.com/cxn03651/write_xlsx/compare/v0.75.0...v0.76.0
[0.75.0]: https://github.com/cxn03651/write_xlsx/compare/v0.74.0...v0.75.0
[0.74.0]: https://github.com/cxn03651/write_xlsx/compare/v0.73.0...v0.74.0
[0.73.0]: https://github.com/cxn03651/write_xlsx/compare/v0.72.3.beta1...v0.73.0
[0.72.3.beta1]: https://github.com/cxn03651/write_xlsx/compare/v0.72.2...v0.72.3.beta1
[0.72.2]: https://github.com/cxn03651/write_xlsx/compare/v0.72.1...v0.72.2
[0.72.1]: https://github.com/cxn03651/write_xlsx/compare/v0.72.0...v0.72.1
[0.72.0]: https://github.com/cxn03651/write_xlsx/compare/v0.71.0...v0.72.0
[0.71.0]: https://github.com/cxn03651/write_xlsx/compare/v0.70.0...v0.71.0
[0.70.0]: https://github.com/cxn03651/write_xlsx/compare/v0.69.0...v0.70.0
[0.69.0]: https://github.com/cxn03651/write_xlsx/compare/v0.65.1...v0.69.0
[0.65.1]: https://github.com/cxn03651/write_xlsx/compare/v0.65.0...v0.65.1
[0.65.0]: https://github.com/cxn03651/write_xlsx/compare/v0.64.1...v0.65.0
[0.64.1]: https://github.com/cxn03651/write_xlsx/compare/v0.64.0...v0.64.1
[0.64.0]: https://github.com/cxn03651/write_xlsx/compare/v0.63.0...v0.64.0
[0.63.0]: https://github.com/cxn03651/write_xlsx/compare/v0.62.0...v0.63.0
[0.62.0]: https://github.com/cxn03651/write_xlsx/compare/v0.61.0...v0.62.0
[0.61.0]: https://github.com/cxn03651/write_xlsx/compare/v0.60.0...v0.61.0
[0.60.0]: https://github.com/cxn03651/write_xlsx/compare/v0.59.0...v0.60.0
[0.59.0]: https://github.com/cxn03651/write_xlsx/compare/v0.58.0...v0.59.0
[0.58.0]: https://github.com/cxn03651/write_xlsx/compare/v0.57.0...v0.58.0
[0.57.0]: https://github.com/cxn03651/write_xlsx/compare/v0.56.0...v0.57.0
[0.56.0]: https://github.com/cxn03651/write_xlsx/compare/v0.55.0...v0.56.0
[0.55.0]: https://github.com/cxn03651/write_xlsx/compare/v0.54.0...v0.55.0
[0.54.0]: https://github.com/cxn03651/write_xlsx/compare/v0.51.0...v0.54.0
[0.51.0]: https://github.com/cxn03651/write_xlsx/compare/v0.0.4...v0.51.0
[0.0.4]: https://github.com/cxn03651/write_xlsx/compare/v0.0.3...v0.0.4
[0.0.3]: https://github.com/cxn03651/write_xlsx/compare/v0.0.1...v0.0.3
[0.0.1]: https://github.com/cxn03651/write_xlsx/tree/v0.0.1
