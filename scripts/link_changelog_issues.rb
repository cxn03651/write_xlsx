#!/usr/bin/env ruby
# frozen_string_literal: true

require 'open3'

REPO = 'cxn03651/write_xlsx'

# Protect inline code, existing Markdown links/references and URLs.
TOKEN = %r{(?<protected>(?<ticks>`+).*?\k<ticks>|!?\[[^\]\n]*\](?:\([^\n]*?\)|\[[^\]\n]*\])?|https?://[^\s<>]+)|(?<issue>(?<![\w/#\\])\#(?<number>[1-9]\d*)\b)}.freeze
# References to upstream projects in the historical write_xlsx changelog.
UPSTREAM = /Excel::Writer::XLSX|excel-write-xlsx/i.freeze

abort "Usage: ruby #{File.basename($PROGRAM_NAME)} [Changelog.md]" if ARGV.size > 1
path = ARGV.fetch(0, 'Changelog.md')
text = File.read(path, encoding: 'UTF-8')

# Preserve shortcut references that have a Markdown reference definition.
reference_numbers = text.scan(/^ {0,3}\[#([1-9]\d*)\]:/).flatten

# The REST issues endpoint includes both issues and pull requests.
# html_url contains the canonical web URL for either type.
def fetch_issue_urls
  output, error, status = Open3.capture3(
    'gh', 'api', '--paginate', "repos/#{REPO}/issues?state=all&per_page=100",
    '--jq', '.[] | [.number, .html_url] | @tsv'
  )
  abort "GitHub API request failed: #{error.strip}" unless status.success?

  urls = output.lines.to_h do |line|
    number, url = line.chomp.split("\t", 2)
    [number, url]
  end
  abort 'No issue or pull request URLs returned by GitHub.' if urls.empty?

  urls
rescue Errno::ENOENT
  abort 'GitHub CLI (gh) is required. Install it and run gh auth login.'
end

urls = nil

converted = 0
missing = []
fence = nil

# A blank line or a new top-level bullet starts a new block. This lets us
# preserve upstream references even when a bullet spans several lines.
result = text.split(/(?<=\n)(?=\s*\n|[-*+]\s|\#{1,6}\s)/).map do |block|
  upstream = block.match?(UPSTREAM)

  block.lines.map do |line|
    if fence
      fence = nil if line.match?(/\A {0,3}#{Regexp.escape(fence[0])}{#{fence.length},}[ \t]*\r?\n?\z/)
      next line
    end

    opening = line.match(/\A {0,3}(`{3,}|~{3,})/)
    if opening
      fence = opening[1]
      next line
    end

    # Never modify Markdown reference definitions or upstream references.
    next line if line.match?(/\A {0,3}\[[^\]]+\]:/) || upstream

    line.gsub(TOKEN) do |token|
      number = Regexp.last_match[:number]
      # A standalone [#123] without a definition is not yet a link.
      unless number
        number = token[/\A\[#([1-9]\d*)\]\z/, 1]
        next token if !number || reference_numbers.include?(number)
      end

      urls ||= fetch_issue_urls
      url = urls[number]
      unless url
        missing << number
        next token
      end

      converted += 1
      "[##{number}](#{url})"
    end
  end.join
end.join

# Only Markdown goes to stdout, so shell redirection is safe.
$stdout.write(result)
warn "Converted #{converted} reference(s)."
warn "Not found (left unchanged): #{missing.uniq.map { |n| "##{n}" }.join(", ")}" unless missing.empty?
