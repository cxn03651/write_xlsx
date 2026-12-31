# frozen_string_literal: true

require "date"
require 'open3'
require 'rbconfig'

# Register the check before Bundler adds its release prerequisities.
task release: :check_changelog # rubocop:disable Rake/Desc

require "bundler/gem_tasks"
require "rake/testtask"

Rake::TestTask.new(:test) do |t|
  t.libs << "test"
  t.libs << "lib"
  t.test_files = FileList["test/**/test_*.rb"]
  t.warning = false
end

require "rubocop/rake_task"

RuboCop::RakeTask.new

task default: %i[test rubocop]

desc 'Run tests on all Ruby versions installed via rbenv'
task test_all_ruby: %i[update_changelog_links check_changelog] do
  Bundler.with_unbundled_env do
    sh 'bash scripts/test_all_ruby.sh'
  end
end

desc "Check the latest release header in Changelog.md"
task :check_changelog do
  version = Bundler::GemHelper.gemspec.version.to_s

  header = File.foreach(File.join(__dir__, "Changelog.md")).find do |line|
    line.start_with?("## ") &&
      !line.match?(/\A## (?:\[Unreleased\]|Unreleased)\s*\z/)
  end

  match = /\A## (?:\[([^\]]+)\]|(\S+)) - (\d{4}-\d{2}-\d{2})\z/.match(header.to_s.strip)

  abort "Changelog.md: missing or invalid release header" unless match

  changelog_version = match[1] || match[2]
  date = match[3]

  abort "Changelog.md: invalid release date #{date}" unless Date.valid_date?(*date.split("-").map(&:to_i))

  abort "Changelog.md: version #{changelog_version} does not match gem version #{version}" unless changelog_version == version

  text = File.read(File.join(__dir__, 'Changelog.md'))

  changelog_release_links(text).each do |label, url|
    actual = text.lines.map(&:strip).select do |line|
      line.start_with?(label)
    end

    next if actual == ["#{label} #{url}"]

    abort "Changelog.md: incorrect comparison link for #{label}\n" \
          'Run bundle exec rake update_changelog_links'
  end

  puts "Changelog.md: release header and comparison links OK (#{version} - #{date})"
end

def changelog_release_links(text)
  versions = text.scan(
    /^## \[([^\]]+)\] - \d{4}-\d{2}-\d{2}$/
  ).flatten

  current, previous = versions.first(2)

  abort 'Changelog.md: at least two release headers are required' unless previous

  base = 'https://github.com/cxn03651/write_xlsx/compare'

  {
    '[Unreleased]:' => "#{base}/v#{current}...HEAD",
    "[#{current}]:" => "#{base}/v#{previous}...v#{current}"
  }
end

desc 'Update comparison and issue links in Changelog.md'
task :update_changelog_links do
  path   = File.join(__dir__, 'Changelog.md')
  script = File.join(__dir__, 'scripts/link_changelog_issues.rb')

  # Convert issue and pull request references to Markdown links.
  text, status = Open3.capture2(RbConfig.ruby, script, path)

  abort 'Changelog.md: failed to update issue links' unless status.success?

  links = changelog_release_links(text)
  lines = text.lines

  # Remove the existing link for the latest release.
  latest = links.keys.last
  lines.reject! { |line| line.start_with?(latest) }

  # Replace the Unreleased link and insert the latest release link.
  index = lines.index { |line| line.start_with?('[Unreleased]:') }

  abort 'Changelog.md: Unreleased link not found' unless index

  lines[index, 1] = links.map { |label, url| "#{label} #{url}\n" }

  updated = lines.join

  if updated == File.read(path)
    puts 'Changelog.md: links are already up to date'
  else
    File.write(path, updated)
    puts 'Changelog.md: comparison and issue links updated'
  end
end
