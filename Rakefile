# frozen_string_literal: true

require "date"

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
task :test_all_ruby do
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

  puts "Changelog.md: release header OK (#{version} - #{date})"
end
