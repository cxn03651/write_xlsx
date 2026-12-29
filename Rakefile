# frozen_string_literal: true

require "date"

# Register the check before Bundler adds its release prerequisities.
task release: :check_changes # rubocop:disable Rake/Desc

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

desc "Check the latest release header in Changes"
task :check_changes do
  version = Bundler::GemHelper.gemspec.version.to_s

  header = File.readlines(File.join(__dir__, "Changes"), chomp: true)
               .drop(1).find { |line| !line.strip.empty? }

  match = /\A(\d{4}-\d{2}-\d{2}) v(\S+)\z/.match(header.to_s.strip)

  abort "Changes: expected a release header (YYYY-MM-DD v#{version})" unless match

  date, changes_version = match.captures

  abort "Changes: invalid release date #{date}" unless Date.valid_date?(*date.split("-").map(&:to_i))

  abort "Changes: version v#{changes_version} does not match gem version v#{version}" unless changes_version == version

  puts "Changes: release header OK (#{date} v#{version})"
end
