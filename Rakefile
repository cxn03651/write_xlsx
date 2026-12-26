# frozen_string_literal: true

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
