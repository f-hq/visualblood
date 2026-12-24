# frozen_string_literal: true

# Construct a local, independent export. This tool has no network operation.
require "json"
require "open3"
require "tmpdir"
require "fileutils"

class Export
  MANIFEST = "public-sync/manifest.json"
  FIRST = "docs: introduce Visual Blood and sample VBA programs"
  SAFE_PATH = %r{\A[A-Za-z0-9_][A-Za-z0-9_.-]*(/[A-Za-z0-9_][A-Za-z0-9_.-]*)*\z}
  SUBJECT = /\A(?:build|chore|ci|docs|feat|fix|perf|refactor|test)(?:\([a-z0-9_-]+\))?!?: [[:print:]]{1,100}\z/

  def git(*args, dir: ".", input: "", env: {})
    out, err, status = Open3.capture3(env, "git", "-C", dir, *args, stdin_data: input, binmode: true)
    raise "git #{args.first} failed: #{err.lines.first}" unless status.success?
    out.force_encoding("UTF-8")
  end

  def initialize
    raise "source must have full history" unless git("rev-parse", "--is-shallow-repository").strip == "false"
    raise "commit or set aside local changes before export" unless git("status", "--porcelain").empty?
    @head = git("rev-parse", "HEAD").strip
    @deny = blob(@head, "public-sync/denylist.txt").lines.map(&:strip).reject(&:empty?).map(&:downcase)
    @authors = JSON.parse(blob(@head, "public-sync/authors.json"))
    @policy = JSON.parse(blob(@head, MANIFEST))
    raise "empty policy" if @deny.empty? || @policy.empty?
    @policy.each do |dest, src|
      raise "invalid path mapping" unless SAFE_PATH.match?(dest) &&
        (src == dest || src == "public-overlay/#{dest}")
      raise "private path: #{dest}" if dest.match?(%r{\A(?:tools|docs|public-sync|public-overlay)/|\AAGENTS\.md}i)
      scan(dest, "destination")
    end
    raise "case collision" unless @policy.keys.map(&:downcase).uniq.size == @policy.size
  end

  def blob(rev, path)
    git("cat-file", "blob", "#{rev}:#{path}")
  end

  def scan(text, where)
    raise "binary or invalid text in #{where}" unless text.valid_encoding? && !text.include?("\0")
    folded = text.downcase
    raise "denied text in #{where}" if @deny.any? { |token| folded.include?(token) }
    raise "possible credential in #{where}" if text.match?(/github_pat_|gh[pousr]_[A-Za-z0-9]{20,}|AKIA[A-Z0-9]{16}/)
  end

  def snapshot(rev)
    historical = JSON.parse(blob(rev, MANIFEST))
    @policy.sort.filter_map do |dest, src|
      next unless historical[dest] == src
      entry = git("ls-tree", rev, "--", src)
      raise "missing or non-regular source #{src} at #{rev}" unless entry.start_with?("100644 blob ", "100755 blob ")
      data = blob(rev, src)
      scan(data, "#{dest} at #{rev}")
      [dest, entry.split.first, data]
    end
  end

  def metadata(rev, initial)
    name, email, date = git("show", "-s", "--format=%an%x00%ae%x00%aI", rev).chomp.split("\0")
    raise "unreviewed author at #{rev}" unless @authors.include?(name) &&
      email.match?(/\A(?:[0-9]+\+)?[a-zA-Z0-9-]+@users\.noreply\.github\.com\z/)
    subjects = git("show", "-s", "--format=%(trailers:key=Public-Subject,valueonly)", rev).lines.map(&:strip).reject(&:empty?)
    raise "supply one Public-Subject trailer at #{rev}" unless initial || subjects.size == 1
    subject = initial ? FIRST : subjects.first
    raise "invalid public subject at #{rev}" unless SUBJECT.match?(subject)
    scan([name, email, subject].join("\n"), "metadata at #{rev}")
    env = {}
    %w[AUTHOR COMMITTER].each do |role|
      env["GIT_#{role}_NAME"] = name
      env["GIT_#{role}_EMAIL"] = email
      env["GIT_#{role}_DATE"] = date
    end
    [env, subject]
  end

  def write_commit(dir, files, parent, rev)
    env, subject = metadata(rev, parent.nil?)
    git("read-tree", "--empty", dir: dir)
    files.each do |path, mode, data|
      id = git("hash-object", "-w", "--stdin", dir: dir, input: data).strip
      git("update-index", "--add", "--cacheinfo", mode, id, path, dir: dir)
    end
    tree = git("write-tree", dir: dir).strip
    parents = parent ? ["-p", parent] : []
    git("commit-tree", tree, *parents, dir: dir, input: subject + "\n", env: env).strip
  end

  def stage(dir)
    git("init", "-q", "--initial-branch=main", dir: dir)
    start = git("log", "--first-parent", "--reverse", "--diff-filter=A", "--format=%H", @head, "--", MANIFEST).lines
    raise "expected one export policy introduction" unless start.size == 1
    history = git("rev-list", "--first-parent", "--reverse", @head).lines.map(&:strip)
    previous = nil
    parent = nil
    history.drop_while { |id| id != start.first.strip }.each do |rev|
      files = snapshot(rev)
      next if previous == files
      raise "empty public tree at #{rev}" if files.empty?
      parent = write_commit(dir, files, parent, rev)
      previous = files
    end
    raise "incomplete export" unless previous && previous.map(&:first) == @policy.keys.sort
    git("update-ref", "refs/heads/main", parent, dir: dir)
    git("checkout-index", "--all", dir: dir)
    git("fsck", "--full", dir: dir)
    raise "unexpected remote" unless git("remote", dir: dir).empty?
    puts "Verified #{previous.size} files at #{parent}"
  end
end

begin
  # Never let an inherited index or object directory join the two histories.
  %w[GIT_DIR GIT_WORK_TREE GIT_INDEX_FILE GIT_COMMON_DIR GIT_OBJECT_DIRECTORY
     GIT_ALTERNATE_OBJECT_DIRECTORIES GIT_NAMESPACE GIT_QUARANTINE_PATH].each { |key| ENV.delete(key) }
  ENV["GIT_NO_REPLACE_OBJECTS"] = "1"
  ENV["GIT_CONFIG_NOSYSTEM"] = "1"
  ENV["GIT_CONFIG_GLOBAL"] = File::NULL
  exporter = Export.new
  case ARGV
  when ["check"]
    Dir.mktmpdir("vb-check-") { |dir| exporter.stage(dir) }
  when ["stage"]
    FileUtils.mkdir_p("target")
    dir = Dir.mktmpdir("public-", File.expand_path("target"))
    begin
      exporter.stage(dir)
      puts "Local preview: #{dir}"
    rescue StandardError
      FileUtils.remove_entry_secure(dir)
      raise
    end
  else
    abort "usage: ruby tools/public-sync.rb check|stage"
  end
rescue StandardError => e
  abort "Export blocked: #{e.message}"
end
