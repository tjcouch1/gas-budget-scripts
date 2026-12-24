#!/usr/bin/env bash
# Publishes one site's build to the gh-pages branch, touching only that site's own files.
#
#   publish-pages.sh <prod|test> <build dir> <gh-pages clone>
#
# Layout of gh-pages: prod at the root, the test site under test/, and .nojekyll (created once by
# hand; neither site writes it). Run only by .github/workflows/deploy.yml, which checks out
# gh-pages into <gh-pages clone> with push credentials for `origin`, and requests the Pages build
# afterwards.
#
# Safety (each deploy writes only its own subtree):
#   - prod deletes and replaces root entries except .git, test and .nojekyll;
#     test replaces only test/.
#   - a prod build containing test/ (or any build containing .git) is refused.
#   - before committing, the staged diff is checked: prod may not change test/ or .nojekyll, test
#     may not change anything outside test/. Any such path aborts the run.
#   - the push is never forced. If another publish landed first, the push is rejected; this script
#     then re-fetches, redoes the copy on the new tip and pushes again (up to MAX_ATTEMPTS).
set -euo pipefail

fail() {
  echo "publish-pages: $*" >&2
  exit 1
}

[ "$#" -eq 3 ] || fail "usage: publish-pages.sh <prod|test> <build dir> <gh-pages clone>"
site=$1
build=$2
pages=$3
case "$site" in
  prod | test) ;;
  *) fail "site must be prod or test, got '$site'" ;;
esac
[ -d "$build" ] || fail "build dir not found: $build"
[ -f "$build/index.html" ] || fail "build dir has no index.html: $build"
[ -e "$build/.git" ] && fail "build dir contains .git"
if [ "$site" = prod ] && [ -e "$build/test" ]; then
  fail "prod build contains test/; refusing to write into the test site"
fi
git -C "$pages" rev-parse --git-dir >/dev/null 2>&1 || fail "not a git clone: $pages"

max_attempts=${MAX_ATTEMPTS:-6}
delay=${PUBLISH_RETRY_DELAY:-5}
branch=gh-pages
message="$site: ${GITHUB_SHA:-local}"
g() { git -C "$pages" -c user.name="${PAGES_COMMIT_NAME:-github-actions[bot]}" \
  -c user.email="${PAGES_COMMIT_EMAIL:-41898282+github-actions[bot]@users.noreply.github.com}" "$@"; }

for attempt in $(seq 1 "$max_attempts"); do
  g fetch -q --depth=1 origin "$branch"
  g checkout -q -B "$branch" FETCH_HEAD
  g reset -q --hard FETCH_HEAD
  g clean -q -ffdx

  if [ "$site" = prod ]; then
    find "$pages" -mindepth 1 -maxdepth 1 ! -name .git ! -name test ! -name .nojekyll -exec rm -rf {} +
    cp -R "$build/." "$pages/"
  else
    rm -rf "$pages/test"
    mkdir "$pages/test"
    cp -R "$build/." "$pages/test/"
  fi

  # Rebuild the index from the files' content: git's stat cache could otherwise miss a changed
  # file whose size and mtime match (copied files can keep old timestamps).
  rm -f "$(g rev-parse --absolute-git-dir)/index"
  g add -A
  changed=$(g diff --cached --no-renames --name-only)
  # The guarantee: refuse to commit anything outside this site's own files.
  if [ "$site" = prod ]; then
    outside=$(printf '%s\n' "$changed" | grep -E '^(test/|\.nojekyll$)' || true)
  else
    outside=$(printf '%s\n' "$changed" | grep -vE '^(test/|$)' || true)
  fi
  if [ -n "$outside" ]; then
    g reset -q --hard FETCH_HEAD
    fail "$site publish would change files outside its own files; aborting:
$outside"
  fi
  if [ -z "$changed" ]; then
    echo "publish-pages: $site is already up to date"
    exit 0
  fi

  g commit -q -m "$message"
  if g push -q origin "HEAD:refs/heads/$branch"; then
    echo "publish-pages: published $site ($(printf '%s\n' "$changed" | wc -l | tr -d ' ') files changed)"
    exit 0
  fi
  echo "publish-pages: push rejected (attempt $attempt of $max_attempts); retrying on the new tip" >&2
  sleep $((attempt * delay))
done
fail "could not publish $site after $max_attempts attempts"
