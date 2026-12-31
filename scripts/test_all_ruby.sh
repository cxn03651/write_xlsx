
#!/usr/bin/env bash

set -o pipefail

versions=$(rbenv versions --bare) || exit 1

if [[ -z "$versions" ]]; then
    echo "No Ruby versions installed."
    exit 1
fi

log_dir=$(mktemp -d "${TMPDIR:-/tmp}/write_xlsx-tests.XXXXXX") || exit 1

results=()
passed=0
failed=0
total_start=$SECONDS

while IFS= read -r version; do
    [[ -z "$version" ]] && continue

    echo
    echo "========================================"
    echo "Testing Ruby $version"
    echo "========================================"

    start=$SECONDS

    if {
        export RBENV_VERSION="$version"
        export BUNDLE_FROZEN=true

        echo "--- Installing dependencies ---"
        rbenv exec bundle install && rbenv exec bundle exec rake
    } 2>&1 | tee "$log_dir/ruby-${version}.log"; then

        status="PASS"
        passed=$((passed + 1))
    else
        status="FAIL"
        failed=$((failed + 1))
    fi

    elapsed=$((SECONDS - start))

    results+=("$(printf '%-18s %-8s %8ds' \
        "$version" "$status" "$elapsed")")

done <<< "$versions"

echo
echo "========================================"
echo "Test Summary"
echo "========================================"

printf '%-18s %-8s %9s\n' "Ruby Version" "Result" "Time"
echo "----------------------------------------"

printf '%s\n' "${results[@]}"

echo "----------------------------------------"
echo "Passed: $passed"
echo "Failed: $failed"
echo "Total time: $((SECONDS - total_start))s"
echo "Logs: $log_dir"

if (( failed > 0 )); then
    exit 1
fi

exit 0
