#!/usr/bin/env bash
set -euo pipefail

scripts="$(cd "$(dirname "${BASH_SOURCE[0]}")/../../.github/scripts" && pwd)"
sandbox="$(mktemp -d)"
trap 'rm -rf "$sandbox"' EXIT

export GITHUB_OUTPUT="$sandbox/outputs" DEFAULT_BRANCH=main REF_DELETED=false
export GITHUB_REPOSITORY=example/ancad GITHUB_REPOSITORY_OWNER=example GH_TOKEN=fake
export GIT_CONFIG_GLOBAL=/dev/null GIT_CONFIG_NOSYSTEM=1

dotnet() {
    case "$*" in
        'msbuild src/AncadXlsx.Core -getProperty:Version')
            echo '1.2.3'
            ;;
        'nuget push artifacts/*.nupkg --source https://nuget.pkg.github.com/example/index.json --api-key fake --skip-duplicate')
            echo nuget >> calls
            [[ "${FAIL_NUGET:-false}" == false ]]
            ;;
        *) return 1 ;;
    esac
}

gh() {
    case "$*" in
        'api --paginate repos/example/ancad/releases?per_page=100 '*)
            [[ "${FAIL_LOOKUP:-false}" == false ]] || return 1
            if [[ -f release ]]; then cat release; fi
            ;;
        "api repos/example/ancad/git/refs --silent -f ref=refs/tags/$RELEASE_TAG -f sha="*)
            local commit="${!#}"
            [[ "$commit" == "sha=$(git rev-parse HEAD)" ]]
            git update-ref "refs/tags/$RELEASE_TAG" "${commit#sha=}"
            echo tag >> calls
            ;;
        "release create $RELEASE_TAG "*)
            [[ -f "artifacts/ANCAD_XLSX-manual-install-$RELEASE_TAG.zip" ]]
            [[ "$*" == *" artifacts/ANCAD_XLSX-manual-install-$RELEASE_TAG.zip "* ]]
            [[ "$*" == *" artifacts/AncadXlsx.Core-dll.zip "* ]]
            [[ "$*" == *" artifacts/AncadXlsx.Core.${RELEASE_TAG#v}.nupkg "* ]]
            [[ "$*" == *" artifacts/AncadXlsx.Core.${RELEASE_TAG#v}.snupkg "* ]]
            [[ "$*" == *" --verify-tag "* ]]
            [[ "$(git rev-parse "$RELEASE_TAG^{commit}")" == "$(git rev-parse HEAD)" ]]
            echo "https://example.com/releases/$RELEASE_TAG" > release
            echo release >> calls
            ;;
        *) return 1 ;;
    esac
}

export -f dotnet gh

check_version() {
    local event="$1" ref="$2" version="$3" release_tag="${4:-}"
    local expected="value=$version"
    if [[ -n "$release_tag" ]]; then expected+=$'\n'"release-tag=$release_tag"; fi
    : > "$GITHUB_OUTPUT"
    GITHUB_EVENT_NAME="$event" GITHUB_REF="$ref" bash "$scripts/release-version.sh"
    diff -u <(echo "$expected") "$GITHUB_OUTPUT"
}

check_version push refs/heads/main 1.2.3 v1.2.3
REF_DELETED=true check_version push refs/heads/main 1.2.3
check_version workflow_dispatch refs/heads/main 1.2.3 v1.2.3
check_version push refs/tags/v1.3-rc.1 1.3-rc.1 v1.3-rc.1
check_version workflow_dispatch refs/tags/v1.3-rc.1 1.3-rc.1 v1.3-rc.1
check_version push refs/heads/topic 1.2.3
check_version workflow_dispatch refs/heads/topic 1.2.3
check_version pull_request refs/pull/42/merge 1.2.3

cd "$sandbox"
git init -q --initial-branch=main
git config user.name 'Release test'
git config user.email 'release-test@example.com'
git commit --quiet --allow-empty -m 'Version to release'
git remote add origin "$sandbox"
mkdir artifacts

stage_artifacts() {
    touch "artifacts/ANCAD_XLSX-manual-install-$RELEASE_TAG.zip" artifacts/AncadXlsx.Core-dll.zip \
        "artifacts/AncadXlsx.Core.${RELEASE_TAG#v}.nupkg" "artifacts/AncadXlsx.Core.${RELEASE_TAG#v}.snupkg"
    : > calls
}

reject_publish() {
    local output
    if output="$(bash "$scripts/publish-release.sh" 2>&1)"; then
        echo 'Expected publishing to fail.' >&2
        exit 1
    fi
    if [[ -n "${1:-}" && "$output" != *"$1"* ]]; then
        printf 'Unexpected publishing error:\n%s\n' "$output" >&2
        exit 1
    fi
}

export RELEASE_TAG=v1.2.3 GITHUB_REF=refs/heads/main
stage_artifacts
FAIL_LOOKUP=true reject_publish
test ! -s calls
FAIL_NUGET=true reject_publish
diff -u <(printf '%s\n' tag release nuget) calls

: > calls
bash "$scripts/publish-release.sh"
diff -u <(echo nuget) calls

git commit --quiet --allow-empty -m 'Change without a version bump'
: > calls
bash "$scripts/publish-release.sh"
test ! -s calls

rm release
reject_publish 'does not point to the commit' # An old tag cannot label new artifacts.
test ! -s calls

export RELEASE_TAG=v1.3-rc.1 GITHUB_REF=refs/tags/v1.3-rc.1
stage_artifacts
reject_publish 'does not point to the commit' # A removed tag must not be recreated.
test ! -s calls

git tag --annotate --message 'Explicit version tag' "$RELEASE_TAG"
bash "$scripts/publish-release.sh"
diff -u <(printf '%s\n' release nuget) calls
