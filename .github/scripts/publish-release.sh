#!/usr/bin/env bash
set -euo pipefail

source_commit="$(git rev-parse HEAD)"
tag_ref="refs/tags/$RELEASE_TAG"
# Sorting places the peeled commit of an annotated tag after the tag object.
tag_refs="$(git ls-remote --sort=refname origin "$tag_ref" "$tag_ref^{}")"
tag_commit="$(tail -n1 <<< "$tag_refs" | cut -f1)"
release_url="$(gh api --paginate "repos/$GITHUB_REPOSITORY/releases?per_page=100" \
    --jq '.[] | select(.tag_name == env.RELEASE_TAG and (.draft | not)) | .html_url')"

if [[ -n "$release_url" ]]; then
    echo "Release $RELEASE_TAG is already published at $release_url"
    if [[ "$tag_commit" != "$source_commit" ]]; then
        exit 0
    fi
else
    if [[ -z "$tag_commit" && "$GITHUB_REF" != refs/tags/* ]]; then
        gh api "repos/$GITHUB_REPOSITORY/git/refs" --silent -f ref="$tag_ref" -f sha="$source_commit"
    elif [[ "$tag_commit" != "$source_commit" ]]; then
        echo "::error::$RELEASE_TAG does not point to the commit that built these artifacts. Run CI for the tag or choose a new project version."
        exit 1
    fi

    notes='Для AutoCAD 2020–2024 (Windows x64) скачайте архив `ANCAD_XLSX-manual-install-'"$RELEASE_TAG"'.zip` и следуйте инструкции `INSTALL.md` из архива.'
    gh release create "$RELEASE_TAG" artifacts/* --repo "$GITHUB_REPOSITORY" --verify-tag \
        --title "$RELEASE_TAG" --notes "$notes" --generate-notes
fi

# A retry of the same commit can finish publishing NuGet after the release was created.
dotnet nuget push "artifacts/*.nupkg" --source "https://nuget.pkg.github.com/${GITHUB_REPOSITORY_OWNER}/index.json" \
    --api-key "$GH_TOKEN" --skip-duplicate
