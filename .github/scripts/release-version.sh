#!/usr/bin/env bash
set -euo pipefail

if [[ "$GITHUB_REF" == refs/tags/v* ]]; then
    version="${GITHUB_REF#refs/tags/v}"
else
    version="$(dotnet msbuild src/AncadXlsx.Core -getProperty:Version)"
fi

echo "value=$version" >> "$GITHUB_OUTPUT"
if [[ "$REF_DELETED" != true && ( "$GITHUB_EVENT_NAME" == push || "$GITHUB_EVENT_NAME" == workflow_dispatch ) ]]; then
    if [[ "$GITHUB_REF" == "refs/heads/$DEFAULT_BRANCH" || "$GITHUB_REF" == refs/tags/v* ]]; then
        echo "release-tag=v$version" >> "$GITHUB_OUTPUT"
    fi
fi
