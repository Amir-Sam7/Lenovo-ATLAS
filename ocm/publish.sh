#!/usr/bin/env bash
# Commits new data, then records that commit in index.json. ATLAS reads the data from
# exactly that commit, so it can never mix two versions.
set -euo pipefail
cd "$(dirname "$0")/.."
git add ocm/data
if git diff --cached --quiet; then echo 'Nothing new.'; exit 0; fi
git commit -q -m 'Update OCM data'
python ocm/update_ocm.py --ref "$(git rev-parse HEAD)"
git add ocm/data/index.json
git commit -q -m 'Point index.json to the new data'
