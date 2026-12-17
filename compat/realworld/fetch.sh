#!/usr/bin/env bash
# Download the real-world workbook corpus used by run.py and vba_check.py.
#
#   compat/realworld/fetch.sh DEST_DIR
#
# Workbooks are not committed: their licenses differ (most are Apache-2.0,
# MIT or BSD test data; some government files state no license). This script
# pins every source to a commit or checksum so runs are reproducible.
# The files are untrusted input: nothing here opens them or runs macros.
set -euo pipefail
dest=${1:?usage: fetch.sh DEST_DIR}
here=$(cd "$(dirname "$0")" && pwd)
mkdir -p "$dest"

# repo  commit  license
repos=(
  "apache/poi da81709f2041d80d5f1aae34679f35d467d8c171 Apache-2.0"
  "tafia/calamine 89850f232f0128fb886dc82201f9bb2c7c53dfbf MIT"
  "python-excel/xlrd a95e462c3fe43d282d0a46e3ab41a883f6b0b12f BSD"
  "jmcnamara/XlsxWriter d8031c9f2d1fb924327b24cd2dd221bdaef88b11 BSD-2-Clause"
  "ClosedXML/ClosedXML 057f5976c788d97e8eac86d1a528bd5411d9386e MIT"
  "ExcelDataReader/ExcelDataReader 3754751f58d0c0a1b74aec26773d7391aeb82c98 MIT"
  "exceljs/exceljs 5bed18b45e824f409b08456b59b87430ded023ab MIT"
  "qax-os/excelize 68edfcce5dc24e116400a4ab824af9689b51b06a BSD-3-Clause"
  "dtjohnson/xlsx-populate 7480a02575c9140c0e7995623ea192c88c1886d3 MIT"
)
for entry in "${repos[@]}"; do
  read -r repo commit _license <<<"$entry"
  dir="$dest/${repo//\//_}"
  if [ ! -d "$dir/.git" ]; then
    git clone -q --filter=blob:none --no-checkout "https://github.com/$repo.git" "$dir"
  fi
  git -C "$dir" fetch -q --depth 1 --filter=blob:none origin "$commit"
  git -C "$dir" ls-tree -r --name-only "$commit" \
    | grep -iE '\.(xlsx|xlsm|xltx|xltm|xls|xlsb)$' | sed 's|^|/|; s/ /?/g' > "$dir/.spreadsheets"
  git -C "$dir" sparse-checkout set --no-cone --stdin < "$dir/.spreadsheets"
  git -C "$dir" checkout -q "$commit"
  echo "$repo: $(wc -l < "$dir/.spreadsheets") files"
done

# Japanese and Chinese government statistics (e-Stat and others). These
# hosts may be unreachable from CI or sandboxed machines.
mkdir -p "$dest/cjk"
tail -n +2 "$here/cjk-manifest.tsv" | while IFS=$'\t' read -r name url _publisher sha _bytes _license; do
  out="$dest/cjk/$name"
  [ -f "$out" ] || curl -fsSL --max-time 120 -o "$out" "$url" || { echo "skip $name"; continue; }
  echo "$sha  $out" | sha256sum -c --quiet - || { echo "checksum changed: $name"; rm -f "$out"; }
done
