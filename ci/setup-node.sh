#!/usr/bin/env bash
set -Eeuo pipefail
[[ $# == 1 ]] || { echo 'usage: bash ci/setup-node.sh PLAN' >&2; exit 1; }
version="$(python3 -c 'import json,re,sys;v=json.load(open(sys.argv[1]))["components"]["node"]["version"];assert re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+",v);print(v)' "$1")"
tool_directory="$(mktemp -d "${RUNNER_TEMP:-/tmp}/univer-node.XXXXXXXX")"
archive="node-v${version}-linux-x64.tar.xz"
curl --fail --silent --show-error --proto '=https' --tlsv1.2 "https://nodejs.org/dist/v${version}/${archive}" -o "$tool_directory/$archive"
curl --fail --silent --show-error --proto '=https' --tlsv1.2 "https://nodejs.org/dist/v${version}/SHASUMS256.txt" -o "$tool_directory/SHASUMS256.txt"
python3 - "$tool_directory" "$archive" <<'PY'
import hashlib,pathlib,re,sys
directory=pathlib.Path(sys.argv[1]); name=sys.argv[2]
matches=[line.split()[0] for line in (directory/'SHASUMS256.txt').read_text().splitlines() if line.split()[-1] == name]
if len(matches)!=1 or not re.fullmatch(r'[0-9a-f]{64}',matches[0]) or hashlib.sha256((directory/name).read_bytes()).hexdigest()!=matches[0]:
    raise SystemExit('Official Node binary checksum mismatch')
PY
tar -xJf "$tool_directory/$archive" -C "$tool_directory"
export PATH="$tool_directory/node-v${version}-linux-x64/bin:$PATH"
[[ "$(node -p 'process.versions.node')" == "$version" ]]
npm install --prefix "$tool_directory/pnpm" --ignore-scripts --no-audit --no-fund pnpm@11.24.0
[[ "$("$tool_directory/pnpm/node_modules/.bin/pnpm" --version)" == 11.24.0 ]]
if [[ -n "${GITHUB_PATH:-}" ]]; then
  printf '%s\n' "$tool_directory/node-v${version}-linux-x64/bin" "$tool_directory/pnpm/node_modules/.bin" >> "$GITHUB_PATH"
else
  printf 'Build PATH: %s/node-v%s-linux-x64/bin:%s/pnpm/node_modules/.bin\n' "$tool_directory" "$version" "$tool_directory"
fi
