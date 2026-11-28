#!/usr/bin/env bash
set -Eeuo pipefail
umask 022

fail() { printf 'Build failed: %s\n' "$*" >&2; exit 1; }
[[ $# == 3 ]] || fail 'usage: bash ci/build-image.sh SOURCE PLAN OUTPUT'
repository="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.." && pwd -P)"
source_tree="$(cd -- "$1" && pwd -P)"
plan="$(realpath -- "$2")"
mkdir -p -- "$3"
output="$(cd -- "$3" && pwd -P)"
[[ -z "$(find "$output" -mindepth 1 -maxdepth 1 -print -quit)" ]] || fail 'OUTPUT must be empty; use a new directory for each build.'
application="$source_tree/experiments/oss-office"
[[ -f "$application/package.json" && -f "$application/pnpm-lock.yaml" ]] || fail 'SOURCE is not a materialized Community source tree.'
for executable in node pnpm docker tar sha256sum; do command -v "$executable" >/dev/null || fail "Required executable missing: $executable"; done
[[ "$(uname -s)" == Linux && "$(node -p 'process.arch')" == x64 ]] || fail 'Build on Linux x64 so portable dependencies match Synology linux/amd64.'

fields="$(node --input-type=module - "$plan" <<'NODE'
import { readFile } from 'node:fs/promises';
const plan = JSON.parse(await readFile(process.argv[2], 'utf8'));
const nodeVersion = plan.components?.node?.version;
const sdkVersion = plan.components?.univer?.version;
if (!/^\d+\.\d+\.\d+$/.test(nodeVersion ?? '') || Number(nodeVersion.split('.')[0]) < 24) throw Error('Plan must select Node.js >=24 with an exact stable version.');
if (!/^\d+\.\d+\.\d+$/.test(sdkVersion ?? '')) throw Error('Plan must select an exact stable Univer version.');
const version = plan.publication_version;
const validMinute = /^\d{8}-\d{4}$/.test(version ?? '');
if (plan.schema_version !== 2 || !validMinute || plan.image !== 'ghcr.io/eternalsunlhx/univer-community'
  || plan.release_tag !== `univer-community-${version}` || plan.image_tag !== version
  || plan.offline_image !== `univer-community:${version}`
  || !/^[0-9a-f]{40}$/.test(plan.maintenance_sha ?? '')) throw Error('Invalid publication image identity.');
console.log([nodeVersion, sdkVersion, plan.image, plan.image_tag, plan.maintenance_sha, plan.offline_image].join('\n'));
NODE
)"
mapfile -t values <<< "$fields"
[[ ${#values[@]} == 6 ]] || fail 'Invalid plan field count.'
node_version="${values[0]}"; sdk_version="${values[1]}"; image_tag="${values[3]}"; maintenance_sha="${values[4]}"; image="${values[5]}"
[[ "$(node -p 'process.versions.node')" == "$node_version" ]] || fail "PATH Node.js must match plan version $node_version."
[[ "$(pnpm --version)" == 11.24.0 ]] || fail 'Install pnpm 11.24.0 before running the build.'
[[ "$(node -p 'JSON.parse(require("node:fs").readFileSync(process.argv[1],"utf8")).packageManager' "$application/package.json")" == pnpm@11.24.0 ]] || fail 'Unexpected application package manager.'
cp -- "$plan" "$output/plan.json"

cd -- "$application"
pnpm install --lockfile-only --ignore-scripts 2>&1 | tee "$output/lock-resolution.log"
pnpm install --frozen-lockfile 2>&1 | tee "$output/install.log"
cp -- pnpm-lock.yaml "$output/pnpm-lock.yaml"
pnpm typecheck 2>&1 | tee "$output/typecheck.log"
pnpm build 2>&1 | tee "$output/build.log"
node --test "$repository/integrations/pptist/protocol.test.mjs" 2>&1 | tee "$output/presentation-protocol-tests.log"
node "$repository/integrations/pptist/fetch.mjs" "$plan" "$source_tree/pptist-source"
pptist_commit="$(node -e 'console.log(JSON.parse(require("node:fs").readFileSync(process.argv[1],"utf8")).components.pptist.identity.commit)' "$plan")"
node "$repository/integrations/pptist/build.mjs" --source="$source_tree/pptist-source" \
  --commit="$pptist_commit" --workdir="$source_tree/pptist-build" --output="$application/dist/client/presentation" \
  2>&1 | tee "$output/presentation-build.log"
cp -- dist/client/presentation/component.json "$output/presentation-component.json"
pnpm test 2>&1 | tee "$output/tests.log"
node scripts/source-inputs.mjs 2>&1 | tee "$output/source-inputs.log"
cp -- .verification/source-inputs.json "$output/source-inputs.json"
pnpm list --prod --depth Infinity --json > "$output/prod-dependency-graph.json"
node "$repository/ci/build-metadata.mjs" audit-dependencies "$output/prod-dependency-graph.json" "$output/dependency-audit.json" "$sdk_version"
cp -- dist/server/community-server-audit.json "$output/community-server-audit.json"
cp -- dist/server/build-metafile.json "$output/build-metafile.json"
cp -- dist/client/community-build-audit.json "$output/community-build-audit.json"

bundle="$output/bundle"
mkdir -- "$bundle"
cp -a -- dist "$bundle/dist"
cp -- package.json pnpm-lock.yaml pnpm-workspace.yaml .npmrc LICENSE "$bundle/"
[[ ! -f "$repository/NOTICE" ]] || cp -- "$repository/NOTICE" "$bundle/NOTICE"
cd -- "$bundle"
pnpm install --prod --frozen-lockfile --ignore-scripts 2>&1 | tee "$output/production-install.log"
pnpm list --prod --depth Infinity --json > "$output/bundle-dependency-graph.json"
node "$repository/ci/build-metadata.mjs" audit-dependencies "$output/bundle-dependency-graph.json" "$output/bundle-dependency-audit.json" "$sdk_version"

base_tag="node:${node_version}-bookworm-slim"
docker pull --platform linux/amd64 "$base_tag" 2>&1 | tee "$output/base-pull.log"
[[ "$(docker image inspect --format '{{.Os}}/{{.Architecture}}' "$base_tag")" == linux/amd64 ]] || fail 'The Node base image is not linux/amd64.'
base_digest="$(docker image inspect --format '{{json .RepoDigests}}' "$base_tag" | node -e 'let input="";process.stdin.setEncoding("utf8");process.stdin.on("data",v=>input+=v);process.stdin.on("end",()=>{const digest=JSON.parse(input).find(v=>/^(?:docker\.io\/library\/)?node@sha256:[0-9a-f]{64}$/.test(v));if(!digest)throw Error("Official Node RepoDigest is missing");console.log(digest.split("@")[1]);});')"
base_image="${base_tag}@${base_digest}"
printf '%s\n' "$base_image" > "$output/base-image.txt"
[[ "$(docker run --rm --platform linux/amd64 --entrypoint node "$base_image" -p 'process.versions.node')" == "$node_version" ]] || fail 'The immutable base image Node version differs from the plan.'
docker build --platform linux/amd64 --file "$repository/container/Dockerfile" \
  --build-arg "NODE_IMAGE=$base_image" --label "org.opencontainers.image.source=https://github.com/EternalSunLhx/Univer-Community-Publish" \
  --label "org.opencontainers.image.revision=$maintenance_sha" --label "org.opencontainers.image.version=${image_tag}" \
  --tag "$image" "$output" 2>&1 | tee "$output/docker-build.log"
image_id="$(docker image inspect --format '{{.Id}}' "$image")"
[[ "$image_id" =~ ^sha256:[0-9a-f]{64}$ ]] || fail 'Docker did not return an immutable image ID.'
printf '%s\n' "$image_id" > "$output/image-id.txt"
node "$repository/ci/smoke-image.mjs" "$image_id" "$output/smoke-image.json" 2>&1 | tee "$output/smoke-image.log"
[[ "$(docker image inspect --format '{{.Id}}' "$image")" == "$image_id" ]] || fail 'The image tag changed after verification.'
archive="univer-community-${image_tag}-linux-amd64.tar"
docker image save --output "$output/$archive" "$image"
[[ "$(docker image inspect --format '{{.Id}}' "$image")" == "$image_id" ]] || fail 'The image tag changed while saving the verified archive.'
python3 "$repository/ci/archive_audit.py" "$output/$archive" "$image" "$image_id" "$output/offline-archive-audit.json"
node --input-type=module - "$output" <<'NODE'
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
const output = process.argv[2];
await writeFile(join(output, 'verification.json'), JSON.stringify({ status: 'PASS', typecheck: 'PASS', tests: 'PASS', production_build: 'PASS', production_dependencies: 'PASS', image_smoke: 'PASS', image_id: (await readFile(join(output, 'image-id.txt'), 'utf8')).trim() }, null, 2) + '\n');
NODE
node "$repository/ci/build-metadata.mjs" "$plan" "$output"
printf 'Verified Synology image archive: %s\n' "$output/$archive"
