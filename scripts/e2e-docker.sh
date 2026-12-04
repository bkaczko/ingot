#!/usr/bin/env bash
# Runs the end-to-end tests in a Linux container with a virtual display, so Obsidian never opens a window on this
# machine or takes focus. Arguments go to wdio, e.g.: scripts/e2e-docker.sh --spec tests/e2e/specs/graph.e2e.ts
# E2E_ONLY picks configurations as with npm run e2e. E2E_CPUS=1 limits the container, to act like a slow CI machine.
# Results land in .e2e-output as usual.
set -euo pipefail
cd "$(dirname "$0")/.."
docker build -q -t ingot-e2e tests/e2e/docker >/dev/null
mkdir -p .e2e-output
# The source is copied in read-only; Linux node_modules and Obsidian downloads live in volumes, kept between runs.
docker run --rm ${E2E_CPUS:+--cpus="$E2E_CPUS"} \
	-v "$PWD":/src:ro \
	-v "$PWD/.e2e-output":/work/.e2e-output \
	-v ingot-e2e-node-modules:/work/node_modules \
	-v ingot-e2e-obsidian-cache:/work/.obsidian-cache \
	-e E2E_ONLY="${E2E_ONLY:-}" -e E2E_INSTANCES="${E2E_INSTANCES:-1}" -e CI=1 \
	ingot-e2e bash -c '
set -e
cd /src
tar --exclude=./node_modules --exclude=./.obsidian-cache --exclude=./.e2e-output --exclude=./corpus --exclude=./test-vault --exclude=./spike --exclude=./.git --exclude=./.format-check --exclude=./.structure-check --exclude=./.test-build -cf - . | (cd /work && tar xf -)
cd /work
npm install --no-audit --no-fund --silent >/dev/null 2>&1
npm run build >/dev/null 2>&1
if [ $# -gt 0 ]; then xvfb-run --auto-servernum npx wdio run ./wdio.conf.mts "$@"; else xvfb-run --auto-servernum npm run e2e; fi
' bash "$@"
