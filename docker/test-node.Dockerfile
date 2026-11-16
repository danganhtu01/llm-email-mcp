# test-node.Dockerfile: runs this repository's node tests (server/*.test.mjs) on corsair, never on OVH (the chief's ruling of
# 2026-11-15; modelled on mail-assistant's docker/test-node.Dockerfile, ML-019). The tests run in a RUN step, so the image
# build fails if any test fails.
#
# Referenced by: ../README.md § Files.
#
#   sh /srv/GitHub/windows-corsair/scripts/corsair-build.sh /srv/GitHub/llm-email-mcp --git --image-build \
#     -- docker/test-node.Dockerfile > image.tar
#
# Base pinned by tag and index digest together, the same pin as mail-assistant's (22.23.5-trixie, as Docker Hub's tags API gave
# it on 2026-11-15). Re-pin the tag and the digest together, deliberately.
FROM node:22.23.5-trixie@sha256:c103d7b5aa3bf627c8b98db941d52556f04e0b5d9352b3d7b6391245d26620f8

# Only server/: the tests need nothing else. The path is the repository's real one on OVH, as mail-assistant's image has it.
COPY server /srv/GitHub/llm-email-mcp/server
WORKDIR /srv/GitHub/llm-email-mcp/server
# --ignore-scripts: no package's install script runs, as root, in this build.
RUN npm ci --omit=dev --no-audit --no-fund --ignore-scripts

# HOME is a throwaway directory, so no test can reach a real home, accounts file or token cache.
ENV HOME=/tmp/test-home
# The tests run as the image's own non-root user, so a test that went wrong could write only where that user can: /tmp,
# /var/tmp, /run/lock, /dev/shm and /dev/mqueue (world-writable) and its own /home/node, and not the root-owned source tree,
# /usr/local or /etc.
RUN mkdir -p /tmp/test-home && chown node:node /tmp/test-home
USER node
# corsair-build returns no build output, so the report is kept in the image at /tmp/ml033-test-report.txt and read from the
# returned tar on OVH without running anything; pipefail keeps a failing test failing the build.
RUN bash -o pipefail -c "{ node --version && node --test --test-reporter=tap '*.test.mjs'; } 2>&1 | tee /tmp/ml033-test-report.txt"
