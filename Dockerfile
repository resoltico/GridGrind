# syntax=docker/dockerfile:1.29.0@sha256:572cebbc2b15e6f84c077742952674889cb63cd5e9b80abdffcbe587b6f19183

# All Java roles share this immutable JDK/Ubuntu base. The pin is checked against
# release/container-runtime.properties by the image/source contract tests.
FROM eclipse-temurin:27.0.1.1_4-jdk-resolute@sha256:3240edc68020ae7017f807988f1cae752b5d083879a351c1f28dc6b270a084a2 AS java-base

COPY release/container-runtime.properties /usr/share/gridgrind/container-runtime.properties

# Use the same signed snapshot for upgrades, additions and source collection.
RUN set -eu; \
    . /usr/share/gridgrind/container-runtime.properties; \
    rm -f /etc/apt/sources.list /etc/apt/sources.list.d/*.list /etc/apt/sources.list.d/*.sources; \
    rm -rf /var/lib/apt/lists/*; \
    printf 'Types: deb deb-src\nURIs: https://snapshot.ubuntu.com/ubuntu/%s/\nSuites: resolute resolute-updates resolute-security\nComponents: main universe\nSigned-By: /usr/share/keyrings/ubuntu-archive-keyring.gpg\nCheck-Valid-Until: no\n' \
        "$UBUNTU_SNAPSHOT" > /etc/apt/sources.list.d/ubuntu.sources

# Keep the acquisition helper in the recipe retained with the image sources.
FROM java-base AS snapshot-tools
RUN set -eu; \
    . /usr/share/gridgrind/container-runtime.properties; \
    case "$(dpkg --print-architecture)" in \
        amd64) pool=https://archive.ubuntu.com/ubuntu/ ;; \
        arm64) pool=https://ports.ubuntu.com/ubuntu-ports/ ;; \
        *) exit 1 ;; \
    esac; \
    mkdir -p /snapshot-build; \
    printf '%s\tpriority:1 type:deb\nhttps://snapshot.ubuntu.com/ubuntu/%s/\tpriority:2\n' \
        "$pool" "$UBUNTU_SNAPSHOT" > /snapshot-build/mirrors; \
    sed 's@^URIs:.*$@URIs: mirror+file:/snapshot-build/mirrors@' \
        /etc/apt/sources.list.d/ubuntu.sources > /snapshot-build/snapshot.sources; \
    printf 'Dir::Etc::sourcelist "/snapshot-build/snapshot.sources";\nDir::Etc::sourceparts "/dev/null";\n' \
        > /snapshot-build/apt.conf

COPY --chmod=0755 <<'SNAPSHOT_APT' /snapshot-build/apt-snapshot
#!/bin/sh
set -eu
export APT_CONFIG=/snapshot-build/apt.conf

acquire() {
    for delay in 0 5 15; do
        sleep "$delay"
        if timeout --kill-after=5s 5m apt-get -o Acquire::Retries=1 \
            -o Acquire::https::Timeout=30 "$@"; then
            return 0
        else
            status=$?
        fi
        case "$status" in
            100|124) printf 'Ubuntu Snapshot acquisition exited %s: %s\n' "$status" "$*" >&2 ;;
            *) return "$status" ;;
        esac
    done
    return "$status"
}

case "$1" in
    update)
        acquire -o Acquire::IndexTargets::deb-src::Sources::DefaultEnabled=false --error-on=any update
        ;;
    install|upgrade)
        # APT can reuse a cached archive by name and size. Start with an empty
        # directory so any reusable archive came from this authenticated download.
        archives=$(mktemp -d)
        trap 'rm -rf -- "$archives"' EXIT
        chmod 0755 "$archives"
        acquire -o "Dir::Cache::archives=$archives/" --download-only "$@"
        apt-get -o "Dir::Cache::archives=$archives/" --no-download "$@"
        ;;
    *) printf 'Unsupported APT operation: %s\n' "$1" >&2; exit 2 ;;
esac
SNAPSHOT_APT

# The source companion reads ubuntu.sources and fetches source indexes separately.
FROM java-base AS package-indexes
RUN --mount=type=bind,from=snapshot-tools,source=/snapshot-build,target=/snapshot-build \
    /snapshot-build/apt-snapshot update

# Mount the same binary indexes for every install without adding them to either image.
FROM java-base AS java-runtime
RUN --mount=type=bind,from=package-indexes,source=/var/lib/apt/lists,target=/var/lib/apt/lists,rw \
    --mount=type=bind,from=snapshot-tools,source=/snapshot-build,target=/snapshot-build \
    set -eu; \
    export DEBIAN_FRONTEND=noninteractive; \
    /snapshot-build/apt-snapshot upgrade --no-install-recommends -y; \
    /snapshot-build/apt-snapshot install --no-install-recommends -y fonts-dejavu-core; \
    fc-cache -f >/dev/null

# Default locale is explicit because formatted values are observable workbook facts.
# Keep Temurin's installed truststore; its certificate-mutating shell entrypoint is
# bypassed for both role targets, so USE_SYSTEM_CA_CERTS is not a product option.
ENV LANG=en_US.UTF-8 LANGUAGE=en_US:en LC_ALL=en_US.UTF-8 TZ=UTC
ENTRYPOINT []
CMD []

FROM java-runtime AS contributor
SHELL ["/bin/bash", "-o", "pipefail", "-c"]
RUN --mount=type=bind,from=package-indexes,source=/var/lib/apt/lists,target=/var/lib/apt/lists,rw \
    --mount=type=bind,from=snapshot-tools,source=/snapshot-build,target=/snapshot-build \
    export DEBIAN_FRONTEND=noninteractive \
    && /snapshot-build/apt-snapshot install -y --no-install-recommends \
        ca-certificates curl git gh gnupg jq less lsof procps python3 shellcheck sudo unzip zip \
    && if getent passwd 1000 >/dev/null; then userdel --remove "$(getent passwd 1000 | cut -d: -f1)"; fi \
    && useradd --create-home --uid 1000 --shell /bin/bash vscode \
    && printf 'vscode ALL=(ALL) NOPASSWD:ALL\n' > /etc/sudoers.d/vscode \
    && chmod 0440 /etc/sudoers.d/vscode
RUN set -eu; \
    . /usr/share/gridgrind/container-runtime.properties; \
    case "$(dpkg --print-architecture)" in \
        amd64) buildx_sha256=$BUILDX_AMD64_SHA256; docker_cli_url=$DOCKER_CLI_AMD64_URL; docker_cli_sha256=$DOCKER_CLI_AMD64_SHA256 ;; \
        arm64) buildx_sha256=$BUILDX_ARM64_SHA256; docker_cli_url=$DOCKER_CLI_ARM64_URL; docker_cli_sha256=$DOCKER_CLI_ARM64_SHA256 ;; \
        *) exit 1 ;; \
    esac; \
    curl -fLsS "$docker_cli_url" -o /tmp/docker-cli.deb; \
    printf '%s  /tmp/docker-cli.deb\n' "$docker_cli_sha256" | sha256sum --check --status; \
    dpkg --install /tmp/docker-cli.deb; \
    test "$(docker --version | cut -d' ' -f3 | tr -d ',')" = "$DOCKER_CLI_VERSION"; \
    rm /tmp/docker-cli.deb; \
    install -d /usr/local/lib/docker/cli-plugins; \
    curl -fLsS "https://github.com/docker/buildx/releases/download/v${BUILDX_VERSION}/buildx-v${BUILDX_VERSION}.linux-$(dpkg --print-architecture)" \
        -o /usr/local/lib/docker/cli-plugins/docker-buildx; \
    printf '%s  /usr/local/lib/docker/cli-plugins/docker-buildx\n' "$buildx_sha256" | sha256sum --check --status; \
    chmod 0755 /usr/local/lib/docker/cli-plugins/docker-buildx
USER vscode
ENV HOME=/home/vscode
WORKDIR /workspaces/gridgrind

FROM java-runtime AS application

ARG GRIDGRIND_VERSION=unknown
ARG GRIDGRIND_REVISION=unknown
ARG GRIDGRIND_JAR_SHA256

LABEL dev.erst.gridgrind.jar.sha256="${GRIDGRIND_JAR_SHA256}"
LABEL org.opencontainers.image.title="GridGrind"
LABEL org.opencontainers.image.description=".xlsx workbook automation from a JSON request"
LABEL org.opencontainers.image.version="${GRIDGRIND_VERSION}"
LABEL org.opencontainers.image.revision="${GRIDGRIND_REVISION}"
LABEL org.opencontainers.image.vendor="Ervins Strauhmanis"
LABEL org.opencontainers.image.source="https://github.com/resoltico/GridGrind"
LABEL org.opencontainers.image.documentation="https://github.com/resoltico/GridGrind/blob/main/README.md"
LABEL org.opencontainers.image.base.name="docker.io/library/eclipse-temurin:27.0.1.1_4-jdk-resolute"
LABEL org.opencontainers.image.source-info="https://github.com/resoltico/GridGrind/releases/tag/v${GRIDGRIND_VERSION}"
LABEL org.opencontainers.image.corresponding-source="ghcr.io/resoltico/gridgrind:${GRIDGRIND_VERSION}-sources"

ARG GRIDGRIND_UID=65532
ARG GRIDGRIND_GID=65532

RUN groupadd --system --gid "${GRIDGRIND_GID}" gridgrind \
    && useradd --system --no-create-home --uid "${GRIDGRIND_UID}" --gid gridgrind --home-dir /home/gridgrind gridgrind \
    && install -d -o gridgrind -g gridgrind /home/gridgrind /work \
    && install -d -m 1777 /tmp/gridgrind-home /tmp/gridgrind-cache /tmp/gridgrind-cache/fontconfig
ENV HOME=/tmp/gridgrind-home
ENV XDG_CACHE_HOME=/tmp/gridgrind-cache

WORKDIR /work

COPY --chown=gridgrind:gridgrind gridgrind.jar /app/gridgrind.jar
RUN printf '%s  /app/gridgrind.jar\n' "${GRIDGRIND_JAR_SHA256}" | sha256sum --check --status

# Legal files are also embedded in META-INF/ inside gridgrind.jar.
# Copying them to the image filesystem makes them discoverable without unpacking the JAR.
COPY LICENSE /usr/share/doc/gridgrind/LICENSE
COPY PROJECT-NOTICE.md /usr/share/doc/gridgrind/PROJECT-NOTICE.md
COPY LICENSE-COMMERCIAL.md /usr/share/doc/gridgrind/LICENSE-COMMERCIAL.md
COPY NOTICE /usr/share/doc/gridgrind/NOTICE
COPY PATENTS.md /usr/share/doc/gridgrind/PATENTS.md
COPY LICENSE-APACHE-2.0 /usr/share/doc/gridgrind/LICENSE-APACHE-2.0
COPY LICENSE-BSD-2-CLAUSE /usr/share/doc/gridgrind/LICENSE-BSD-2-CLAUSE
COPY LICENSE-BSD-3-CLAUSE /usr/share/doc/gridgrind/LICENSE-BSD-3-CLAUSE

USER gridgrind:gridgrind

# Arguments select an explicit GridGrind subcommand, such as help or run.
ENTRYPOINT ["java", "-jar", "/app/gridgrind.jar"]
