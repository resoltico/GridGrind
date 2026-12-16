# Architecture

The public product modules are core, json, engine and cli. The resource-only native-provider
project supplies the private runtime capsule and explicit compiler views. Architecture-tests
verifies compiled boundaries. The root reference tooling runs in a named module that reads
core and JSON. Fuzz is a separate root test source set.

    core <- json <- cli
      ^---- engine <- cli
    architecture-tests -> product modules

Core is POI-free and Jackson-free. It owns vocabulary, validated scalar values, authored
specs, patches, factual reports, source-bearing resolved values, executable plans, grants,
semantic rules, discovery and metadata. JSON derives union registration and schemas from
that metadata, while its tolerant parser retains syntax findings and independently valid
fragments for complete diagnosis.

Engine admits a plan, binds only authorized inputs, resolves semantic selectors into concrete
targets and executes core operations. Native POI/OOXML mechanics stay in unexported engine
integration packages. Only engine.api is exported. Execution backends consume the canonical plan and
publish capabilities from one pure declaration; routing, validation and help use that declaration.
Static admission runs outside the provider realm. Each bound invocation owns an isolated
native provider realm, fixed formatting context and admitted scratch resources. Parent-classpath POI classes and embedding-host defaults remain unchanged.
The [capsule producer](../native-provider/README.md) owns source-pinned repairs, provenance and
matching source/legal resources; the engine owns loading and lifetime.

The CLI contains command, render and IO packages. Pure recipes and matching belong to
core.discovery; workspace materialization is a host responsibility. Source-backed inputs
become resolved values before execution. The engine has no separate public model mirror.

JPMS enforces readability and exports. ArchUnit protects native-type confinement, generic API
signatures and package/lifecycle boundaries, with independent negative controls. Chart sources
resolve workbook references and scalar caches below plot authoring and readback. Runtime tests,
POI parity, property tests, the golden corpus and deterministic fuzz replay exercise behavior.
Coverage and mutation scores are advisory.

Distribution has its own boundary around the retained product JAR. The
[Go installer module](../release/installer) owns archive intake, activation, command publication
and removal. Its platform adapters enforce filesystem authority and Windows PATH changes.
The [release tooling](../release_tooling) builds and verifies the packages and binds their
artifact identities to the release target table. The [distribution threat model](DISTRIBUTION_THREAT_MODEL.md)
covers these responsibilities.

[Model vocabulary](../core/VOCABULARY.md), [execution](EXECUTION_MODEL.md),
[development](DEVELOPER.md) and [generated reference](reference/README.md) describe the
supported contracts and verification entrypoints.
