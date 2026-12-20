package dev.erst.gridgrind.json.codec;

import dev.erst.gridgrind.core.grant.AcceptancePolicy;
import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.vocabulary.ProtocolVersion;
import java.util.List;

/** Wire envelope for host authority. Typed grants contain only authority. */
record GrantDocument(
    @com.fasterxml.jackson.annotation.JsonProperty(required = true) ProtocolVersion protocolVersion,
    @com.fasterxml.jackson.annotation.JsonProperty(required = true) long maxInputSnapshotBytes,
    List<ExecutionGrant.ReadAuthority> readableResources,
    List<String> operationIds,
    ExecutionGrant.WorkbookTargetAuthority targetAuthority,
    ExecutionGrant.PublicationAuthority publicationAuthority,
    List<SecretReference> allowedSecretReferences,
    AcceptancePolicy acceptancePolicy) {

  static GrantDocument from(ExecutionGrant grant) {
    return new GrantDocument(
        ProtocolVersion.CURRENT,
        grant.maxInputSnapshotBytes(),
        grant.readableResources(),
        grant.operationIds(),
        grant.targetAuthority(),
        grant.publicationAuthority(),
        grant.allowedSecretReferences(),
        grant.acceptancePolicy());
  }

  ExecutionGrant grant() {
    return new ExecutionGrant(
        maxInputSnapshotBytes,
        readableResources,
        operationIds,
        targetAuthority,
        publicationAuthority,
        allowedSecretReferences,
        acceptancePolicy);
  }
}
