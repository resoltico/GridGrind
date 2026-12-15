package dev.erst.gridgrind.core.model.security;

import dev.erst.gridgrind.core.source.SecretLineEnding;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.vocabulary.TextValidation;
import java.util.Objects;
import java.util.Optional;

/** Explicit OOXML package-open security alternatives for plain and encrypted workbook sources. */
public sealed interface ResolvedOpenSecurity
    permits ResolvedOpenSecurity.Unencrypted, ResolvedOpenSecurity.Encrypted {

  /** Opens a plain `.xlsx` workbook with no decryption password. */
  record Unencrypted() implements ResolvedOpenSecurity {}

  /** Opens an encrypted OOXML workbook using the supplied verified password candidate. */
  record Encrypted(String password, Optional<SecretReference> reference)
      implements ResolvedOpenSecurity {
    public Encrypted {
      password = TextValidation.requireNonBlank(password, "password");
      Objects.requireNonNull(reference, "reference must not be null");
    }

    /** Opens a package with a directly supplied password candidate. */
    public Encrypted(String password) {
      this(password, Optional.empty());
    }

    /** Returns the reference ID when its resolved password ends with a line break. */
    public Optional<String> trailingLineBreakReferenceId() {
      return SecretLineEnding.isLineBreak(password.charAt(password.length() - 1))
          ? reference.map(SecretReference::id)
          : Optional.empty();
    }

    @Override
    public String toString() {
      return "Encrypted[password=redacted]";
    }
  }
}
