package dev.erst.gridgrind.core.semantics;

import java.text.Normalizer;
import java.util.Objects;
import java.util.function.Function;

/** Resolves observed identifiers in an already scoped set of candidates. */
public final class StoredIdentifier {
  private StoredIdentifier() {}

  /** Resolves exact spelling first, then a unique NFC, case-insensitive spelling. */
  public static <T> Resolution<T> resolve(
      String requested, Iterable<T> candidates, Function<T, String> spelling) {
    String normalized = Normalizer.normalize(requested, Normalizer.Form.NFC);
    T exact = null;
    T fallback = null;
    boolean ambiguousFallback = false;
    for (T candidate : candidates) {
      String stored = spelling.apply(candidate);
      if (requested.equals(stored)) {
        if (exact != null) return new Ambiguous<>();
        exact = candidate;
      } else if (normalized.equalsIgnoreCase(Normalizer.normalize(stored, Normalizer.Form.NFC))) {
        ambiguousFallback |= fallback != null;
        fallback = candidate;
      }
    }
    if (exact != null) return new Resolved<>(exact);
    if (ambiguousFallback) return new Ambiguous<>();
    return fallback == null ? new Missing<>() : new Resolved<>(fallback);
  }

  /** Lookup outcomes retain cardinality until the operation applies its missing-target policy. */
  public sealed interface Resolution<T> permits Resolved, Missing, Ambiguous {
    /** Returns the sole target and refuses ambiguous stored identifiers. */
    default java.util.Optional<T> unique(String description) {
      return switch (this) {
        case Resolved<T> resolved -> java.util.Optional.of(resolved.target());
        case Missing<T> _ -> java.util.Optional.empty();
        case Ambiguous<T> _ -> throw new IllegalArgumentException("Ambiguous " + description);
      };
    }
  }

  public record Resolved<T>(T target) implements Resolution<T> {
    public Resolved {
      Objects.requireNonNull(target, "resolved identifier requires a target");
    }
  }

  public record Missing<T>() implements Resolution<T> {}

  public record Ambiguous<T>() implements Resolution<T> {}
}
