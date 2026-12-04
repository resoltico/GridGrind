import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.engine.api.GridGrindEngine;
import dev.erst.gridgrind.engine.api.GridGrindRequestInputs;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.lang.ref.WeakReference;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Collections;
import java.util.IdentityHashMap;
import java.util.List;
import java.util.Locale;
import java.util.TimeZone;
import java.util.concurrent.atomic.AtomicReference;

public class GridGrindProviderProbe {
  public static void main(String[] args) throws Exception {
    Path root = Path.of(args[0]).toRealPath();
    Path scratch = Files.createTempDirectory(root, "provider-scratch-");
    try {
      var realms = runCases(root, scratch);
      for (int attempt = 0; attempt < 8; attempt++) {
        System.gc();
        Thread.sleep(25);
        if (realms.stream().allMatch(ref -> ref.get() == null)) break;
      }
      require(realms.stream().allMatch(ref -> ref.get() == null), "A provider realm remained reachable");
      System.out.println("{\"protocolVersion\":1,\"invocations\":8,\"isolatedRealms\":8,"
          + "\"retainedRealms\":0,\"scratchEmpty\":true,\"hostStatePreserved\":true}");
    } finally {
      Files.delete(scratch);
    }
  }

  private static List<WeakReference<ClassLoader>> runCases(Path root, Path scratch) throws Exception {
    var plan = GridGrindJson.readRequest(Files.readAllBytes(root.resolve("provider.json")));
    var grant = GridGrindJson.readGrant(Files.readAllBytes(root.resolve("full-grant.json")), root);
    var inputs = new GridGrindRequestInputs(root, scratch, grant);
    var executor = GridGrindEngine.requestExecutor();
    var realms = Collections.newSetFromMap(new IdentityHashMap<ClassLoader, Boolean>());
    var weak = new ArrayList<WeakReference<ClassLoader>>();
    Locale locale = Locale.getDefault();
    TimeZone zone = TimeZone.getDefault();
    ClassLoader context = Thread.currentThread().getContextClassLoader();
    require(locale.toLanguageTag().equals("lv-LV") && zone.getID().equals("Pacific/Auckland"),
        "Host locale/time zone fixture did not apply");
    for (int run = 0; run < 8; run++) {
      var observed = new AtomicReference<ClassLoader>();
      var result = executor.execute(plan, inputs, event -> {
        if (observed.get() == null) {
          observed.set(StackWalker.getInstance(StackWalker.Option.RETAIN_CLASS_REFERENCE)
              .walk(frames -> frames
                  .filter(frame -> frame.getClassName().equals("dev.erst.gridgrind.engine.runtime.NativeEnginePort"))
                  .map(frame -> frame.getDeclaringClass().getClassLoader())
                  .findFirst().orElse(null)));
        }
      });
      require(result instanceof WorkbookResult.Success, "Provider execution failed: " + result);
      ClassLoader realm = observed.get();
      require(realm != null && realm != GridGrindEngine.class.getClassLoader() && realms.add(realm),
          "Provider realm was missing, shared with the host, or reused");
      weak.add(new WeakReference<>(realm));
      require(locale.equals(Locale.getDefault()) && zone.equals(TimeZone.getDefault())
              && context == Thread.currentThread().getContextClassLoader(),
          "Provider changed host defaults");
      try (var files = Files.list(scratch)) {
        require(files.findAny().isEmpty(), "Provider left scratch files");
      }
    }
    return weak;
  }

  private static void require(boolean valid, String message) {
    if (!valid) throw new IllegalStateException(message);
  }
}
