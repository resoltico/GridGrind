import java.io.BufferedWriter;
import java.io.IOException;
import java.io.OutputStream;
import java.net.URI;
import java.nio.charset.StandardCharsets;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.security.DigestInputStream;
import java.security.MessageDigest;
import java.security.NoSuchAlgorithmException;
import java.util.HexFormat;
import java.util.List;

/** Measures the running JRE's logical module contents and its pre-link build inputs. */
public final class OpenJdkModuleHashes {
    private static final int MAX_MODULE_REPORTS = 64;
    private static final HexFormat HEX = HexFormat.of();

    private record FileHash(long size, String sha256) {}

    private OpenJdkModuleHashes() {}

    public static void main(String[] args) throws IOException, NoSuchAlgorithmException {
        if (args.length != 3) {
            throw new IllegalArgumentException("Expected an entry manifest, JMOD directory, and link inputs directory.");
        }
        Path modules = FileSystems.getFileSystem(URI.create("jrt:/")).getPath("/modules");
        Path jmods = Path.of(args[1]);
        Path linkInputs = Path.of(args[2]);
        List<Path> modulePaths;
        try (var list = Files.list(modules)) {
            modulePaths = list.sorted().toList();
        }
        MessageDigest imageDigest = newDigest();
        try (BufferedWriter entries = Files.newBufferedWriter(Path.of(args[0]), StandardCharsets.UTF_8,
                StandardOpenOption.CREATE_NEW, StandardOpenOption.WRITE)) {
            entries.write("module\tpath\tbytes\tsha256\n");
            int moduleCount = 0;
            for (Path module : modulePaths) {
                String moduleName = module.getFileName().toString();
                MessageDigest moduleDigest = newDigest();
                List<Path> resources;
                try (var paths = Files.walk(module)) {
                    resources = paths.filter(Files::isRegularFile).sorted().toList();
                }
                for (Path resource : resources) {
                    String name = module.relativize(resource).toString();
                    if (name.indexOf('\t') >= 0 || name.indexOf('\r') >= 0 || name.indexOf('\n') >= 0) {
                        throw new IOException("Unexpected control character in JRT resource name.");
                    }
                    FileHash content = measure(resource);
                    String row = name + "\t" + content.size() + "\t" + content.sha256() + "\n";
                    moduleDigest.update(row.getBytes(StandardCharsets.UTF_8));
                    entries.write(moduleName + "\t" + row);
                }
                String jrtHash = HEX.formatHex(moduleDigest.digest());
                FileHash jmod = measure(jmods.resolve(moduleName + ".jmod"));
                String summary = moduleName + "\t" + resources.size() + "\t" + jrtHash;
                imageDigest.update((summary + "\n").getBytes(StandardCharsets.UTF_8));
                if (++moduleCount <= MAX_MODULE_REPORTS) {
                    System.out.println("OpenJDK module " + summary + "\tJMOD SHA-256 " + jmod.sha256());
                }
            }
        }
        System.out.println("OpenJDK JRT modules " + modulePaths.size() + ", first "
                + Math.min(modulePaths.size(), MAX_MODULE_REPORTS) + " reported, contents SHA-256 "
                + HEX.formatHex(imageDigest.digest()));
        for (String name : List.of("classlist", "default_jli_trace.txt")) {
            Path input = linkInputs.resolve(name);
            String evidence = Files.exists(input) ? "SHA-256 " + measure(input).sha256() : "absent";
            System.out.println("OpenJDK link input " + name + " " + evidence);
        }
    }

    private static MessageDigest newDigest() throws NoSuchAlgorithmException {
        return MessageDigest.getInstance("SHA-256");
    }

    private static FileHash measure(Path path) throws IOException, NoSuchAlgorithmException {
        MessageDigest digest = newDigest();
        try (var input = new DigestInputStream(Files.newInputStream(path), digest)) {
            long size = input.transferTo(OutputStream.nullOutputStream());
            return new FileHash(size, HEX.formatHex(digest.digest()));
        }
    }
}
