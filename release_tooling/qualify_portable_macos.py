#!/usr/bin/env python3
"""Exercise a verified portable candidate against its retained JAR on native Apple Silicon."""

import argparse
import hashlib
import json
import platform
import plistlib
import shutil
import stat
import subprocess
import tempfile
import uuid
import zipfile
from pathlib import Path

from release_tooling import java27_qualification
from release_tooling import portable_archive as archives
from release_tooling import portable_macos as portable
from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.portable_macos_evidence import verify_occupied_response
from release_tooling.portable_workbook_evidence import security_inputs, workbooks

FLAGS = java27_qualification.FLAGS
GRANT = java27_qualification.grant


def write(path, data):
    path.write_bytes(archives.encoded(data))


def result(output, run_root):
    return java27_qualification.portable_evidence(json.loads(output), str(run_root))


def workbook_parts(path, generated_setup_id=None):
    with zipfile.ZipFile(path) as workbook:
        parts = {}
        for name in sorted(workbook.namelist()):
            contents = workbook.read(name)
            if generated_setup_id and name == "xl/drawings/vmlDrawing0.vml":
                identifier = generated_setup_id.encode("ascii")
                archives.require(contents.count(identifier) == 1, "Generated signature ID differs from the VML witness")
                contents = contents.replace(identifier, b"<generated-setup-id>")
            parts[name] = hashlib.sha256(contents).hexdigest()
    return parts


def final_field_control(jdk, runtime, scratch, evidence, env):
    probe_dir = scratch / "field-control"
    probe_dir.mkdir()
    source = probe_dir / "FinalFieldControl.java"
    source.write_text("""public class FinalFieldControl {
    public final int value;

    public FinalFieldControl() { value = 1; }

    public static void main(String[] args) throws Exception {
        FinalFieldControl object = new FinalFieldControl();
        var field = FinalFieldControl.class.getDeclaredField("value");
        field.setAccessible(true);
        field.setInt(object, 2);
        System.out.println(field.getInt(object));
    }
}
""")
    subprocess.run([jdk / "bin/javac", "-d", probe_dir, source], check=True, env=env, timeout=30)
    command = [runtime / "bin/java", "--illegal-final-field-mutation=deny"]
    for label, flags in [("denied", []), ("allowed", ["--enable-final-field-mutation=ALL-UNNAMED"])]:
        proc = subprocess.run(
            [*command, *flags, "-cp", probe_dir, "FinalFieldControl"], env=env, capture_output=True, timeout=30
        )
        (evidence / f"field-{label}.stdout").write_bytes(proc.stdout)
        (evidence / f"field-{label}.stderr").write_bytes(proc.stderr)
        if label == "denied":
            archives.require(
                proc.returncode != 0
                and not proc.stdout
                and b"IllegalAccessException" in proc.stderr
                and b"final field" in proc.stderr,
                "Final field mutation was not independently refused",
            )
        else:
            archives.require(
                proc.returncode == 0 and proc.stdout == b"2\n" and not proc.stderr,
                "Final field positive control did not succeed",
            )


def qualification(label, command, runtime, root, evidence, *, launcher):
    home = root / "empty home"
    home.mkdir()
    env = {"HOME": str(home), "PATH": "/nonexistent", "JAVA_HOME": "/broken-host-java", "LC_ALL": "en_US.UTF-8"}
    traces = evidence / label
    traces.mkdir()

    def run(name, args, stdin=None, status=0, options=""):
        vm_log = traces / f"{name}.vm.log"
        flags = [*FLAGS, f"-Xlog:arguments=info:file={vm_log}", "-Duser.language=lv", "-Duser.country=LV"]
        run_env = {**env, "JDK_JAVA_OPTIONS": " ".join(f'"{flag}"' for flag in flags) + " " + options}
        process = subprocess.run(
            [*command, *args],
            cwd=root,
            env=run_env,
            input=stdin,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=90,
        )
        (traces / f"{name}.stdout").write_bytes(process.stdout)
        (traces / f"{name}.stderr").write_bytes(process.stderr)
        archives.require(
            (process.returncode == status if status is not None else process.returncode != 0),
            f"{label} {name} unexpected exit {process.returncode}",
        )
        if not options.startswith("--gridgrind-invalid"):
            trace = vm_log.read_text()
            archives.require(
                all(flag in trace for flag in FLAGS[-2:]) and "jvm_args:" in trace,
                f"{label} {name} did not apply both JVM denial flags",
            )
        return process

    evidence_rows = {}
    for name, (args, backend) in java27_qualification.WORKLOADS.items():
        process = run(name, args, options="-XshowSettings:properties" if name == "startup" else "")
        decoded = result(process.stdout, root)
        if backend:
            archives.require(
                decoded["status"] == "SUCCEEDED"
                and decoded["evidence"]["admission"]["executionStrategy"]["backend"] == backend,
                f"{label} {name} did not use {backend}",
            )
        elif name == "static":
            archives.require(decoded["valid"], f"{label} static doctor was invalid")
        else:
            settings = process.stderr.decode()
            archives.require(
                f"java.home = {runtime}" in settings
                and "os.arch = aarch64" in settings
                and "user.language = lv" in settings
                and "user.country = LV" in settings,
                f"{label} private Java identity or locale was not applied",
            )
        evidence_rows[name] = decoded
    evidence_rows["stream-workbook"] = workbook_parts(root / "stream.xlsx")
    archives.require(len(evidence_rows["stream-workbook"]) > 4, "Streaming workbook parts are missing")
    with zipfile.ZipFile(root / "stream.xlsx") as workbook:
        archives.require(
            workbook.read("xl/worksheets/sheet1.xml").count(b"<row ") == 1203, "Unexpected streaming row count"
        )
    bound = run("bound", ["doctor", "--request", "full.json", "--grant", "full-grant.json"])
    evidence_rows["bound"] = result(bound.stdout, root)
    archives.require(evidence_rows["bound"]["valid"], f"{label} bound doctor was invalid")
    relative = "workflow µ [$;()]"
    recipe = ["recipe", "materialize", "CUSTOM_XML", "--workspace", relative]
    published = run("native-recipe", recipe)
    archives.require((root / relative).is_dir(), "Native recipe did not publish to the relative destination")
    evidence_rows["native-recipe"] = result(published.stdout, root)
    files = {
        path.relative_to(root / relative).as_posix(): archives.digest(path)
        for path in (root / relative).rglob("*")
        if path.is_file()
    }
    occupied = run("recipe-occupied", recipe, status=2)
    collision = result(occupied.stdout, root)
    problem = collision["problems"][0]
    archives.require(
        problem["message"] == f"Workspace already exists: {root / relative}", "Wrong recipe collision reason"
    )
    problem["message"] = problem["message"].replace(str(root), "<trial>", 1)
    evidence_rows["recipe-occupied"] = collision
    archives.require(
        files
        == {
            path.relative_to(root / relative).as_posix(): archives.digest(path)
            for path in (root / relative).rglob("*")
            if path.is_file()
        },
        "Recipe collision changed files",
    )
    evidence_rows["recipe-files"] = files
    request = ["run", "--request", "-", "--execution-root", ".", "--grant", "full-grant.json"]
    stdin = run("stdin", request, stdin=(root / "full.json").read_bytes())
    archives.require(result(stdin.stdout, root)["status"] == "SUCCEEDED", "Stdin plan failed")
    evidence_rows["stdin"] = result(stdin.stdout, root)
    conflict = run("stdin-conflict", request, stdin=(root / "stdin-conflict.json").read_bytes(), status=2)
    archives.require(b"STANDARD_INPUT" in conflict.stdout, "Stdin authority conflict was not the expected refusal")
    evidence_rows["stdin-conflict"] = result(conflict.stdout, root)
    full = java27_qualification.WORKLOADS["full"][0]
    response = run("occupied-response", [*full, "--response", "occupied.json"], status=2)
    diagnostics = [
        line for line in response.stderr.splitlines() if not line.startswith(b"NOTE: Picked up JDK_JAVA_OPTIONS:")
    ]
    collision = result(response.stdout, root)
    verify_occupied_response(collision, root / "occupied.json")
    problem = collision["problems"][0]
    problem["message"] = problem["message"].replace(str(root), "<trial>", 1)
    evidence_rows["occupied-response"] = collision
    archives.require(
        (root / "occupied.json").read_text() == "caller-owned response" and not diagnostics,
        "Occupied response did not preserve the caller-owned file and refusal contract",
    )
    broken = run(
        "invalid-zip",
        ["run", "--request", "broken.json", "--grant", "broken-grant.json", "--temp-root", "owned-temp"],
        status=1,
    )
    archives.require(
        not list((root / "owned-temp").iterdir()) and (root / "broken.xlsx").read_bytes() == b"PK\x03\x04truncated-zip",
        "Invalid ZIP did not leave the requested scratch parent and source intact",
    )
    evidence_rows["invalid-zip"] = result(broken.stdout, root)
    font = run("font", ["run", "--request", "font.json", "--grant", "font-grant.json"])
    archives.require(
        b"BudgetSignature" in font.stdout and result(font.stdout, root)["status"] == "SUCCEEDED",
        "Font-backed signature plan failed",
    )
    font_output = result(font.stdout, root)
    font_workbook = root / "font.xlsx"
    publication = font_output["persistence"]["publication"]
    archives.require(
        publication["sha256"] == archives.digest(font_workbook)
        and publication["byteSize"] == font_workbook.stat().st_size,
        "Font workbook publication witness differs",
    )
    setup = font_output["inspections"][0]["drawingObjects"][0]["setup"]
    setup_id = setup["setupId"]
    archives.require(uuid.UUID(setup_id).version == 4, "Font workbook is missing a generated signature setup ID")
    setup["setupId"] = "<generated-setup-id>"
    publication["sha256"] = "<verified-raw-sha256>"
    publication["byteSize"] = "<verified-raw-size>"
    evidence_rows["font"] = font_output
    evidence_rows["font-workbook"] = workbook_parts(font_workbook, setup_id)
    key = security_inputs(root)
    process = subprocess.run(
        [
            runtime / "bin/keytool",
            "-genkeypair",
            "-alias",
            "fixture",
            "-keyalg",
            "RSA",
            "-keysize",
            "2048",
            "-storetype",
            "PKCS12",
            "-keystore",
            "signer.p12",
            "-storepass:file",
            key,
            "-dname",
            "CN=GridGrind synthetic fixture",
            "-validity",
            "2",
        ],
        env=env,
        cwd=root,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=30,
    )
    (traces / "keytool.stderr").write_bytes(process.stderr)
    process.check_returncode()
    for action in ("encrypt", "decrypt"):
        process = run(
            action,
            [
                "run",
                "--request",
                action + ".json",
                "--grant",
                action + "-grant.json",
                "--secrets-provider",
                "fixture-secrets",
            ],
        )
        payload = result(process.stdout, root)
        archives.require(payload["status"] == "SUCCEEDED", f"{label} {action} failed")
    security = payload["inspections"][0]["security"]
    archives.require(
        security["encryption"]["type"] == "ENCRYPTED"
        and len(security["signatures"]) == 1
        and security["signatures"][0]["state"] == "VALID",
        "Encrypted workbook signature failed revalidation",
    )
    evidence_rows["security"] = {
        "encryption": security["encryption"]["type"],
        "signature": security["signatures"][0]["state"],
    }
    if launcher:
        rejected = run("jvm-override", ["version", "--format", "structured"], status=1, options="--gridgrind-invalid")
        archives.require(
            not rejected.stdout and b"Unrecognized option" in rejected.stderr, "JVM options override did not reach Java"
        )
    return evidence_rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--candidate", type=Path, required=True)
    parser.add_argument("--receipt-sha256", required=True, help="Trusted candidate receipt SHA-256")
    parser.add_argument("--jdk-home", type=Path, required=True)
    parser.add_argument("--evidence", type=Path, required=True)
    args = parser.parse_args()
    os_identity = subprocess.check_output(["/usr/bin/sw_vers"], text=True).strip()
    candidate = args.candidate.resolve()
    jdk = args.jdk_home.resolve()
    evidence = args.evidence.resolve()
    evidence.mkdir()
    receipt_file = candidate / portable.RECEIPT
    archives.check_file(receipt_file, args.receipt_sha256)
    archives.require(receipt_file.stat().st_size <= 16 * 1024, "Invalid candidate receipt size")
    receipt = json.loads(receipt_file.read_bytes())
    version = receipt["package"]["version"]
    archives.require(
        archives.VERSION.fullmatch(version)
        and len(version) <= 64
        and receipt["archive"] == f"gridgrind-{version}-macos-arm64.tar.gz"
        and receipt["installer"] == portable.INSTALLER,
        "Invalid portable candidate identity",
    )
    archive = candidate / receipt["archive"]
    installer = candidate / portable.INSTALLER
    archives.check_file(archive, receipt["package"]["archiveSha256"])
    archives.check_file(installer, receipt["installerSha256"])
    identity = vendor_sources.release_properties((jdk / "release").read_text())
    archives.require(
        identity["JAVA_RUNTIME_VERSION"] == receipt["runtime"]["version"]
        and identity["IMAGE_TYPE"] == "JDK"
        and identity["BUILD_SOURCE"] == "git:" + receipt["runtime"]["buildCommit"]
        and receipt["runtime"]["sourceCommit"].startswith(identity["SOURCE"].rsplit(":", 1)[-1]),
        "Full reference JDK differs from the bundled Java tuple",
    )
    with tempfile.TemporaryDirectory(dir="/private/tmp", prefix="gridgrind-qualify-") as scratch:
        scratch = Path(scratch)
        received = scratch / "received assets"
        received.mkdir()
        saved = received / installer.name
        saved_archive = received / archive.name
        shutil.copyfile(installer, saved)
        saved.chmod(0o700)
        shutil.copyfile(archive, saved_archive)
        archives.check_file(saved, receipt["installerSha256"])
        archives.check_file(saved_archive, receipt["package"]["archiveSha256"])
        saved_mode = stat.S_IMODE(saved.stat().st_mode)
        archives.require(saved_mode == 0o700, "Expected a detached executable with account-only permissions")
        transported = archives.extract(saved_archive, scratch, "gridgrind-" + receipt["package"]["version"])
        portable.verify_signature(transported / "runtime")
        jar = transported / "lib/gridgrind.jar"
        archives.check_file(jar, receipt["package"]["jarSha256"])
        bin_dir = scratch / "command dir µ [$;()]"
        bin_dir.mkdir()
        state = scratch / "GridGrind data"
        environment = {"HOME": str(scratch), "PATH": "/nonexistent", "JAVA_HOME": "/broken-host-java"}
        install = subprocess.run(
            [saved, "install", "--archive", saved_archive, "--data-dir", state, "--bin-dir", bin_dir],
            env=environment,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            timeout=120,
        )
        (evidence / "install.log").write_bytes(install.stdout)
        install.check_returncode()
        launcher = bin_dir / "gridgrind"
        installed = launcher.resolve().parents[1]
        expected = receipt["package"]["version"] + "-" + receipt["package"]["archiveSha256"]
        archives.require(
            installed == state / "generations" / expected, "The launcher resolved outside the verified generation"
        )
        before_inventory = archives.inventory(installed)
        active = state / "active"
        before_selector = [(link.lstat().st_ino, link.readlink()) for link in (launcher, active)]
        nested = subprocess.run(
            [saved, "install", "--archive", saved_archive, "--data-dir", installed / "lib" / "new data"],
            cwd=scratch,
            env=environment,
            capture_output=True,
            timeout=30,
        )
        (evidence / "nested-install.log").write_bytes(nested.stdout + nested.stderr)
        archives.require(
            nested.returncode == 1
            and not (installed / "lib" / "new data").exists()
            and archives.inventory(installed) == before_inventory
            and [(link.lstat().st_ino, link.readlink()) for link in (launcher, active)] == before_selector,
            "Nested installation refusal changed the outer inventory or selector",
        )
        java_home = installed / "runtime/Contents/Home"
        portable.verify_signature(installed / "runtime")
        (evidence / "codesign.txt").write_bytes(
            subprocess.check_output(
                ["/usr/bin/codesign", "-dv", "--verbose=4", installed / "runtime"], stderr=subprocess.STDOUT
            )
        )
        filesystem = subprocess.check_output(["/bin/df", "-P", scratch], text=True)
        device = filesystem.splitlines()[1].split()[0]
        volume = plistlib.loads(subprocess.check_output(["/usr/sbin/diskutil", "info", "-plist", device], timeout=30))
        process = platform.machine()
        host = {
            "system": "macOS",
            "release": platform.mac_ver()[0],
            "build": subprocess.check_output(["/usr/bin/sw_vers", "-buildVersion"], text=True).strip(),
            "machine": process,
            "process": process,
            "filesystem": volume["FilesystemType"],
            "native": process == "arm64",
        }
        archives.require(host["filesystem"] == "apfs" and host["native"], "Expected native Apple Silicon on APFS")
        write(
            evidence / "identity.json",
            {
                "os": os_identity,
                "filesystem": filesystem,
                "host": host,
                "candidate": receipt,
                "jdk": identity["JAVA_RUNTIME_VERSION"],
                "savedInstallerMode": f"{saved_mode:04o}",
                "installerExecution": "native",
            },
        )
        for name in ("full-jdk", "installed", "extracted"):
            workbooks(scratch / name)
        reference = qualification(
            "full-jdk", [jdk / "bin/java", "-jar", jar], jdk, scratch / "full-jdk", evidence, launcher=False
        )
        actual = qualification("installed", [launcher], java_home, scratch / "installed", evidence, launcher=True)
        extracted = qualification(
            "extracted",
            [transported / "bin/gridgrind"],
            transported / "runtime/Contents/Home",
            scratch / "extracted",
            evidence,
            launcher=True,
        )
        for report, observations in (("full-jdk", reference), ("installed", actual), ("extracted", extracted)):
            write(evidence / (report + ".json"), observations)
        for label in reference:
            archives.require(
                reference[label] == actual[label] == extracted[label], f"JDK and portable evidence differ for {label}"
            )
        direct = subprocess.run(
            [transported / "bin/gridgrind", "version", "--format", "structured"],
            cwd=scratch / "installed",
            env=environment,
            capture_output=True,
            timeout=30,
            check=True,
        )
        archives.require(
            json.loads(direct.stdout) == actual["startup"] and not direct.stderr, "Extracted launcher differs"
        )
        denial = subprocess.run(
            [
                java_home / "bin/java",
                *FLAGS,
                "-cp",
                jar,
                "dev.erst.gridgrind.cli.App",
                "recipe",
                "materialize",
                "CUSTOM_XML",
                "--workspace",
                "denied",
            ],
            cwd=scratch,
            env=environment,
            capture_output=True,
            timeout=45,
        )
        (evidence / "native-denial.stdout").write_bytes(denial.stdout)
        (evidence / "native-denial.stderr").write_bytes(denial.stderr)
        archives.require(
            denial.returncode == 2 and b"requires native access" in denial.stdout and not (scratch / "denied").exists(),
            "Native recipe denial control did not refuse publication",
        )
        final_field_control(jdk, java_home, scratch, evidence, environment)
        saved_archive.unlink()
        removal = subprocess.run(
            [saved, "uninstall", "--data-dir", state],
            cwd=scratch,
            env=environment,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            timeout=120,
        )
        (evidence / "removal.log").write_bytes(removal.stdout)
        removal.check_returncode()
        archives.require(
            removal.stdout == b"GridGrind was removed.\n"
            and not list(bin_dir.iterdir())
            and (not state.exists() or not list(state.iterdir()))
            and (scratch / "installed/stream.xlsx").is_file(),
            "Offline removal changed caller-owned files or left owned state",
        )
        print(f"Passed {len(reference)} exact or run-local-normalized comparisons and both JVM denial controls.")


if __name__ == "__main__":
    main()
