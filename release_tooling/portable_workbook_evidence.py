"""Validate the workbook controls currently implemented for Linux native qualification."""

import gzip
import hashlib
import json
import re
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import PurePosixPath

from release_tooling import java27_qualification
from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.portable_archive import PINS_FILE, ROOT, archive_members, encoded
from release_tooling.portable_targets import asset_names
from release_tooling.release_candidate import canonical, digest, exact, read_json, require, sha_file

RECIPE_WORKSPACE = "workflow µ [$;()]"
OCCUPIED_WORKSPACE = "occupied-workspace"
OCCUPIED_MARKER = b"GridGrind caller-owned marker\n"
OCCUPIED_RESPONSE = "occupied.json"
OCCUPIED_RESPONSE_MARKER = b"caller-owned response"
RECIPE_FILES = (
    "custom-xml-assets/custom-xml-mapping.xlsx",
    "custom-xml-assets/custom-xml-update.xml",
    "custom-xml-request.json",
)
PROVIDER_CLASSES = "/native/assets/provider"
PROVIDER_MAIN = "GridGrindProviderProbe"
STRICT_PROBE = "StrictJvmProbe"
STRICT_OVERRIDES = ["--illegal-native-access=allow", "--illegal-final-field-mutation=allow"]
STRICT_DENIALS = {"native": b"java.lang.IllegalCallerException", "field": b"java.lang.IllegalAccessException"}
LOCALE_FLAGS = ["-Duser.language=lv", "-Duser.country=LV", "-Duser.timezone=Pacific/Auckland"]
WORKLOADS = {
    **java27_qualification.WORKLOADS,
    "bound": (["doctor", "--request", "full.json", "--grant", "full-grant.json"], None),
    "response-occupied": (["doctor", "--request", "static.json", "--response", OCCUPIED_RESPONSE], None),
    "invalid-zip": (
        ["run", "--request", "broken.json", "--grant", "broken-grant.json", "--temp-root", "owned-temp"],
        None,
    ),
    "native-recipe": (["recipe", "materialize", "CUSTOM_XML", "--workspace", RECIPE_WORKSPACE], None),
    "recipe-occupied": (["recipe", "materialize", "CUSTOM_XML", "--workspace", OCCUPIED_WORKSPACE], None),
    "font": (["run", "--request", "font.json", "--grant", "font-grant.json"], "FULL_XSSF"),
    "encrypt": (
        ["run", "--request", "encrypt.json", "--grant", "encrypt-grant.json", "--secrets-provider", "fixture-secrets"],
        "FULL_XSSF",
    ),
    "decrypt": (
        ["run", "--request", "decrypt.json", "--grant", "decrypt-grant.json", "--secrets-provider", "fixture-secrets"],
        "FULL_XSSF",
    ),
    "provider": ([], None),
}
ROUTES = ("direct", "installed")
BINDING_KEYS = ("identity", "target", "stage", "jarSha256", "host", "archive", "installer")
EVIDENCE_FOLDER = "evidence/workbook-comparison"
COMPARISON = EVIDENCE_FOLDER + "/comparison.json"
COMPARISON_VERSION = 4
OUTPUT_LIMIT = 4 * 1024**2
WORKBOOK_LIMIT = 1024**2
SHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
VM_LINE = re.compile(rb"\[[0-9]+\.[0-9]+s\]\[info\]\[(arguments|os *)\] ([^\x00-\x1f\x7f]+)")


def write(path, data):
    path.write_bytes(encoded(data))


def workbooks(root):
    java27_qualification.prepare(root)
    source = {"type": "FILE", "path": "source.xlsx"}
    grant = java27_qualification.grant(["GET_WORKBOOK_SUMMARY"], [source])
    invalid = json.loads((root / "full.json").read_text())
    invalid["source"]["path"] = "broken.xlsx"
    (root / "broken.xlsx").write_bytes(b"PK\x03\x04truncated-zip")
    write(root / "broken.json", invalid)
    write(
        root / "broken-grant.json",
        java27_qualification.grant(["GET_WORKBOOK_SUMMARY"], [{"type": "FILE", "path": "broken.xlsx"}]),
    )
    (root / OCCUPIED_RESPONSE).write_bytes(OCCUPIED_RESPONSE_MARKER)
    (root / "owned-temp").mkdir()
    plan = json.loads((ROOT / "examples/source-backed-input-request.json").read_text())
    title = next(step for step in plan["steps"] if step["stepId"] == "set-title-from-file")
    title["action"]["value"]["value"] = {"type": "STANDARD_INPUT"}
    write(root / "stdin-conflict.json", plan)
    write(
        root / "font-grant.json",
        java27_qualification.grant(
            ["ENSURE_SHEET", "SET_SIGNATURE_LINE", "GET_DRAWING_OBJECTS"],
            publication={"type": "SAVE_AS", "path": "font.xlsx", "ifExists": "REJECT"},
        ),
    )
    font = json.loads((ROOT / "cli/src/test/resources/container/signature.json").read_text())
    font["persistence"] = {"type": "SAVE_AS", "path": "font.xlsx", "ifExists": "REJECT"}
    font["execution"]["journal"]["level"] = "SUMMARY"
    write(root / "font.json", font)
    write(root / "full-grant.json", grant)


def security_inputs(root):
    secret = {"id": "qualification-password"}
    key_dir = root / "fixture-secrets"
    key_dir.mkdir()
    key = key_dir / secret["id"]
    key.write_text("GridGrind synthetic qualification only")
    key.chmod(0o600)
    source = {"type": "EXISTING", "path": "signed-encrypted.xlsx", "security": {"passwordRef": secret}}
    publication = {"type": "SAVE_AS", "path": source["path"], "ifExists": "REJECT"}
    write_plan = {
        "protocolVersion": 1,
        "source": {"type": "NEW"},
        "persistence": {
            **publication,
            "security": {
                "encryption": {"type": "ENCRYPT", "encryption": {"passwordRef": secret}},
                "signature": {"type": "SIGN", "signature": {"pkcs12Path": "signer.p12", "keystorePasswordRef": secret}},
            },
        },
        "steps": [
            {
                "stepId": "sheet",
                "target": {"type": "SHEET_BY_NAME", "name": "Verified"},
                "action": {"type": "ENSURE_SHEET"},
            }
        ],
    }
    read_plan = {
        "protocolVersion": 1,
        "source": source,
        "persistence": {"type": "NONE"},
        "steps": [
            {"stepId": "security", "target": {"type": "WORKBOOK_CURRENT"}, "query": {"type": "GET_PACKAGE_SECURITY"}}
        ],
    }
    write(root / "encrypt.json", write_plan)
    write(root / "decrypt.json", read_plan)
    for name, grant in [
        (
            "encrypt",
            java27_qualification.grant(["ENSURE_SHEET"], [{"type": "FILE", "path": "signer.p12"}], publication),
        ),
        ("decrypt", java27_qualification.grant(["GET_PACKAGE_SECURITY"], [{"type": "FILE", "path": source["path"]}])),
    ]:
        grant["allowedSecretReferences"] = [secret]
        write(root / f"{name}-grant.json", grant)
    return key


def binding(proof):
    return {key: proof[key] for key in BINDING_KEYS}


def expected_exit(case):
    return {"invalid-zip": 1, "recipe-occupied": 2, "response-occupied": 1}.get(case, 0)


def bounded_file(path, limit, expected=None):
    require(
        path.is_file() and not path.is_symlink() and 0 < path.stat().st_size <= limit,
        f"Missing, empty or oversized workbook evidence: {path.name}",
    )
    if expected is not None:
        require(sha_file(path) == digest(expected), f"Workbook evidence digest differs: {path.name}")
    return path


def verify_response(response, case, version):
    require(
        isinstance(response, dict)
        and type(response.get("protocolVersion")) is int
        and response["protocolVersion"] == 1,
        f"Missing structured protocol response for {case}",
    )
    if case == "startup":
        require(response.get("version") == version, "Workbook evidence reports another application version")
    elif case in ("static", "bound", "response-occupied"):
        require(response.get("valid") is True and response.get("problems") == [], f"Doctor failed: {case}")
    elif case == "native-recipe":
        require(
            response.get("planId") == "custom-xml-workflow"
            and response.get("source") == {"type": "EXISTING", "path": RECIPE_FILES[0]},
            "Recipe did not publish the expected plan",
        )
    elif case == "recipe-occupied":
        require(
            response.get("command") == "recipe materialize" and response.get("status") == "REJECTED",
            "Occupied recipe target was not refused",
        )
    elif case == "provider":
        require(
            canonical(response)
            == canonical(
                {
                    "protocolVersion": 1,
                    "invocations": 8,
                    "isolatedRealms": 8,
                    "retainedRealms": 0,
                    "scratchEmpty": True,
                    "hostStatePreserved": True,
                }
            ),
            "Provider isolation, lifetime or host preservation control failed",
        )
    elif case == "invalid-zip":
        require(
            response.get("status") == "FAILED" and response.get("problem", {}).get("code") == "WORKBOOK_NOT_OPENABLE",
            "The malformed workbook did not produce the expected refusal",
        )
    else:
        expected = WORKLOADS[case][1]
        backend = response.get("evidence", {}).get("admission", {}).get("executionStrategy", {}).get("backend")
        require(
            response.get("status") == "SUCCEEDED" and backend == expected,
            f"Workbook workload {case} did not succeed with {expected}",
        )
        if case in ("full", "event"):
            inspections = response.get("inspections")
            require(
                type(inspections) is list
                and len(inspections) == 1
                and inspections[0].get("type") == "GET_WORKBOOK_SUMMARY"
                and inspections[0].get("workbook", {}).get("sheetNames") == ["Template", "Summary"],
                f"Workbook inspection did not read the committed fixture: {case}",
            )


def trial_directory(route):
    return "/native/" + route


def strict_jvm_options(*, allow):
    return [*java27_qualification.FLAGS, *(STRICT_OVERRIDES if allow else [])]


def workbook_vm_options(cwd, case, *, runtime_trace=False):
    selectors = "arguments=info,os=info" if runtime_trace else "arguments=info"
    locale = LOCALE_FLAGS if runtime_trace else []
    reclamation = ["-XX:SoftRefLRUPolicyMSPerMB=0"] if case == "provider" else []
    return [*strict_jvm_options(allow=False), *locale, *reclamation, f"-Xlog:{selectors}:file={cwd}/{case}.vm.log"]


def verify_jvm_denial(result, feature, *, allow):
    if allow:
        require(result.returncode == 0 and result.stdout == b"allowed\n", f"Positive JVM control failed: {feature}")
    else:
        require(
            result.returncode != 0 and not result.stdout and STRICT_DENIALS[feature] in result.stderr,
            f"Independent JVM denial control failed: {feature}",
        )


def verify_vm(path, expected_jar, case, cwd, runtime_home=None):
    # HotSpot prints a flattened diagnostic, not shell-escaped argv. Match the
    # runner's complete ASCII invocation so quoting or later options cannot
    # reinterpret either denial flag or grant access to an unnamed module.
    lines = path.read_bytes().split(b"\n")
    records = [VM_LINE.fullmatch(line) for line in lines[:-1]]
    require(lines[-1] == b"" and all(records), "Malformed JVM invocation trace")
    arguments = [record[2] for record in records if record[1] == b"arguments"]
    require(len(arguments) == 5, "Malformed JVM argument records")
    header, options, executable, classpath, launcher = arguments
    require(
        header == b"VM Arguments:" and launcher == b"Launcher Type: SUN_STANDARD",
        "Unexpected JVM invocation trace records",
    )
    expected_options = (
        "jvm_args: " + " ".join(workbook_vm_options(cwd, case, runtime_trace=runtime_home is not None)) + " "
    )
    require(options == expected_options.encode("ascii"), "JVM options differ from the strict workbook runner")
    arguments, _ = WORKLOADS[case]
    entry = [PROVIDER_MAIN, cwd] if case == "provider" else [expected_jar, *arguments]
    expected_classpath = expected_jar + ":" + PROVIDER_CLASSES if case == "provider" else expected_jar
    require(
        executable == ("java_command: " + " ".join(entry)).encode("utf-8")
        and classpath == ("java_class_path (initial): " + expected_classpath).encode("ascii"),
        f"JVM invocation did not use the expected JAR and arguments for {case}",
    )
    if runtime_home is not None:
        # These records come from the same VM logger as the argument record.
        # A detached settings dump alone could be copied from another process.
        os_records = [record[2] for record in records if record[1].rstrip() == b"os"]
        library = f"shared library load of {runtime_home}/lib/libjava.so was successful".encode("ascii")
        java_loads = [
            line
            for line in os_records
            if line.startswith(b"shared library load of ") and line.endswith(b"/libjava.so was successful")
        ]
        require(java_loads == [library], f"JVM did not load the packaged Java runtime for {case}")
        processes = [
            match[1]
            for line in os_records
            if (match := re.fullmatch(rb"Initialized VM with process ID ([1-9][0-9]{0,9})", line))
        ]
        require(len(processes) == 1, "Expected one JVM process identity")
        return int(processes[0])
    require(len(records) == 5, "Unexpected records in the standalone JVM options trace")


def runtime_executable_sha(archive, version):
    root = "gridgrind-" + version
    name = root + "/runtime/bin/java"
    with gzip.open(archive, "rb") as raw:
        item = next((entry for entry in archive_members(raw, root) if entry.name == name and entry.isfile()), None)
        require(item is not None and 0 < item.size <= OUTPUT_LIMIT, "Expected the packaged Java executable")
        raw.seek(item.offset_data)
        data = raw.read(item.size)
        require(len(data) == item.size, "Truncated packaged Java executable")
    return "sha256:" + hashlib.sha256(data).hexdigest()


def verify_runtime(probe, settings, pid, home, java_sha, target, version):
    exact(probe, ("pid", "executable", "sha256"))
    require(
        type(probe["pid"]) is int
        and probe["pid"] == pid
        and probe["executable"] == home + "/bin/java"
        and probe["sha256"] == java_sha,
        "Running Java executable differs from the qualified package",
    )
    fields = {
        "java.home": home,
        "java.runtime.version": version,
        "java.vendor": "Eclipse Adoptium",
        "os.arch": {"linux-arm64": "aarch64", "linux-x64": "amd64"}[target],
        "user.language": "lv",
        "user.country": "LV",
        "user.timezone": "Pacific/Auckland",
    }
    lines = settings.read_bytes().split(b"\n")
    for key, value in fields.items():
        prefix = f"    {key} = ".encode("ascii")
        seen = [line[len(prefix) :] for line in lines if line.startswith(prefix)]
        require(seen == [value.encode("ascii")], f"Unexpected JVM property: {key}")


def require_publication(path, publication):
    require(
        publication.get("status") == "PUBLISHED"
        and type(publication.get("byteSize")) is int
        and publication["byteSize"] == path.stat().st_size
        and publication.get("sha256") == sha_file(path)[7:],
        "Published workbook bytes differ from the structured response",
    )


def workbook_parts(path, publication, setup_id=None):
    require_publication(path, publication)
    with zipfile.ZipFile(path) as book:
        files = book.infolist()
        names = {item.filename for item in files}
        worksheet = "xl/worksheets/sheet1.xml"
        require(
            0 < len(files) <= 64
            and len(names) == len(files)
            and sum(item.file_size for item in files) <= 8 * WORKBOOK_LIMIT
            and {"[Content_Types].xml", "xl/workbook.xml", worksheet} <= names,
            "Invalid or oversized streamed workbook proof",
        )
        parts = {name: book.read(name) for name in names}
    if setup_id is None:
        sheet = ET.fromstring(parts[worksheet])
        require(
            len(sheet.findall(f"{SHEET}sheetData/{SHEET}row")) == 1203,
            "Streamed workbook row count differs from the committed fixture",
        )
    else:
        drawing = "xl/drawings/vmlDrawing0.vml"
        identifier = setup_id.encode("ascii")
        require(
            drawing in parts and parts[drawing].count(identifier) == 1,
            "Font workbook lacks the reported signature setup",
        )
        parts[drawing] = parts[drawing].replace(identifier, b"<generated-setup-id>")
    return parts


def normalize_publication(publication):
    publication["sha256"] = "<verified-workbook-sha256>"
    publication["byteSize"] = "<verified-workbook-size>"


def verify_recipe(folder, route, observation, published, refused, cwd):
    require(
        observation["recipeEntries"] == sorted([*RECIPE_FILES, "custom-xml-assets"]),
        "Recipe published an unexpected workspace inventory",
    )
    require(observation["occupiedEntries"] == ["caller.marker"], "Occupied recipe target gained or lost entries")
    require(
        refused["problems"][0]["message"] == f"Workspace already exists: {cwd}/{OCCUPIED_WORKSPACE}",
        "Recipe refusal did not identify the pre-existing workspace",
    )
    refused["problems"][0]["message"] = refused["problems"][0]["message"].replace(cwd, "<trial>", 1)
    names = set()
    for relative in RECIPE_FILES:
        name = f"{route}-recipe/{relative}"
        data = bounded_file(folder / name, WORKBOOK_LIMIT)
        expected = ROOT / "examples" / relative
        if relative == "custom-xml-request.json":
            require(
                canonical(read_json(data)) == canonical(read_json(expected)) == canonical(published),
                "Published recipe plan disagrees with the fixture or stdout",
            )
        else:
            require(sha_file(data) == sha_file(expected), f"Unexpected recipe publication bytes: {relative}")
        names.add(name)
    marker = f"{route}-occupied.marker"
    require(bounded_file(folder / marker, 1024).read_bytes() == OCCUPIED_MARKER, "Recipe changed the caller marker")
    return names | {marker}


def verify_extended(folder, route, observation, responses, cwd):
    names = verify_recipe(folder, route, observation, responses["native-recipe"], responses["recipe-occupied"], cwd)
    response_name = f"{route}-{OCCUPIED_RESPONSE}"
    marker = bounded_file(folder / response_name, 1024)
    require(marker.read_bytes() == OCCUPIED_RESPONSE_MARKER, "Response publication changed the caller file")
    require(responses["response-occupied"] == responses["static"], "Response fallback changed the doctor result")
    stderr = (folder / f"{route}-response-occupied.stderr").read_bytes().splitlines()
    json_objects = [json.loads(line) for line in stderr if line.startswith(b"{")]
    notices = [record for record in json_objects if isinstance(record, dict) and "reason" in record]
    require(
        notices
        == [{"reason": "RESPONSE_WRITE_FAILED", "wroteTo": "STDOUT", "responsePath": f"{cwd}/{OCCUPIED_RESPONSE}"}],
        "Response publication did not report the expected stdout fallback",
    )
    names.add(response_name)
    font = responses["font"]
    (drawing,) = font["inspections"][0]["drawingObjects"]
    setup_id = drawing["setup"]["setupId"]
    require(
        drawing["name"] == "BudgetSignature"
        and drawing["type"] == "SIGNATURE_LINE"
        and uuid.UUID(setup_id).version == 4,
        "Font fixture did not produce the expected signature line",
    )
    font_name = f"{route}-font.xlsx"
    publication = font["persistence"]["publication"]
    parts = workbook_parts(bounded_file(folder / font_name, WORKBOOK_LIMIT), publication, setup_id)
    preview = drawing["preview"]
    require(
        preview["format"] == "PNG"
        and any(
            name.startswith("xl/media/")
            and data.startswith(b"\x89PNG\r\n\x1a\n")
            and type(preview["byteSize"]) is int
            and len(data) == preview["byteSize"]
            and hashlib.sha256(data).hexdigest() == preview["sha256"]
            for name, data in parts.items()
        ),
        "Font workbook did not contain the reported PNG signature preview",
    )
    drawing["setup"]["setupId"] = "<generated-setup-id>"
    normalize_publication(publication)
    encrypted_name = f"{route}-signed-encrypted.xlsx"
    encrypted = bounded_file(folder / encrypted_name, WORKBOOK_LIMIT)
    publication = responses["encrypt"]["persistence"]["publication"]
    require_publication(encrypted, publication)
    with encrypted.open("rb") as raw:
        require(raw.read(8) == bytes.fromhex("d0cf11e0a1b11ae1"), "Expected an encrypted compound workbook")
    (opened,) = responses["decrypt"]["evidence"]["admission"]["materializedInputs"]
    require(
        opened["path"] == f"{cwd}/signed-encrypted.xlsx"
        and opened["sha256"] == sha_file(encrypted)[7:]
        and type(opened["byteSize"]) is int
        and opened["byteSize"] == encrypted.stat().st_size,
        "Security inspection read a different workbook",
    )
    (inspections,) = responses["decrypt"]["inspections"]
    security = inspections["security"]
    (signature,) = security["signatures"]
    require(
        inspections["type"] == "GET_PACKAGE_SECURITY"
        and security["encryption"]["type"] == "ENCRYPTED"
        and signature["state"] == "VALID",
        "Encrypted workbook signature failed revalidation",
    )
    normalize_publication(publication)
    opened["sha256"] = "<verified-workbook-sha256>"
    opened["byteSize"] = "<verified-workbook-size>"
    return names | {font_name, encrypted_name}, parts


def verify_workbooks(payload, proof):
    require(proof["target"].startswith("linux-"), "Workbook evidence producer is currently available for Linux")
    folder = payload / EVIDENCE_FOLDER
    report = read_json(bounded_file(payload / COMPARISON, OUTPUT_LIMIT), OUTPUT_LIMIT)
    exact(report, ("formatVersion", "binding", "installation", "observations"))
    require(
        type(report["formatVersion"]) is int
        and report["formatVersion"] == COMPARISON_VERSION
        and canonical(report["binding"]) == canonical(binding(proof)),
        "Workbook evidence belongs to another target or release input",
    )
    install = report["installation"]
    exact(install, ("root", "jarSha256"))
    root = PurePosixPath(install["root"])
    require(
        root.is_absolute() and ".." not in root.parts and install["jarSha256"] == proof["jarSha256"],
        "Workbook evidence did not run the retained JAR from a managed installation",
    )
    require(
        root.name == proof["identity"]["version"] + "-" + proof["archive"]["sha256"][7:],
        "Workbook evidence did not use the qualified archive generation",
    )
    archive, _ = asset_names(proof["identity"]["version"], proof["target"])
    java_sha = runtime_executable_sha(payload / archive, proof["identity"]["version"])
    runtime_version = vendor_sources.runtime_pins(PINS_FILE)["TEMURIN_VERSION"]
    runtime_home = str(root / "runtime")
    observations = report["observations"]
    exact(observations, ROUTES)
    names = {COMPARISON}
    normalized = {}
    parts = {}
    for route in ROUTES:
        observation = observations[route]
        exact(
            observation, ("cwd", "cases", "streamWorkbookSha256", "afterInvalidZip", "recipeEntries", "occupiedEntries")
        )
        cwd = trial_directory(route)
        require(observation["cwd"] == cwd, "Invalid workbook trial working directory")
        cases = observation["cases"]
        exact(cases, WORKLOADS)
        after = observation["afterInvalidZip"]
        exact(after, ("scratchEntries", "inputSha256"))
        broken_sha = hashlib.sha256(b"PK\x03\x04truncated-zip").hexdigest()
        require(
            after == {"scratchEntries": [], "inputSha256": "sha256:" + broken_sha},
            f"The malformed workbook or scratch directory changed in {route}",
        )
        responses = {}
        for case, record in cases.items():
            exact(record, ("exitCode", "stdoutSha256", "vmSha256", "stderrSha256", "runtime"))
            require(
                type(record["exitCode"]) is int and record["exitCode"] == expected_exit(case),
                f"Unexpected process exit for {route}/{case}",
            )
            stdout = f"{route}-{case}.json"
            stderr = f"{route}-{case}.stderr"
            vm = f"{route}-{case}.vm.log"
            response = read_json(
                bounded_file(folder / stdout, OUTPUT_LIMIT, digest(record["stdoutSha256"])), OUTPUT_LIMIT
            )
            verify_response(response, case, proof["identity"]["version"])
            expected_jar = str(root / "lib/gridgrind.jar") if route == "installed" else "/native/assets/reference.jar"
            pid = verify_vm(
                bounded_file(folder / vm, OUTPUT_LIMIT, digest(record["vmSha256"])),
                expected_jar,
                case,
                cwd,
                runtime_home,
            )
            verify_runtime(
                record["runtime"],
                bounded_file(folder / stderr, OUTPUT_LIMIT, digest(record["stderrSha256"])),
                pid,
                runtime_home,
                java_sha,
                proof["target"],
                runtime_version,
            )
            if case == "stream":
                workbook = f"{route}-stream.xlsx"
                individual = bounded_file(
                    folder / workbook, WORKBOOK_LIMIT, digest(observation["streamWorkbookSha256"])
                )
                publication = response["persistence"]["publication"]
                stream_parts = workbook_parts(individual, publication)
                # Compare the structured behavior and workbook parts separately.
                normalize_publication(publication)
                names.add(f"{EVIDENCE_FOLDER}/{workbook}")
            responses[case] = response
            names.update(f"{EVIDENCE_FOLDER}/{name}" for name in (stdout, stderr, vm))
        extended_names, font_parts = verify_extended(folder, route, observation, responses, cwd)
        names.update(f"{EVIDENCE_FOLDER}/{name}" for name in extended_names)
        normalized[route] = java27_qualification.portable_evidence(responses, cwd)
        parts[route] = (stream_parts, font_parts)
    require(
        canonical(normalized["direct"]) == canonical(normalized["installed"]) and parts["direct"] == parts["installed"],
        "Installed and direct workbook outcomes differ",
    )
    return names, list(WORKLOADS)
