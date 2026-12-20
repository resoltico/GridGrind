"""Tests for structured comparison witnesses and the incomplete-target refusal."""

import hashlib
import json
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from release_tooling import portable_workbook_evidence as evidence
from release_tooling import prepare_container_sources as vendor_sources
from release_tooling import release_targets as join
from release_tooling.portable_archive import PINS_FILE, make_archive
from release_tooling.portable_targets import asset_names
from release_tooling.release_candidate import sha_file, write_json


@unittest.skipIf(sys.platform == "win32", "workbook evidence fixtures require POSIX file modes")
class WorkbookEvidenceTest(unittest.TestCase):
    def setUp(self):
        self.payload = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.folder = self.payload / evidence.EVIDENCE_FOLDER
        self.folder.mkdir(parents=True)
        self.ident = {"version": "1.2.3", "runId": 11, "runAttempt": 2, "sourceCommit": "f" * 40}
        self.stage = {"id": 42, "digest": "sha256:" + "3" * 64}
        self.jar = "sha256:" + "8" * 64
        archive, installer = asset_names("1.2.3", "linux-arm64")
        assets = {}
        for role, name in [("archive", archive), ("installer", installer)]:
            artifact = self.payload / name
            if role == "archive":
                with tempfile.TemporaryDirectory() as work:
                    image = Path(work) / "gridgrind-1.2.3"
                    binary = image / "runtime/bin/java"
                    binary.parent.mkdir(parents=True)
                    for directory in (image, image / "runtime", binary.parent):
                        directory.chmod(0o755)
                    binary.write_bytes(b"packaged Java fixture")
                    binary.chmod(0o755)
                    java_sha = sha_file(binary)
                    make_archive(image, artifact)
            else:
                artifact.write_text("fixture " + role)
            assets[role] = {"path": name, "size": artifact.stat().st_size, "sha256": sha_file(artifact)}
        self.proof = {
            "formatVersion": 2,
            "identity": self.ident,
            "target": "linux-arm64",
            "stage": self.stage,
            "jarSha256": self.jar,
            "host": {
                "system": "Ubuntu",
                "release": "26.04",
                "build": "fixture",
                "native": True,
                "machine": "arm64",
                "process": "arm64",
                "filesystem": "ext4",
            },
            **assets,
        }
        root = "/managed/generation/1.2.3-" + assets["archive"]["sha256"][7:]
        self.report = {
            "formatVersion": 4,
            "binding": evidence.binding(self.proof),
            "installation": {"root": root, "jarSha256": self.jar},
            "observations": {},
        }
        home = root + "/runtime"
        runtime_version = vendor_sources.runtime_pins(PINS_FILE)["TEMURIN_VERSION"]
        for route in evidence.ROUTES:
            cwd = evidence.trial_directory(route)
            workbook = self.folder / (route + "-stream.xlsx")
            namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            with zipfile.ZipFile(workbook, "w") as stream:
                stream.writestr("[Content_Types].xml", "<Types/>")
                stream.writestr("xl/workbook.xml", "<workbook/>")
                stream.writestr(
                    "xl/worksheets/sheet1.xml",
                    f'<worksheet xmlns="{namespace}"><sheetData>' + "<row/>" * 1203 + "</sheetData></worksheet>",
                )
            for name in evidence.RECIPE_FILES:
                path = self.folder / f"{route}-recipe" / name
                path.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(evidence.ROOT / "examples" / name, path)
                if name == "custom-xml-request.json":
                    path.write_bytes(path.read_bytes().rstrip(b"\n"))
            (self.folder / f"{route}-occupied.marker").write_bytes(evidence.OCCUPIED_MARKER)
            (self.folder / f"{route}-occupied.json").write_bytes(b"caller-owned response")
            setup_id = "0b722948-2584-42ce-9782-a88d210c5f9a"
            preview = b"\x89PNG\r\n\x1a\npreview fixture"
            font_workbook = self.folder / f"{route}-font.xlsx"
            with zipfile.ZipFile(font_workbook, "w") as stream:
                stream.writestr("[Content_Types].xml", "<Types/>")
                stream.writestr("xl/workbook.xml", "<workbook/>")
                stream.writestr("xl/worksheets/sheet1.xml", "<worksheet/>")
                stream.writestr("xl/drawings/vmlDrawing0.vml", f"<shape>{setup_id}</shape>")
                stream.writestr("xl/media/image.png", preview)
            encrypted = self.folder / f"{route}-signed-encrypted.xlsx"
            encrypted.write_bytes(bytes.fromhex("d0cf11e0a1b11ae1") + b"encrypted workbook fixture")
            cases = {}
            for case, (arguments, backend) in evidence.WORKLOADS.items():
                response = {"protocolVersion": 2}
                if case == "startup":
                    response["version"] = "1.2.3"
                elif case in ("static", "bound", "response-occupied"):
                    response.update(valid=True, problems=[])
                elif case == "native-recipe":
                    response = json.loads((evidence.ROOT / "examples/custom-xml-request.json").read_text())
                elif case == "recipe-occupied":
                    response.update(
                        command="recipe materialize",
                        status="REJECTED",
                        problems=[{"message": f"Workspace already exists: {cwd}/{evidence.OCCUPIED_WORKSPACE}"}],
                    )
                elif case == "provider":
                    response.update(
                        invocations=8, isolatedRealms=8, retainedRealms=0, scratchEmpty=True, hostStatePreserved=True
                    )
                elif case == "invalid-zip":
                    response.update(status="FAILED", problem={"code": "WORKBOOK_NOT_OPENABLE"})
                else:
                    response.update(
                        status="SUCCEEDED", evidence={"admission": {"executionStrategy": {"backend": backend}}}
                    )
                    if case in ("full", "event"):
                        response["inspections"] = [
                            {"type": "GET_WORKBOOK_SUMMARY", "workbook": {"sheetNames": ["Template", "Summary"]}}
                        ]
                    if case == "stream":
                        response["persistence"] = {
                            "publication": {
                                "status": "PUBLISHED",
                                "byteSize": workbook.stat().st_size,
                                "sha256": sha_file(workbook)[7:],
                            }
                        }
                    if case == "font":
                        response["inspections"] = [
                            {
                                "drawingObjects": [
                                    {
                                        "name": "BudgetSignature",
                                        "type": "SIGNATURE_LINE",
                                        "setup": {"setupId": setup_id},
                                        "preview": {
                                            "format": "PNG",
                                            "byteSize": len(preview),
                                            "sha256": hashlib.sha256(preview).hexdigest(),
                                        },
                                    }
                                ]
                            }
                        ]
                        response["persistence"] = {
                            "publication": {
                                "status": "PUBLISHED",
                                "byteSize": font_workbook.stat().st_size,
                                "sha256": sha_file(font_workbook)[7:],
                            }
                        }
                    if case == "encrypt":
                        response["persistence"] = {
                            "publication": {
                                "status": "PUBLISHED",
                                "byteSize": encrypted.stat().st_size,
                                "sha256": sha_file(encrypted)[7:],
                            }
                        }
                    if case == "decrypt":
                        response["inspections"] = [
                            {
                                "type": "GET_PACKAGE_SECURITY",
                                "security": {"encryption": {"type": "ENCRYPTED"}, "signatures": [{"state": "VALID"}]},
                            }
                        ]
                        response["evidence"]["admission"]["materializedInputs"] = [
                            {
                                "path": f"{cwd}/signed-encrypted.xlsx",
                                "sha256": sha_file(encrypted)[7:],
                                "byteSize": encrypted.stat().st_size,
                            }
                        ]
                stdout = self.folder / f"{route}-{case}.json"
                write_json(stdout, response)
                stderr = self.folder / f"{route}-{case}.stderr"
                stderr.write_text(
                    f"    java.home = {home}\n    java.runtime.version = {runtime_version}\n"
                    "    java.vendor = Eclipse Adoptium\n    os.arch = aarch64\n"
                    "    user.language = lv\n    user.country = LV\n    user.timezone = Pacific/Auckland\n"
                )
                if case == "response-occupied":
                    with stderr.open("a") as output:
                        output.write('{"type":"NATIVE_DIAGNOSTIC","component":"LOGGING"}\n')
                        output.write(
                            json.dumps(
                                {
                                    "reason": "RESPONSE_WRITE_FAILED",
                                    "wroteTo": "STDOUT",
                                    "responsePath": f"{cwd}/occupied.json",
                                }
                            )
                            + "\n"
                        )
                vm = self.folder / f"{route}-{case}.vm.log"
                jar_path = root + "/lib/gridgrind.jar" if route == "installed" else "/native/assets/reference.jar"
                entry = [jar_path, *arguments] if case != "provider" else [evidence.PROVIDER_MAIN, cwd]
                classpath = jar_path if case != "provider" else jar_path + ":" + evidence.PROVIDER_CLASSES
                records = [
                    "VM Arguments:",
                    "jvm_args: " + " ".join(evidence.workbook_vm_options(cwd, case, runtime_trace=True)) + " ",
                    "java_command: " + " ".join(entry),
                    "java_class_path (initial): " + classpath,
                    "Launcher Type: SUN_STANDARD",
                ]
                vm.write_text(
                    "".join(f"[0.002s][info][arguments] {record}\n" for record in records)
                    + f"[0.003s][info][os       ] shared library load of {home}/lib/libjava.so was successful\n"
                    + "[0.004s][info][os       ] Initialized VM with process ID 123\n"
                )
                cases[case] = {
                    "exitCode": evidence.expected_exit(case),
                    "stdoutSha256": sha_file(stdout),
                    "vmSha256": sha_file(vm),
                    "stderrSha256": sha_file(stderr),
                    "runtime": {"pid": 123, "executable": home + "/bin/java", "sha256": java_sha},
                }
            self.report["observations"][route] = {
                "cwd": cwd,
                "cases": cases,
                "streamWorkbookSha256": sha_file(workbook),
                "recipeEntries": sorted([*evidence.RECIPE_FILES, "custom-xml-assets"]),
                "occupiedEntries": ["caller.marker"],
                "afterInvalidZip": {
                    "scratchEntries": [],
                    "inputSha256": "sha256:" + hashlib.sha256(b"PK\x03\x04truncated-zip").hexdigest(),
                },
            }
        write_json(self.payload / join.RECEIPT, self.proof)

    def verify(self):
        report = self.payload / evidence.COMPARISON
        report.unlink(missing_ok=True)
        write_json(report, self.report)
        return evidence.verify_workbooks(self.payload, self.proof)

    def test_comparisons_pass_without_qualifying_a_complete_target(self):
        self.assertEqual(len(self.verify()[1]), 14)
        with patch.object(join, "verify_pair"):
            args = (self.payload, "linux-arm64", self.ident, self.stage, self.payload / "jar", self.jar, self.payload)
            with self.assertRaisesRegex(ValueError, "Missing or oversized JSON input"):
                join.target_receipt(*args)

    def test_occupied_response_requires_preserved_bytes_and_reported_stdout_fallback(self):
        marker = self.folder / "installed-occupied.json"
        marker.write_bytes(b"changed file")
        with self.assertRaisesRegex(ValueError, "Response publication changed the caller file"):
            self.verify()
        marker.write_bytes(b"caller-owned response")
        stderr = self.folder / "installed-response-occupied.stderr"
        stderr.write_bytes(stderr.read_bytes().replace(b'"STDOUT"', b'"FILE"'))
        self.report["observations"]["installed"]["cases"]["response-occupied"]["stderrSha256"] = sha_file(stderr)
        with self.assertRaisesRegex(ValueError, "did not report the expected stdout fallback"):
            self.verify()

    def test_reauthored_response_cannot_contradict_execution(self):
        path = self.folder / "installed-full.json"
        path.unlink()
        write_json(path, {"protocolVersion": 2, "status": "FAILED", "problem": {"code": "WORKBOOK_NOT_OPENABLE"}})
        self.report["observations"]["installed"]["cases"]["full"]["stdoutSha256"] = sha_file(path)
        with self.assertRaisesRegex(ValueError, "did not succeed with FULL_XSSF"):
            self.verify()

    def test_reauthored_empty_or_wrong_target_evidence_is_refused(self):
        path = self.folder / "installed-full.json"
        path.write_bytes(b"")
        self.report["observations"]["installed"]["cases"]["full"]["stdoutSha256"] = sha_file(path)
        with self.assertRaisesRegex(ValueError, "empty or oversized workbook evidence"):
            self.verify()
        self.report["binding"]["target"] = "linux-x64"
        with self.assertRaisesRegex(ValueError, "another target or release input"):
            self.verify()

    def test_a_passing_response_cannot_mask_unexecuted_workload(self):
        self.report["observations"]["installed"]["cases"]["stream"]["exitCode"] = 127
        with self.assertRaisesRegex(ValueError, "Unexpected process exit"):
            self.verify()

    def test_static_doctor_trace_cannot_substitute_for_bound_doctor(self):
        vm = self.folder / "installed-bound.vm.log"
        vm.write_bytes(
            vm.read_bytes().replace(
                b"doctor --request full.json --grant full-grant.json", b"doctor --request static.json"
            )
        )
        self.report["observations"]["installed"]["cases"]["bound"]["vmSha256"] = sha_file(vm)
        with self.assertRaisesRegex(ValueError, "expected JAR and arguments for bound"):
            self.verify()

    def test_strict_runner_rejects_rehashed_conflicting_or_ambiguous_jvm_options(self):
        vm = self.folder / "installed-startup.vm.log"
        original = vm.read_bytes()
        needle = b"--illegal-native-access=deny --illegal-final-field-mutation=deny"
        overrides = b" --illegal-native-access=allow --illegal-final-field-mutation=allow"
        cases = {
            "late overrides": needle + overrides,
            "early overrides": overrides.lstrip() + b" " + needle,
            "duplicate deny": needle + b" --illegal-native-access=deny",
            "module exemptions": needle
            + b" --enable-native-access=ALL-UNNAMED --enable-final-field-mutation=ALL-UNNAMED",
            "quoted tokens": b'"' + needle + b'"',
            "extra space": needle.replace(b" ", b"  "),
            "tab": needle.replace(b" ", b"\t"),
            "carriage return": needle + b"\r",
            "nonbreaking space": needle.replace(b" ", b"\xc2\xa0"),
            "NUL": needle + b"\0",
        }
        self.assertIn(needle, original)
        for label, replacement in cases.items():
            with self.subTest(case=label):
                vm.write_bytes(original.replace(needle, replacement))
                self.report["observations"]["installed"]["cases"]["startup"]["vmSha256"] = sha_file(vm)
                with self.assertRaisesRegex(ValueError, "Malformed JVM|strict workbook runner"):
                    self.verify()

    def test_external_java_library_with_correct_invocation_and_rehashed_trace_is_refused(self):
        vm = self.folder / "installed-startup.vm.log"
        private_library = self.report["installation"]["root"] + "/runtime/lib/libjava.so"
        vm.write_text(vm.read_text().replace(private_library, "/opt/jdk/lib/libjava.so"))
        self.report["observations"]["installed"]["cases"]["startup"]["vmSha256"] = sha_file(vm)
        with self.assertRaisesRegex(ValueError, "did not load the packaged Java runtime"):
            self.verify()

    def test_running_executable_must_match_process_path_and_packaged_bytes(self):
        case = self.report["observations"]["direct"]["cases"]["full"]
        original = case["runtime"]
        for field, value in [("pid", 456), ("executable", "/opt/jdk/bin/java"), ("sha256", "sha256:" + "0" * 64)]:
            with self.subTest(field=field):
                case["runtime"] = {**original, field: value}
                with self.assertRaisesRegex(ValueError, "Running Java executable differs"):
                    self.verify()

    def test_runtime_properties_must_name_private_java_home(self):
        stderr = self.folder / "installed-startup.stderr"
        stderr.write_text(stderr.read_text().replace(self.report["installation"]["root"] + "/runtime", "/opt/jdk"))
        self.report["observations"]["installed"]["cases"]["startup"]["stderrSha256"] = sha_file(stderr)
        with self.assertRaisesRegex(ValueError, "Unexpected JVM property: java.home"):
            self.verify()

    def test_missing_extended_case_refuses(self):
        del self.report["observations"]["installed"]["cases"]["provider"]
        with self.assertRaisesRegex(ValueError, "Unexpected or missing contract fields"):
            self.verify()

    def test_occupied_recipe_marker_is_independently_checked(self):
        (self.folder / "installed-occupied.marker").write_bytes(b"tampered")
        with self.assertRaisesRegex(ValueError, "Recipe changed the caller marker"):
            self.verify()

    def test_recipe_does_not_accept_substituted_published_bytes(self):
        file = self.folder / "direct-recipe/custom-xml-assets/custom-xml-update.xml"
        file.write_text("<tampered/>")
        with self.assertRaisesRegex(ValueError, "Unexpected recipe publication bytes"):
            self.verify()

    def test_recipe_plan_must_agree_with_the_committed_fixture(self):
        path = self.folder / "direct-recipe/custom-xml-request.json"
        plan = json.loads(path.read_text())
        plan["steps"].pop()
        path.write_text(json.dumps(plan))
        stdout = self.folder / "direct-native-recipe.json"
        stdout.write_text(json.dumps(plan))
        self.report["observations"]["direct"]["cases"]["native-recipe"]["stdoutSha256"] = sha_file(stdout)
        with self.assertRaisesRegex(ValueError, "Published recipe plan disagrees"):
            self.verify()

    def test_on_disk_recipe_preserves_integer_type_with_genuine_stdout(self):
        path = self.folder / "installed-recipe/custom-xml-request.json"
        plan = json.loads(path.read_text())
        plan["protocolVersion"] = 2.0
        path.write_text(json.dumps(plan))
        with self.assertRaisesRegex(ValueError, "Published recipe plan disagrees"):
            self.verify()

    def test_recipe_does_not_accept_duplicate_members(self):
        path = self.folder / "installed-recipe/custom-xml-request.json"
        path.write_text('{"protocolVersion":2,' + path.read_text()[1:])
        with self.assertRaisesRegex(ValueError, "Duplicate JSON member"):
            self.verify()

    def test_provider_booleans_cannot_be_substituted_by_rehashed_numbers(self):
        path = self.folder / "installed-provider.json"
        response = json.loads(path.read_text())
        response.update(scratchEmpty=1, hostStatePreserved=1)
        path.write_text(json.dumps(response))
        self.report["observations"]["installed"]["cases"]["provider"]["stdoutSha256"] = sha_file(path)
        with self.assertRaisesRegex(ValueError, "Provider isolation, lifetime or host preservation"):
            self.verify()

    def test_security_response_must_revalidate_the_produced_workbook(self):
        path = self.folder / "installed-decrypt.json"
        response = json.loads(path.read_text())
        response["inspections"][0]["security"]["signatures"][0]["state"] = "INVALID"
        path.write_text(json.dumps(response))
        self.report["observations"]["installed"]["cases"]["decrypt"]["stdoutSha256"] = sha_file(path)
        with self.assertRaisesRegex(ValueError, "Encrypted workbook signature failed revalidation"):
            self.verify()

    def test_successful_provider_process_cannot_hide_a_retained_realm(self):
        path = self.folder / "installed-provider.json"
        response = json.loads(path.read_text())
        response["retainedRealms"] = 1
        path.write_text(json.dumps(response))
        self.report["observations"]["installed"]["cases"]["provider"]["stdoutSha256"] = sha_file(path)
        with self.assertRaisesRegex(ValueError, "Provider isolation, lifetime or host preservation"):
            self.verify()
