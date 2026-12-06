"""Tests for the coordinated Temurin pin patch."""

import tempfile
import unittest
from pathlib import Path

from release_tooling.refresh_temurin_pins import patch as PATCH


class RefreshTemurinPinsTest(unittest.TestCase):
    def setUp(self):
        directory = self.enterContext(tempfile.TemporaryDirectory())
        self.root = Path(directory)
        self.old = "eclipse-temurin:old@sha256:old"
        self.new = "eclipse-temurin:new@sha256:new"
        self.dockerfile = self.root / "Dockerfile"
        self.dockerfile.write_text(
            f"FROM {self.old} AS java-base\n"
            'LABEL org.opencontainers.image.base.name="docker.io/library/eclipse-temurin:old"\n'
        )
        (self.root / "release").mkdir()
        (self.root / "release/container-runtime.properties").write_text(
            f"JAVA_BASE_IMAGE={self.old}\nTEMURIN_VERSION=old\nUBUNTU_SNAPSHOT=keep\n"
        )

    def test_patch_updates_both_docker_consumers_and_preserves_independent_pins(self):
        diff = "".join(PATCH(self.root, {"JAVA_BASE_IMAGE": self.new, "TEMURIN_VERSION": "new"}))
        self.assertIn(f"+FROM {self.new} AS java-base", diff)
        self.assertIn('+LABEL org.opencontainers.image.base.name="docker.io/library/eclipse-temurin:new"', diff)
        self.assertIn(f"+JAVA_BASE_IMAGE={self.new}", diff)
        self.assertIn("+TEMURIN_VERSION=new", diff)
        self.assertIn(" UBUNTU_SNAPSHOT=keep", diff)

    def test_current_pins_emit_no_patch(self):
        self.assertEqual([], list(PATCH(self.root, {"JAVA_BASE_IMAGE": self.old})))

    def test_mismatched_label_refuses_before_emitting_any_lines(self):
        self.dockerfile.write_text(self.dockerfile.read_text().replace('temurin:old"', 'temurin:drift"'))
        with self.assertRaisesRegex(ValueError, "Dockerfile base or label"):
            next(PATCH(self.root, {"JAVA_BASE_IMAGE": self.new}))
