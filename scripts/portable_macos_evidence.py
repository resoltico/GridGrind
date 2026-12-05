"""Validate the existing native macOS workbook and installer observations."""

import re

import qualify_macos_lifecycle as lifecycle
from release_candidate import read_json, require, sha_file


RECEIPT = 'portable-candidate.json'
COMPARISONS = ('full-jdk.json', 'installed.json', 'extracted.json')
FILES = {*COMPARISONS, 'identity.json', 'installer-controls.log', 'native-denial.stdout',
         'lifecycle/lifecycle.json'}
FOLDER = 'evidence/macos'


def verify_observations(proof, packaging):
    receipt = read_json(packaging, 16 * 1024)
    reference, installed, extracted = (read_json(proof / name) for name in COMPARISONS)
    require(isinstance(reference, dict) and len(reference) == 17
            and reference == installed == extracted, 'Portable comparison evidence differs')
    controls = (proof / 'installer-controls.log').read_text()
    count = re.search(r'Ran ([1-9][0-9]*) tests', controls)
    require(count and re.search(r'\nOK\s*\Z', controls) and 'test_journal_recovery_at_removal_boundaries' in controls,
            'Missing passing native installer controls')
    observed = read_json(proof / 'identity.json')
    require(observed['candidate'] == receipt and re.search(r'^ProductVersion:\s*15\.', observed['os'], re.M),
            'Portable evidence must qualify the exact assets on the macOS 15 baseline')
    require(b'requires native access' in (proof / 'native-denial.stdout').read_bytes(), 'Missing native denial witness')
    lifecycle_record = proof / 'lifecycle/lifecycle.json'
    require(lifecycle_record.is_file(), 'Missing exact installer lifecycle evidence')
    lifecycle.verify_evidence(read_json(lifecycle_record), receipt['package'], sha_file(packaging)[7:])
    return observed, sorted(reference), int(count[1])


def verify_role(payload, proof, reconstructed):
    packaging = payload / RECEIPT
    observed, controls, _ = verify_observations(payload / FOLDER, packaging)
    require(observed['host'] == proof['host'], 'macOS evidence was measured on a different host')
    require(reconstructed == observed['candidate'], 'macOS receipt differs from the independently verified package')
    return {RECEIPT, *(f'{FOLDER}/{name}' for name in FILES)}, controls
