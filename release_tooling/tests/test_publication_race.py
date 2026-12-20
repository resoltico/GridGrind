"""Exercise the two-writer race oracle with deterministic publication evidence."""

import hashlib
import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from release_tooling.publication_race import race, verify_trial

SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def workbook(*writers: int, shared: bool = False) -> bytes:
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w") as archive:
        archive.writestr("xl/workbook.xml", f'<workbook xmlns="{SHEET_NS}"/>')
        if shared:
            entries = "".join(f"<si><t>writer-{writer}</t></si>" for writer in writers)
            archive.writestr("xl/sharedStrings.xml", f'<sst xmlns="{SHEET_NS}">{entries}</sst>')
            cells = "".join(f'<c r="A{writer + 1}" t="s"><v>{index}</v></c>' for index, writer in enumerate(writers))
        else:
            cells = "".join(
                f'<c r="A{writer + 1}" t="inlineStr"><is><t>writer-{writer}</t></is></c>' for writer in writers
            )
        archive.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{SHEET_NS}"><sheetData><row>{cells}</row></sheetData></worksheet>',
        )
    return data.getvalue()


def published(output: bytes, source: bytes) -> dict:
    return {
        "status": "SUCCEEDED",
        "evidence": {
            "admission": {"materializedInputs": [{"role": "source", "sha256": hashlib.sha256(source).hexdigest()}]}
        },
        "persistence": {"publication": {"status": "PUBLISHED", "sha256": hashlib.sha256(output).hexdigest()}},
    }


class PublicationRaceTest(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.seed = workbook(0)
        self.first = workbook(0, 2, shared=True)
        self.both = workbook(0, 1, 2)

    def run_trials(self, *trials: tuple[dict, dict, bytes]):
        first = iter((response, final) for response, _, final in trials)
        second = iter(response for _, response, _ in trials)

        def invoke(_launcher, request, _grant, root):
            target = root / "source.xlsx"
            if request.name == "initial.json":
                target.write_bytes(self.seed)
                return published(self.seed, b"")
            if request.name == "writer-0.json":
                response, final = next(first)
                target.write_bytes(final)
                return response
            return next(second)

        with patch("release_tooling.publication_race.invoke", side_effect=invoke):
            race(self.root / "gridgrind", 1, self.root)

    def test_two_sequential_publishes_cannot_share_one_fixed_approval(self):
        with self.assertRaisesRegex(AssertionError, "same approved destination digest"):
            self.run_trials(self.sequential_pair())

    def test_the_digest_oracle_accepts_a_sequential_chain_with_preserved_cells(self):
        first, second, final = self.sequential_pair()
        self.assertEqual(2, verify_trial(0, [first, second], hashlib.sha256(self.seed).hexdigest(), final))

    def test_two_publishes_from_same_seed_are_rejected(self):
        with self.assertRaisesRegex(AssertionError, "source digest chain"):
            self.run_trials((published(self.both, self.seed), published(self.first, self.seed), self.both))

    def test_a_valid_digest_chain_cannot_hide_a_lost_cell_write(self):
        lost = workbook(0, 1)
        with self.assertRaisesRegex(AssertionError, "persisted writer cells"):
            self.run_trials((published(lost, self.first), published(self.first, self.seed), lost))

    def test_wrong_final_digest_is_rejected(self):
        with self.assertRaisesRegex(AssertionError, "final workbook digest differs"):
            self.run_trials((published(self.both, self.first), published(self.first, self.seed), self.first))

    def test_only_the_committed_writer_can_change_the_workbook(self):
        self.run_trials(self.mixed_pair())

    def sequential_pair(self):
        return published(self.both, self.first), published(self.first, self.seed), self.both

    def mixed_pair(self):
        refusal = {
            "status": "FAILED",
            "problem": {"code": "DESTINATION_PRECONDITION_FAILED"},
            "persistence": {"publication": {"status": "NOT_ATTEMPTED"}},
        }
        return refusal, published(self.first, self.seed), self.first
