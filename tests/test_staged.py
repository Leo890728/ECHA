import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from sqlmodel import SQLModel, Session, create_engine

import api
import pipeline
from models.substances import Substance


class StagedSubstanceTests(unittest.TestCase):
    def setUp(self) -> None:
        self._directory = tempfile.TemporaryDirectory()
        self.engine = create_engine(f"sqlite:///{Path(self._directory.name) / 'test.db'}")
        SQLModel.metadata.create_all(self.engine)
        with Session(self.engine) as session:
            for rml_id, cas, name in (
                ("100.000.001", "50-00-0", "Formaldehyde"),
                ("100.000.002", "71-43-2", "Benzene"),
                ("100.000.003", "64-17-5", "Ethanol"),
            ):
                session.add(Substance(rml_id=rml_id, cas_number=cas, name=name))
            session.commit()
        self._patch = patch.object(api, "engine", self.engine)
        self._patch.start()

    def tearDown(self) -> None:
        self._patch.stop()
        self.engine.dispose()
        self._directory.cleanup()

    def test_add_keeps_order_and_skips_duplicates_and_unknown(self) -> None:
        self.assertEqual(pipeline.add_staged(["100.000.003", "100.000.001"]), 2)
        self.assertEqual(pipeline.add_staged(["100.000.001", "100.999.999"]), 0)
        self.assertEqual(pipeline.staged_rml_ids(), ["100.000.003", "100.000.001"])

    def test_filter_and_remove(self) -> None:
        pipeline.add_staged(["100.000.001", "100.000.002", "100.000.003"])
        self.assertEqual(
            [row["name"] for row in pipeline.staged_substances("benz")], ["Benzene"]
        )
        self.assertEqual(len(pipeline.staged_substances("64-17")), 1)
        pipeline.remove_staged(["100.000.002"])
        self.assertEqual(pipeline.staged_rml_ids(), ["100.000.001", "100.000.003"])
        pipeline.clear_staged()
        self.assertEqual(pipeline.staged_rml_ids(), [])


if __name__ == "__main__":
    unittest.main()
