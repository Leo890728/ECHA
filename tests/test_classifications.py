import asyncio
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import httpx
from sqlmodel import SQLModel, Session, create_engine, select

import api
from models.classifications import Classification
from models.substances import Substance


class ClassificationOrderTests(unittest.TestCase):
    def _fetch(self, **kwargs) -> tuple[list[str], list[str]]:
        """Fetch against a throwaway database and return (returned ids, stored ids)."""

        items = [
            {
                "classificationId": classification_id,
                "rmlId": "100.000.001",
                "dataSource": "test",
                "displayOrder": display_order,
                "lastUpdateDate": "01-01-2026",
                "isProminentFlag": False,
                "clpAnnexIComplianceFlag": True,
                "substanceNotificationPercentage": 1.0,
            }
            for classification_id, display_order in (
                ("third", 3),
                ("first", 1),
                ("second", 2),
            )
        ]

        class FakeHttp:
            async def get(self, url: str) -> httpx.Response:
                request = httpx.Request("GET", url)
                return httpx.Response(200, json={"items": items}, request=request)

        with tempfile.TemporaryDirectory() as directory:
            database_path = Path(directory) / "test.db"
            engine = create_engine(f"sqlite:///{database_path}")
            SQLModel.metadata.create_all(engine)
            with Session(engine) as session:
                session.add(
                    Substance(
                        rml_id="100.000.001",
                        name="Test substance",
                    )
                )
                session.commit()

            with patch.object(api, "engine", engine):
                classification_ids = asyncio.run(
                    api.fetch_classifications(
                        FakeHttp(),  # type: ignore[arg-type]
                        "industry",
                        "100.000.001",
                        **kwargs,
                    )
                )

            with Session(engine) as session:
                stored = session.exec(
                    select(Classification).order_by(Classification.display_order)
                ).all()
                stored_ids = [classification.id for classification in stored]

            engine.dispose()

        return classification_ids, stored_ids

    def test_every_report_is_persisted_in_display_order(self) -> None:
        classification_ids, stored_ids = self._fetch()

        self.assertEqual(classification_ids, ["first", "second", "third"])
        self.assertEqual(stored_ids, ["first", "second", "third"])

    def test_max_reports_keeps_only_the_leading_reports(self) -> None:
        classification_ids, stored_ids = self._fetch(max_reports=2)

        self.assertEqual(classification_ids, ["first", "second"])
        self.assertEqual(stored_ids, ["first", "second"])


if __name__ == "__main__":
    unittest.main()
