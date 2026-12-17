import asyncio
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import httpx
from sqlmodel import SQLModel, Session, create_engine, select

import api
from models.substances import Substance


def _item(rml_id: str, cas: str, name: str) -> dict:
    return {
        "highLightResults": {},
        "substanceIndex": {
            "rmlId": rml_id,
            "rmlName": name,
            "rmlEc": "-",
            "rmlCas": cas,
            "casNumber": [cas],
            "listParticipation": [],
        },
    }


class SearchSubstanceTests(unittest.TestCase):
    """ECHA 的搜尋是模糊比對，只有完全符合的物質才寫進本機清單。"""

    ITEMS = [
        _item("100.000.117", "51-83-2", "Carbachol"),
        _item("100.152.964", "651-83-2", "Other substance"),
        _item("100.181.157", "5451-83-2", "Another substance"),
    ]

    def _search(self, identifier: str) -> tuple[list[str], list[Substance]]:
        items = self.ITEMS
        requested: list[str] = []

        class FakeHttp:
            async def get(self, url: str) -> httpx.Response:
                requested.append(url)
                request = httpx.Request("GET", url)
                return httpx.Response(200, json={"items": items}, request=request)

        with tempfile.TemporaryDirectory() as directory:
            engine = create_engine(f"sqlite:///{Path(directory) / 'test.db'}")
            SQLModel.metadata.create_all(engine)
            with patch.object(api, "engine", engine):
                rml_ids = asyncio.run(
                    api.search_substance(FakeHttp(), identifier)  # type: ignore[arg-type]
                )
            with Session(engine) as session:
                stored = session.exec(select(Substance)).all()
                for substance in stored:
                    session.expunge(substance)
            engine.dispose()

        self.assertIn(f"searchText={identifier}", requested[0])
        return rml_ids, stored

    def test_cas_number_keeps_only_the_exact_match(self) -> None:
        rml_ids, stored = self._search("51-83-2")

        self.assertEqual(rml_ids, ["100.000.117"])
        self.assertEqual(len(stored), 1)
        self.assertEqual(stored[0].name, "Carbachol")
        self.assertEqual(stored[0].cas_number, "51-83-2")
        self.assertIsNone(stored[0].ec_number)

    def test_rml_id_matches_directly(self) -> None:
        rml_ids, _ = self._search("100.152.964")

        self.assertEqual(rml_ids, ["100.152.964"])


if __name__ == "__main__":
    unittest.main()
