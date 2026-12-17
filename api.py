import asyncio
import base64
import urllib.parse
import binascii
import io
import os
import random
import re
import shutil
import sys
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from types import TracebackType

import httpx
import pandas as pd
import tqdm

import progress as progress_module

from sqlmodel import Session, select, create_engine

from models.classification_ghs_pictogram import ClassificationGHSPictogramLink
from models.classification_hazard_statement import (
    ClassificationHazardStatementLink,
)
from models.classifications import Classification
from models.ghs_pictogram import GHSPictogram
from models.hazard_statements import HazardStatement
from models.substance_identities import SubstanceIdentity
from models.substances import Substance


ECHA_BASE_URL = "https://chem.echa.europa.eu/"
ECHA_BASE_API_URL = "https://chem.echa.europa.eu/api-cnl-inventory/"
SUBSTANCE_SEARCH_URL = "https://chem.echa.europa.eu/api-substance/v1/substance"
SUBSTANCE_DETAIL_URL = "https://chem.echa.europa.eu/api-substance/v1/substance/"
SUBSTANCE_FILE_URL = "https://chem.echa.europa.eu/api-substance/v1/substance/generated-export?listParticipation=REACH%20REGISTERED"


def _database_path() -> Path:
    """Return a persistent database path for source and packaged execution."""

    if not getattr(sys, "frozen", False):
        return Path("database.db")

    data_root = Path(
        os.environ.get(
            "LOCALAPPDATA",
            Path.home() / "AppData" / "Local",
        )
    )
    database_path = data_root / "ECHA" / "database.db"
    if not database_path.exists():
        bundle_root = Path(
            getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent)
        )
        bundled_database = bundle_root / "database.db"
        database_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(bundled_database, database_path)
    return database_path


engine = create_engine(f"sqlite:///{_database_path().as_posix()}")


class ECHAHttpClient:
    """Shared asynchronous HTTP client with bounded concurrency and retries."""

    RETRYABLE_STATUS_CODES = {429, 500, 502, 503, 504}

    def __init__(
        self,
        *,
        max_concurrency: int = 3,
        max_retries: int = 4,
        show_progress: bool = True,
        transport: httpx.AsyncBaseTransport | None = None,
    ) -> None:
        if not 1 <= max_concurrency <= 3:
            raise ValueError("max_concurrency must be between 1 and 3")
        self.max_concurrency = max_concurrency
        self.max_retries = max_retries
        self._semaphore = asyncio.Semaphore(max_concurrency)
        self._transport = transport
        self._client: httpx.AsyncClient | None = None
        self._active_requests = 0
        self._progress = tqdm.tqdm(
            desc="ECHA HTTP",
            unit=" req",
            dynamic_ncols=True,
            position=0,
            disable=not show_progress,
        )

    async def __aenter__(self) -> "ECHAHttpClient":
        self._client = httpx.AsyncClient(
            follow_redirects=True,
            headers={
                "Accept": "application/json, image/*, */*",
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36",
            },
            limits=httpx.Limits(
                max_connections=self.max_concurrency,
                max_keepalive_connections=self.max_concurrency,
            ),
            timeout=httpx.Timeout(30.0, connect=10.0),
            transport=self._transport,
        )
        return self

    async def __aexit__(
        self,
        exc_type: type[BaseException] | None,
        exc_value: BaseException | None,
        traceback: TracebackType | None,
    ) -> None:
        self._progress.close()
        if self._client is not None:
            await self._client.aclose()

    @staticmethod
    def _retry_delay(response: httpx.Response | None, attempt: int) -> float:
        if response is not None:
            retry_after = response.headers.get("Retry-After")
            if retry_after:
                try:
                    return max(0.0, float(retry_after))
                except ValueError:
                    try:
                        retry_at = parsedate_to_datetime(retry_after)
                        if retry_at.tzinfo is None:
                            retry_at = retry_at.replace(tzinfo=timezone.utc)
                        return max(
                            0.0,
                            (retry_at - datetime.now(timezone.utc)).total_seconds(),
                        )
                    except (TypeError, ValueError):
                        pass
        return min(30.0, 2**attempt) + random.uniform(0.0, 0.5)

    async def get(self, url: str) -> httpx.Response:
        if self._client is None:
            raise RuntimeError("ECHAHttpClient must be used as an async context manager")

        for attempt in range(self.max_retries + 1):
            response: httpx.Response | None = None
            request_error: httpx.RequestError | None = None
            async with self._semaphore:
                self._active_requests += 1
                self._progress.set_postfix(
                    active=self._active_requests,
                    limit=self.max_concurrency,
                    refresh=False,
                )
                try:
                    response = await self._client.get(url)
                except httpx.RequestError as error:
                    request_error = error
                finally:
                    self._active_requests -= 1
                    self._progress.update(1)
                    self._progress.set_postfix(
                        active=self._active_requests,
                        limit=self.max_concurrency,
                        status=(
                            response.status_code
                            if response is not None
                            else "error"
                        ),
                        refresh=False,
                    )

            should_retry = request_error is not None or (
                response is not None
                and response.status_code in self.RETRYABLE_STATUS_CODES
            )
            if not should_retry:
                assert response is not None
                return response

            if attempt >= self.max_retries:
                if request_error is not None:
                    raise request_error
                assert response is not None
                response.raise_for_status()

            delay = self._retry_delay(response, attempt)
            status = response.status_code if response is not None else "network"
            tqdm.tqdm.write(
                f"ECHA request {status}; {delay:.1f}s 後重試 "
                f"({attempt + 1}/{self.max_retries}): {url}"
            )
            await asyncio.sleep(delay)

        raise RuntimeError("unreachable")


# 物質清單
async def fetch_substances(http: ECHAHttpClient, progress=None) -> None:
    """下載 ECHA 的物質清單 Excel 並寫入 Substances。

    progress 是 progress.ProgressReporter；依序回報 download → parse → rows 三段，
    沒給就用 tqdm（CLI 只顯示 rows 那一條）。
    """

    reporter = progress or progress_module.TqdmReporter()
    reporter.open("download", description="下載 ECHA 物質清單", total=0)
    response = await http.get(SUBSTANCE_FILE_URL)
    reporter.close("download")
    if response.status_code == 200:
        reporter.open("parse", description="讀取 Excel", total=0)
        df = pd.read_excel(io.BytesIO(response.content))
        reporter.close("parse")
        with Session(engine) as session:
            substances_by_rml_id = {
                substance.rml_id: substance
                for substance in session.exec(select(Substance)).all()
            }
            reporter.open("rows", description="匯入化學物質編號", total=len(df))
            for _, row in df.iterrows():
                substance_url = row["Link to substance's overview page"]
                echa_number = substance_url.removeprefix(ECHA_BASE_URL).removesuffix("/overview")
                reporter.update("rows", advance=1, detail=echa_number)
                if not re.match(r"^\d{3}\.\d{3}\.\d{3}$", echa_number):
                    reporter.message(f"跳過無效 ECHA 編號: {substance_url}")
                    continue  # 跳過不符合 ECHA 編號格式的資料
                ec_number = (
                    None
                    if pd.isna(row["EC Number"]) or row["EC Number"] == "-"
                    else str(row["EC Number"])
                )
                cas_number = (
                    None
                    if pd.isna(row["CAS Number"]) or row["CAS Number"] == "-"
                    else str(row["CAS Number"])
                )
                substance = substances_by_rml_id.get(echa_number)
                if substance is None:
                    substance = Substance(
                        rml_id=echa_number,
                        name=str(row["Name"]),
                    )
                    substances_by_rml_id[echa_number] = substance

                substance.ec_number = ec_number
                substance.cas_number = cas_number
                substance.name = str(row["Name"])
                session.add(substance)
            reporter.close("rows")
            reporter.open("commit", description="寫入資料庫", total=0)
            session.commit()
            reporter.close("commit")
    else:
        response.raise_for_status()

def _decode_image(encoded: str | None) -> bytes | None:
    if not encoded:
        return None
    try:
        return base64.b64decode(encoded, validate=True)
    except (binascii.Error, ValueError):
        return None


def _matches_identifier(item: dict, identifier: str) -> bool:
    if item.get("rmlId") == identifier:
        return True
    cas_numbers = [item.get("rmlCas"), *(item.get("casNumber") or [])]
    return identifier in cas_numbers


# ECHA CHEM 的物質搜尋（與網站搜尋框同一支 API，涵蓋未 REACH 註冊的物質）
async def query_substances(
    http: ECHAHttpClient,
    search_text: str,
    *,
    page_index: int = 1,
    page_size: int = 50,
) -> tuple[int, list[dict]]:
    """回傳 (總筆數, 這一頁的 substanceIndex 列表)；不寫資料庫。page_index 從 1 起算。"""

    query = urllib.parse.urlencode(
        {"pageIndex": page_index, "pageSize": page_size, "searchText": search_text}
    )
    http_response = await http.get(f"{SUBSTANCE_SEARCH_URL}?{query}")
    http_response.raise_for_status()
    data = http_response.json()
    items = [
        entry.get("substanceIndex") or {}
        for entry in data.get("items", [])
    ]
    total = (data.get("state") or {}).get("totalItems")
    return (total if isinstance(total, int) else len(items)), items


def save_search_items(items: list[dict]) -> list[str]:
    """把搜尋結果寫進 Substances（已存在就更新），回傳依原順序的 RML ID。"""

    rml_ids: list[str] = []
    with Session(engine) as session:
        for item in items:
            rml_id = item.get("rmlId")
            if not rml_id or not re.match(r"^\d{3}\.\d{3}\.\d{3}$", rml_id):
                continue
            if rml_id in rml_ids:
                continue
            substance = session.get(Substance, rml_id) or Substance(
                rml_id=rml_id,
                name=item.get("rmlName") or rml_id,
            )
            substance.name = item.get("rmlName") or substance.name
            cas = item.get("rmlCas")
            ec = item.get("rmlEc")
            substance.cas_number = None if cas in (None, "", "-") else cas
            substance.ec_number = None if ec in (None, "", "-") else ec
            session.add(substance)
            rml_ids.append(rml_id)
        session.commit()
    return rml_ids


def _matches_identifier(item: dict, identifier: str) -> bool:
    if item.get("rmlId") == identifier:
        return True
    cas_numbers = [item.get("rmlCas"), *(item.get("casNumber") or [])]
    return identifier in cas_numbers


async def search_substance(
    http: ECHAHttpClient,
    identifier: str,
    *,
    page_size: int = 50,
) -> list[str]:
    """以 CAS No. 或 RML ID 找物質，只把完全相符的寫進 Substances。

    fetch_substances 下載的整份清單只有 REACH 註冊物質；只出現在
    C&L Inventory 的物質（例如 Carbachol 100.000.117）要靠這個逐筆補。
    ECHA 的搜尋是模糊比對（搜 51-83-2 也會回 651-83-2），所以只留完全相符的。
    """

    _total, items = await query_substances(http, identifier, page_size=page_size)
    return save_search_items(
        [item for item in items if _matches_identifier(item, identifier)]
    )


# 物質識別資訊與結構圖（ECHA CHEM 物質頁的 Identity 區塊）
async def fetch_substance_identity(
    http: ECHAHttpClient,
    rml_id: str,
) -> SubstanceIdentity:
    http_response = await http.get(f"{SUBSTANCE_DETAIL_URL}{rml_id}")
    http_response.raise_for_status()
    data = http_response.json()

    with Session(engine) as session:
        identity = session.get(SubstanceIdentity, rml_id) or SubstanceIdentity(
            rml_id=rml_id,
            fetched_at=datetime.now(timezone.utc),
        )
        identity.description = data.get("rmlDescription")
        identity.molecular_formula = data.get("rmlMolFormula")
        identity.iupac_name = data.get("rmlIupac")
        identity.inchi = data.get("rmlInchi")
        identity.smiles = data.get("rmlSmiles")
        identity.structure_image = _decode_image(data.get("img64"))
        identity.fetched_at = datetime.now(timezone.utc)
        session.add(identity)
        session.commit()
        session.refresh(identity)
        session.expunge(identity)
        return identity


# 物質分類資訊報告
async def fetch_classifications(
    http: ECHAHttpClient,
    category_source: str,
    rml_id: str,
    *,
    max_reports: int | None = None,
) -> list[str]:
    """max_reports 只保留 displayOrder 最前面的幾份報告，None 表示全部。"""

    url = f"{ECHA_BASE_API_URL}{category_source}/{rml_id}/classifications"
    http_response = await http.get(url)
    with Session(engine) as session:
        if http_response.status_code == 200:

            last = session.exec(select(Classification).where(Classification.rml_id == rml_id, Classification.category_source == category_source)).all()
            delete_progress = tqdm.tqdm(
                last,
                desc=f"清除舊分類資訊 {category_source}/{rml_id}",
                unit="項",
                dynamic_ncols=True,
                position=2,
                leave=False,
            )
            for item in delete_progress:
                delete_progress.set_postfix(id=item.id, refresh=False)
                session.delete(item)

            classifications_data = http_response.json()
            classification_items = sorted(
                classifications_data.get("items", []),
                key=lambda item: (
                    item.get("displayOrder") is None,
                    item.get("displayOrder") or 0,
                ),
            )[:max_reports]
            classification_ids = []
            progress = tqdm.tqdm(
                classification_items,
                desc=f"儲存分類資訊 {category_source}/{rml_id}",
                unit="項",
                dynamic_ncols=True,
                position=2,
                leave=False,
            )
            for item in progress:
                classification_ids.append(item["classificationId"])
                progress.set_postfix(
                    id=item["classificationId"],
                    source=item.get("dataSource") or "-",
                    refresh=False,
                )
                # harmonized（CLP Annex VI 調和分類）沒有 lastUpdateDate、通報占比與
                # Annex I 旗標，改用生效日；後兩者欄位是 NOT NULL，填 0 / False，
                # 顯示端看 category_source 決定不顯示占比。
                update_date = item.get("lastUpdateDate") or item.get("effectiveDate")
                classification = Classification(
                    id=item["classificationId"],
                    rml_id=item["rmlId"],
                    category_source=category_source,
                    data_source=item.get("dataSource"),
                    display_order=item.get("displayOrder"),
                    last_update_date=pd.to_datetime(
                        update_date,
                        format="%d-%m-%Y",
                    ).date()
                    if update_date
                    else None,
                    is_prominent_flag=bool(item.get("isProminentFlag")),
                    clp_annex_i_compliance_flag=bool(
                        item.get("clpAnnexIComplianceFlag")
                    ),
                    substance_notification_percentage=(
                        item.get("substanceNotificationPercentage") or 0.0
                    ),
                )
                session.add(classification)
            session.commit()
            return classification_ids
        else:
            http_response.raise_for_status()

# 物質分類危害陳述標籤
async def fetch_substance_classification_hazard_statement_label(
    http: ECHAHttpClient,
    category_source: str,
    classification_id: str,
) -> dict:
    hazard_statement_url = f"{ECHA_BASE_API_URL}{category_source}/labelling/{classification_id}"
    http_response = await http.get(hazard_statement_url)
    if http_response.status_code != 200:
        http_response.raise_for_status()

    derived_label_data = http_response.json()
    with Session(engine) as session:
        hazard_statement_items = derived_label_data.get("items", [])
        for item in hazard_statement_items:
            hazard_statement_data = item["hazardStatement"]
            hazard_statement_code = hazard_statement_data["hazardStatementCode"]
            signal_word = item.get("signalWord") or {}

            hazard_statement = session.get(
                HazardStatement,
                hazard_statement_code,
            )
            if hazard_statement is None:
                hazard_statement = HazardStatement(
                    code=hazard_statement_code,
                    description=hazard_statement_data["hazardStatementText"],
                )
            else:
                hazard_statement.description = hazard_statement_data[
                    "hazardStatementText"
                ]

            link_id = str(item["labellingHazardStatementId"])
            link = session.get(ClassificationHazardStatementLink, link_id)
            if link is None:
                link = ClassificationHazardStatementLink(
                    id=link_id,
                    classification_id=item.get(
                        "classificationId",
                        classification_id,
                    ),
                    hazard_statement_code=hazard_statement_code,
                    display_order=item["displayOrder"],
                )

            link.classification_id = item.get(
                "classificationId",
                classification_id,
            )
            link.hazard_statement_code = hazard_statement_code
            link.display_order = item["displayOrder"]
            link.signal_word_code = signal_word.get("signalWordCode")
            link.signal_word_text = signal_word.get("signalWordText")
            link.hazard_statement = hazard_statement
            session.add(link)

        session.commit()

    return derived_label_data


async def fetch_ghs_pictogram_image(
    http: ECHAHttpClient,
    code: str,
) -> bytes:
    pictogram_image_url = f"{ECHA_BASE_API_URL}pictograms/get/{code}"
    http_response = await http.get(pictogram_image_url)
    http_response.raise_for_status()

    content_type = http_response.headers.get("content-type", "")
    if not content_type.lower().startswith("image/"):
        raise ValueError(
            f"Unexpected pictogram content type for {code}: {content_type}"
        )

    return http_response.content


def _unique_missing_pictogram_codes(
    session: Session,
    pictogram_items: list[dict],
) -> list[str]:
    missing_codes: list[str] = []
    for item in pictogram_items:
        code = item["code"]
        pictogram = session.get(GHSPictogram, code)
        if pictogram is None or pictogram.pictogram is None:
            missing_codes.append(code)
    return list(dict.fromkeys(missing_codes))


# 物質分類 GHS 圖示
async def fetch_substance_classification_ghs_pictograms(
    http: ECHAHttpClient,
    category_source: str,
    classification_id: str,
) -> dict:
    pictogram_url = (
        f"{ECHA_BASE_API_URL}{category_source}/pictograms/{classification_id}"
    )
    http_response = await http.get(pictogram_url)
    if http_response.status_code != 200:
        http_response.raise_for_status()

    pictogram_data = http_response.json()
    pictogram_items = pictogram_data.get("items", [])
    with Session(engine) as session:
        missing_image_codes = _unique_missing_pictogram_codes(
            session,
            pictogram_items,
        )

    downloaded_images = dict(
        zip(
            missing_image_codes,
            await asyncio.gather(
                *(fetch_ghs_pictogram_image(http, code) for code in missing_image_codes)
            ),
            strict=True,
        )
    )
    with Session(engine) as session:
        for item in pictogram_items:
            pictogram = session.get(GHSPictogram, item["code"])
            if pictogram is None:
                pictogram = GHSPictogram(
                    code=item["code"],
                    description=item["text"],
                )
            else:
                pictogram.description = item["text"]

            if pictogram.pictogram is None:
                pictogram.pictogram = downloaded_images[item["code"]]

            link_key = (
                item.get("classificationId", classification_id),
                item["code"],
            )
            link = session.get(ClassificationGHSPictogramLink, link_key)
            if link is None:
                link = ClassificationGHSPictogramLink(
                    classification_id=link_key[0],
                    ghs_pictogram_code=link_key[1],
                    display_order=item["displayOrder"],
                )

            link.display_order = item["displayOrder"]
            link.ghs_pictogram = pictogram
            session.add(link)

        session.commit()

    return pictogram_data
