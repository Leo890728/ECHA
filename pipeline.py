"""ECHA C&L 同步流程與結果輸出。

CLI 在 echa.py，HTTP 與 ECHA API 呼叫在 api.py。
"""

from __future__ import annotations

import asyncio
import datetime
import inspect
import re
from collections.abc import Awaitable, Callable, Iterable, Sequence
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from sqlmodel import SQLModel, Session, delete, func, or_, select

import api
import progress as progress_module
from models.classification_detail_pending import ClassificationDetailPending
from models.classification_ghs_pictogram import ClassificationGHSPictogramLink
from models.classification_hazard_statement import ClassificationHazardStatementLink
from models.classifications import Classification
from models.staged_substances import StagedSubstance
from models.substance_identities import SubstanceIdentity
from models.substances import Substance


CAS_NUMBER_PATTERN = re.compile(r"^\d{2,7}-\d{2}-\d$")
RML_ID_PATTERN = re.compile(r"^\d{3}\.\d{3}\.\d{3}$")
DEFAULT_CATEGORY_SOURCES = ("industry",)
#: 向 ECHA 搜尋本機沒有的識別碼時回報的訊息開頭，後面接逗號分隔的識別碼。
#: GUI 靠它把這則訊息改成筆數＋明細。
SEARCH_MISSING_PREFIX = "向 ECHA 搜尋本機沒有的物質: "
EXCEL_COLUMNS = (
    "CAS No.",
    "物質名稱",
    "危害聲明",
    "危害圖示、危害警語",
)


def identifier_kind(value: str) -> str | None:
    """Return "cas_number", "rml_id" or None for an ECHA substance identifier."""

    if CAS_NUMBER_PATTERN.fullmatch(value):
        return "cas_number"
    if RML_ID_PATTERN.fullmatch(value):
        return "rml_id"
    return None


def normalize_identifiers(values: Iterable[str]) -> tuple[list[str], list[str]]:
    """Split values into recognised identifiers (deduplicated) and invalid ones."""

    valid: list[str] = []
    invalid: list[str] = []
    seen: set[str] = set()

    for value in values:
        identifier = value.strip()
        if not identifier or identifier in seen:
            continue
        seen.add(identifier)

        if identifier_kind(identifier) is None:
            invalid.append(identifier)
        else:
            valid.append(identifier)

    return valid, invalid


def normalize_category_sources(category_sources: Sequence[str]) -> tuple[str, ...]:
    normalized = tuple(
        dict.fromkeys(source.strip() for source in category_sources if source.strip())
    )
    if not normalized:
        raise ValueError("category_sources must contain at least one value")
    return normalized


def _substance_record(substance: Substance) -> dict[str, str | None]:
    return {
        "rml_id": substance.rml_id,
        "cas_number": substance.cas_number,
        "name": substance.name,
    }


def find_substances(
    identifiers: Sequence[str],
) -> dict[str, list[dict[str, str | None]]]:
    """Map every identifier to the substances it matches, keeping request order."""

    matches: dict[str, list[dict[str, str | None]]] = {
        identifier: [] for identifier in identifiers
    }
    if not identifiers:
        return matches

    cas_numbers = [i for i in identifiers if identifier_kind(i) == "cas_number"]
    rml_ids = [i for i in identifiers if identifier_kind(i) == "rml_id"]

    with Session(api.engine) as session:
        if cas_numbers:
            substances = session.exec(
                select(Substance).where(Substance.cas_number.in_(cas_numbers))
            ).all()
            for substance in substances:
                if substance.cas_number in matches:
                    matches[substance.cas_number].append(_substance_record(substance))
        if rml_ids:
            substances = session.exec(
                select(Substance).where(Substance.rml_id.in_(rml_ids))
            ).all()
            for substance in substances:
                if substance.rml_id in matches:
                    matches[substance.rml_id].append(_substance_record(substance))

    return matches


def _substance_search_filter(statement, term: str):
    """把搜尋字串套成 name / CAS / EC / RML 的模糊比對。"""

    if not term:
        return statement
    pattern = f"%{term}%"
    return statement.where(
        or_(
            Substance.name.ilike(pattern),
            Substance.cas_number.ilike(pattern),
            Substance.ec_number.ilike(pattern),
            Substance.rml_id.ilike(pattern),
        )
    )


def count_substances(query: str = "") -> int:
    """符合搜尋條件的物質筆數；空字串代表全部。"""

    with Session(api.engine) as session:
        statement = _substance_search_filter(
            select(func.count()).select_from(Substance), query.strip()
        )
        return session.exec(statement).one()


def search_substances(
    query: str = "",
    *,
    limit: int | None = None,
    offset: int = 0,
) -> list[dict[str, Any]]:
    """以名稱、CAS No.、EC No. 或 RML ID 的片段搜尋本機物質清單。

    每筆附上已存的分類報告數，讓呼叫端能看出哪些還沒同步過。
    """

    term = query.strip()
    with Session(api.engine) as session:
        statement = _substance_search_filter(select(Substance), term)
        statement = statement.order_by(Substance.name, Substance.rml_id)
        if offset:
            statement = statement.offset(offset)
        if limit is not None:
            statement = statement.limit(limit)
        substances = session.exec(statement).all()
        return _substance_rows(session, substances)


def _substance_rows(
    session: Session, substances: Sequence[Substance]
) -> list[dict[str, Any]]:
    """物質清單的列資料，附上本機已存的分類報告數。"""

    counts: dict[str, int] = {}
    if substances:
        rows = session.exec(
            select(Classification.rml_id, func.count(Classification.id))
            .where(
                Classification.rml_id.in_(
                    [substance.rml_id for substance in substances]
                )
            )
            .group_by(Classification.rml_id)
        ).all()
        counts = {rml_id: total for rml_id, total in rows}

    return [
        {
            "rml_id": substance.rml_id,
            "cas_number": substance.cas_number,
            "ec_number": substance.ec_number,
            "name": substance.name,
            "classification_count": counts.get(substance.rml_id, 0),
        }
        for substance in substances
    ]


async def search_echa_substances(
    query: str,
    *,
    page: int = 0,
    page_size: int = 50,
) -> tuple[int, list[dict[str, Any]]]:
    """直接用 ECHA CHEM 的搜尋找物質（模糊比對名稱、CAS、EC 等），page 從 0 起算。

    結果會寫進本機物質清單，之後就能在本機搜尋、選取與抓取分類。
    回傳 (ECHA 上的總筆數, 這一頁的列資料)，列格式與 search_substances 相同。
    """

    create_tables()
    async with api.ECHAHttpClient(max_concurrency=1, show_progress=False) as http:
        total, items = await api.query_substances(
            http, query.strip(), page_index=page + 1, page_size=page_size
        )
    rml_ids = api.save_search_items(items)

    with Session(api.engine) as session:
        substances = session.exec(
            select(Substance).where(Substance.rml_id.in_(rml_ids))
        ).all()
        by_id = {substance.rml_id: substance for substance in substances}
        ordered = [by_id[rml_id] for rml_id in rml_ids if rml_id in by_id]
        return total, _substance_rows(session, ordered)


# ------------------------------------------------------------------ 暫存清單


def staged_substances(query: str = "") -> list[dict[str, Any]]:
    """暫存清單的列資料（依加入順序），query 以名稱、CAS、EC、RML ID 片段過濾。"""

    with Session(api.engine) as session:
        statement = _substance_search_filter(
            select(Substance).join(
                StagedSubstance, StagedSubstance.rml_id == Substance.rml_id
            ),
            query.strip(),
        ).order_by(StagedSubstance.added_at, Substance.rml_id)
        return _substance_rows(session, session.exec(statement).all())


def staged_rml_ids() -> list[str]:
    with Session(api.engine) as session:
        return list(
            session.exec(
                select(StagedSubstance.rml_id).order_by(StagedSubstance.added_at)
            ).all()
        )


def add_staged(rml_ids: Iterable[str]) -> int:
    """加入暫存清單（已在清單內的略過），回傳實際新增的筆數。"""

    added = 0
    now = datetime.datetime.now(datetime.timezone.utc)
    with Session(api.engine) as session:
        for offset, rml_id in enumerate(dict.fromkeys(rml_ids)):
            if session.get(StagedSubstance, rml_id) is not None:
                continue
            if session.get(Substance, rml_id) is None:
                continue
            # 同一批加入的保持原順序
            session.add(
                StagedSubstance(
                    rml_id=rml_id,
                    added_at=now + datetime.timedelta(microseconds=offset),
                )
            )
            added += 1
        session.commit()
    return added


def remove_staged(rml_ids: Iterable[str]) -> None:
    with Session(api.engine) as session:
        session.exec(
            delete(StagedSubstance).where(StagedSubstance.rml_id.in_(list(rml_ids)))
        )
        session.commit()


def clear_staged() -> None:
    with Session(api.engine) as session:
        session.exec(delete(StagedSubstance))
        session.commit()


def _error_record(
    *,
    stage: str,
    error: Exception,
    identifier: str | None = None,
    rml_id: str | None = None,
    category_source: str | None = None,
    classification_id: str | None = None,
) -> dict[str, str]:
    record = {
        "stage": stage,
        "error": f"{type(error).__name__}: {error}",
    }
    optional_values = {
        "identifier": identifier,
        "rml_id": rml_id,
        "category_source": category_source,
        "classification_id": classification_id,
    }
    record.update(
        {
            key: value
            for key, value in optional_values.items()
            if value is not None
        }
    )
    return record


def _unique(values: Iterable[str | None]) -> list[str]:
    return list(dict.fromkeys(value for value in values if value))


def classification_reports(
    session: Session,
    *,
    rml_id: str,
    category_sources: Sequence[str],
    include_pending: bool = False,
) -> list[dict[str, Any]]:
    """Every stored classification report for a substance, best display order first.

    只存了摘要、細節還沒抓的報告（ClassificationDetailsPending）預設略過，
    免得 Excel 與舊介面出現空白的危害聲明；include_pending=True 時一併列出，
    並以 details_pending 標示。
    """

    pending_ids = set(
        session.exec(
            select(ClassificationDetailPending.classification_id)
            .join(
                Classification,
                Classification.id == ClassificationDetailPending.classification_id,
            )
            .where(Classification.rml_id == rml_id)
        ).all()
    )

    reports: list[dict[str, Any]] = []
    for category_source in category_sources:
        classifications = session.exec(
            select(Classification)
            .where(
                Classification.rml_id == rml_id,
                Classification.category_source == category_source,
            )
            .order_by(
                Classification.display_order.is_(None),
                Classification.display_order,
                Classification.id,
            )
        ).all()

        for classification in classifications:
            details_pending = classification.id in pending_ids
            if details_pending and not include_pending:
                continue
            hazard_statement_links = session.exec(
                select(ClassificationHazardStatementLink)
                .where(
                    ClassificationHazardStatementLink.classification_id
                    == classification.id
                )
                .order_by(
                    ClassificationHazardStatementLink.display_order,
                    ClassificationHazardStatementLink.id,
                )
            ).all()
            pictogram_links = session.exec(
                select(ClassificationGHSPictogramLink).where(
                    ClassificationGHSPictogramLink.classification_id
                    == classification.id
                )
            ).all()

            reports.append(
                {
                    "classification_id": classification.id,
                    "category_source": category_source,
                    "details_pending": details_pending,
                    "data_source": classification.data_source,
                    "display_order": classification.display_order,
                    "last_update_date": (
                        classification.last_update_date.isoformat()
                        if classification.last_update_date
                        else None
                    ),
                    "notification_percentage": (
                        classification.substance_notification_percentage
                    ),
                    "hazard_statement_codes": _unique(
                        link.hazard_statement_code
                        for link in hazard_statement_links
                    ),
                    "pictogram_codes": sorted(
                        _unique(link.ghs_pictogram_code for link in pictogram_links)
                    ),
                    "signal_word_codes": _unique(
                        link.signal_word_code for link in hazard_statement_links
                    ),
                }
            )

    return reports


def substance_reports(
    rml_id: str,
    *,
    category_sources: Sequence[str] = DEFAULT_CATEGORY_SOURCES,
) -> list[dict[str, Any]]:
    """單一物質已存的分類報告；供逐筆顯示用，比整個 lookup 便宜。"""

    with Session(api.engine) as session:
        return classification_reports(
            session,
            rml_id=rml_id,
            category_sources=normalize_category_sources(category_sources),
        )


def lookup(
    identifiers: Sequence[str],
    *,
    category_sources: Sequence[str] = DEFAULT_CATEGORY_SOURCES,
    include_pending: bool = False,
) -> list[dict[str, Any]]:
    """Read every substance and classification report already stored locally."""

    normalized_identifiers, invalid = normalize_identifiers(identifiers)
    normalized_category_sources = normalize_category_sources(category_sources)
    substances_by_identifier = find_substances(normalized_identifiers)

    results: list[dict[str, Any]] = []
    for identifier in invalid:
        results.append(
            {
                "identifier": identifier,
                "status": "invalid",
                "substances": [],
            }
        )

    with Session(api.engine) as session:
        for identifier in normalized_identifiers:
            substances = substances_by_identifier.get(identifier, [])
            results.append(
                {
                    "identifier": identifier,
                    "status": "ok" if substances else "not_found",
                    "substances": [
                        {
                            **substance,
                            "reports": classification_reports(
                                session,
                                rml_id=substance["rml_id"],
                                category_sources=normalized_category_sources,
                                include_pending=include_pending,
                            ),
                        }
                        for substance in substances
                    ],
                }
            )

    return results


def build_excel_rows(
    results: Sequence[dict[str, Any]],
    *,
    all_reports: bool = False,
) -> list[dict[str, str]]:
    """Build result rows; by default only the leading report of each substance."""

    rows: list[dict[str, str]] = []
    for result in results:
        if not result["substances"]:
            rows.append(
                {
                    "CAS No.": result["identifier"],
                    "物質名稱": "",
                    "危害聲明": "",
                    "危害圖示、危害警語": "",
                }
            )
            continue

        for substance in result["substances"]:
            reports = substance["reports"]
            if not all_reports:
                reports = reports[:1]
            if not reports:
                reports = [{"hazard_statement_codes": [], "pictogram_codes": [], "signal_word_codes": []}]

            for report in reports:
                rows.append(
                    {
                        "CAS No.": substance["cas_number"] or result["identifier"],
                        "物質名稱": substance["name"],
                        "危害聲明": "\n".join(report["hazard_statement_codes"]),
                        "危害圖示、危害警語": "\n".join(
                            report["pictogram_codes"] + report["signal_word_codes"]
                        ),
                    }
                )

    return rows


def write_excel(rows: Sequence[dict[str, str]], output_path: str | Path) -> Path:
    """Write and verify the requested ECHA result workbook."""

    path = Path(output_path)
    if path.suffix.lower() != ".xlsx":
        path = path.with_suffix(".xlsx")
    path.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "ECHA 結果"
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = f"A1:D{max(1, len(rows) + 1)}"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for column_index, heading in enumerate(EXCEL_COLUMNS, start=1):
        cell = worksheet.cell(row=1, column=column_index, value=heading)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_index, row in enumerate(rows, start=2):
        max_lines = 1
        for column_index, heading in enumerate(EXCEL_COLUMNS, start=1):
            value = row.get(heading, "")
            cell = worksheet.cell(
                row=row_index,
                column=column_index,
                value=value,
            )
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            max_lines = max(max_lines, value.count("\n") + 1)
        worksheet.row_dimensions[row_index].height = min(120, 18 * max_lines)

    worksheet.column_dimensions["A"].width = 16
    worksheet.column_dimensions["B"].width = 42
    worksheet.column_dimensions["C"].width = 24
    worksheet.column_dimensions["D"].width = 28
    worksheet.row_dimensions[1].height = 24

    workbook.save(path)

    verified_workbook = load_workbook(path, read_only=True, data_only=False)
    verified_sheet = verified_workbook["ECHA 結果"]
    actual_headings = tuple(
        verified_sheet.cell(row=1, column=index).value
        for index in range(1, len(EXCEL_COLUMNS) + 1)
    )
    if actual_headings != EXCEL_COLUMNS:
        raise ValueError(
            f"Excel header verification failed: {actual_headings!r}"
        )
    if verified_sheet.max_row != len(rows) + 1:
        raise ValueError(
            "Excel row-count verification failed: "
            f"expected {len(rows) + 1}, got {verified_sheet.max_row}"
        )
    verified_workbook.close()

    return path.resolve()


def create_tables() -> None:
    SQLModel.metadata.create_all(api.engine)


async def update_substances(*, max_concurrency: int = 3, progress=None) -> int:
    """Refresh the local substance list from the ECHA export."""

    create_tables()
    async with api.ECHAHttpClient(max_concurrency=max_concurrency) as http:
        await api.fetch_substances(http, progress=progress)

    return substance_count()


def substance_count() -> int:
    """本機物質清單的筆數。"""

    create_tables()
    with Session(api.engine) as session:
        return session.exec(select(func.count()).select_from(Substance)).one()


def _delete_classifications(session: Session, classification_ids: Sequence[str]) -> None:
    """Remove classifications and their link rows (bulk delete skips ORM cascade)."""

    if not classification_ids:
        return
    for statement in (
        delete(ClassificationDetailPending).where(
            ClassificationDetailPending.classification_id.in_(classification_ids)
        ),
        delete(ClassificationHazardStatementLink).where(
            ClassificationHazardStatementLink.classification_id.in_(classification_ids)
        ),
        delete(ClassificationGHSPictogramLink).where(
            ClassificationGHSPictogramLink.classification_id.in_(classification_ids)
        ),
        delete(Classification).where(Classification.id.in_(classification_ids)),
    ):
        session.exec(statement)


def clear_classifications(
    identifiers: Sequence[str] | None = None,
    *,
    category_sources: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Delete classification reports, optionally limited to substances and sources."""

    create_tables()
    summary: dict[str, Any] = {"invalid": [], "not_found": [], "deleted": 0}

    statement = select(Classification)
    if identifiers is not None:
        normalized_identifiers, summary["invalid"] = normalize_identifiers(identifiers)
        substances_by_identifier = find_substances(normalized_identifiers)
        summary["not_found"] = [
            identifier
            for identifier in normalized_identifiers
            if not substances_by_identifier.get(identifier)
        ]
        rml_ids = _unique(
            substance["rml_id"]
            for substances in substances_by_identifier.values()
            for substance in substances
        )
        if not rml_ids:
            return summary
        statement = statement.where(Classification.rml_id.in_(rml_ids))

    if category_sources is not None:
        statement = statement.where(
            Classification.category_source.in_(
                normalize_category_sources(category_sources)
            )
        )

    with Session(api.engine) as session:
        classification_ids = [
            classification.id for classification in session.exec(statement).all()
        ]
        _delete_classifications(session, classification_ids)
        session.commit()

    summary["deleted"] = len(classification_ids)
    return summary


def clear_substances() -> dict[str, int]:
    """Delete every substance together with its classification data."""

    create_tables()
    with Session(api.engine) as session:
        classification_ids = [
            classification.id
            for classification in session.exec(select(Classification)).all()
        ]
        _delete_classifications(session, classification_ids)
        substance_count = len(session.exec(select(Substance)).all())
        session.exec(delete(SubstanceIdentity))
        session.exec(delete(StagedSubstance))
        session.exec(delete(Substance))
        session.commit()

    return {
        "substances_deleted": substance_count,
        "classifications_deleted": len(classification_ids),
    }


def _mark_pending(classification_ids: Sequence[str]) -> None:
    """把報告記成「細節待補」，順便清掉已不存在的報告留下的紀錄。"""

    with Session(api.engine) as session:
        session.exec(
            delete(ClassificationDetailPending).where(
                ClassificationDetailPending.classification_id.not_in(
                    select(Classification.id)
                )
            )
        )
        for classification_id in classification_ids:
            if session.get(ClassificationDetailPending, classification_id) is None:
                session.add(
                    ClassificationDetailPending(classification_id=classification_id)
                )
        session.commit()


async def fetch_report_details(
    category_source: str,
    classification_id: str,
    *,
    max_concurrency: int = 2,
) -> None:
    """補抓一份報告的危害聲明與 GHS 圖示，成功後移除待補紀錄。"""

    create_tables()
    async with api.ECHAHttpClient(
        max_concurrency=max_concurrency, show_progress=False
    ) as http:
        await asyncio.gather(
            api.fetch_substance_classification_hazard_statement_label(
                http, category_source, classification_id
            ),
            api.fetch_substance_classification_ghs_pictograms(
                http, category_source, classification_id
            ),
        )
    with Session(api.engine) as session:
        session.exec(
            delete(ClassificationDetailPending).where(
                ClassificationDetailPending.classification_id == classification_id
            )
        )
        session.commit()


async def _fetch_classification_detail(
    stage: str,
    classification_id: str,
    request: Awaitable[dict],
) -> tuple[str, str, Exception | None]:
    """Await a detail request; the payload is already persisted by api.fetch_*."""

    try:
        await request
    except Exception as error:
        return stage, classification_id, error
    return stage, classification_id, None


async def _sync_with_http(
    http: api.ECHAHttpClient,
    identifiers: Iterable[str],
    *,
    category_sources: Sequence[str] = DEFAULT_CATEGORY_SOURCES,
    refresh_substances_if_missing: bool = True,
    max_reports: int | None = None,
    detail_reports: int | None = None,
    progress: progress_module.ProgressReporter | None = None,
    on_substance: Callable[[dict[str, Any]], Any] | None = None,
) -> dict[str, Any]:
    """Synchronize ECHA C&L data for every substance matching the identifiers.

    max_reports 決定每個來源存幾份報告；detail_reports 決定其中前幾份要立刻
    抓危害聲明與圖示（None 表示全部），其餘記成待補，之後用 fetch_report_details 補。

    on_substance 會在每個物質抓完後立刻被呼叫（傳入該物質的 summary），
    讓呼叫端可以邊抓邊顯示；回傳 awaitable 的話會被 await。
    """

    reporter = progress or progress_module.NullReporter()
    normalized_identifiers, invalid_identifiers = normalize_identifiers(identifiers)
    normalized_category_sources = normalize_category_sources(category_sources)

    create_tables()
    summary: dict[str, Any] = {
        "requested": normalized_identifiers,
        "invalid": invalid_identifiers,
        "not_found": [],
        "processed": [],
        "errors": [],
    }

    substances_by_identifier = find_substances(normalized_identifiers)
    missing_identifiers = [
        identifier
        for identifier in normalized_identifiers
        if not substances_by_identifier.get(identifier)
    ]

    if missing_identifiers and refresh_substances_if_missing:
        # 本機清單只有 REACH 註冊物質；缺的逐筆用 ECHA 搜尋補，
        # 比重抓整份清單快，也找得到只在 C&L Inventory 的物質。
        reporter.message(
            SEARCH_MISSING_PREFIX + ", ".join(missing_identifiers)
        )
        reporter.open(
            "search",
            description=f"搜尋物質 0/{len(missing_identifiers)}",
            total=len(missing_identifiers),
        )
        for search_index, identifier in enumerate(missing_identifiers, start=1):
            reporter.update("search", detail=identifier)
            try:
                await api.search_substance(http, identifier)
            except Exception as error:
                summary["errors"].append(
                    _error_record(
                        stage="search_substance",
                        error=error,
                        identifier=identifier,
                    )
                )
            reporter.update(
                "search",
                advance=1,
                description=f"搜尋物質 {search_index}/{len(missing_identifiers)}",
            )
        reporter.close("search")
        substances_by_identifier = find_substances(normalized_identifiers)

    tasks = [
        (identifier, substance)
        for identifier in normalized_identifiers
        for substance in substances_by_identifier.get(identifier, [])
    ]
    summary["not_found"] = [
        identifier
        for identifier in normalized_identifiers
        if not substances_by_identifier.get(identifier)
    ]

    reporter.open(
        "substances",
        description=f"化學物質 0/{len(tasks)}",
        total=len(tasks),
    )
    for task_index, (identifier, substance) in enumerate(tasks, start=1):
        rml_id = substance["rml_id"]
        reporter.update("substances", detail=f"{identifier} {rml_id}")
        substance_summary: dict[str, Any] = {
            "identifier": identifier,
            "rml_id": rml_id,
            "cas_number": substance["cas_number"],
            "name": substance["name"],
            "sources": {},
        }

        try:
            await api.fetch_substance_identity(http, rml_id)
        except Exception as error:
            summary["errors"].append(
                _error_record(
                    stage="identity",
                    error=error,
                    identifier=identifier,
                    rml_id=rml_id,
                )
            )

        for category_source in normalized_category_sources:
            source_summary = {"classification_count": 0}
            substance_summary["sources"][category_source] = source_summary
            try:
                classification_ids = await api.fetch_classifications(
                    http,
                    category_source,
                    rml_id,
                    max_reports=max_reports,
                )
            except Exception as error:
                summary["errors"].append(
                    _error_record(
                        stage="classifications",
                        error=error,
                        identifier=identifier,
                        rml_id=rml_id,
                        category_source=category_source,
                    )
                )
                continue

            source_summary["classification_count"] = len(classification_ids)
            detailed_ids = (
                classification_ids
                if detail_reports is None
                else classification_ids[:detail_reports]
            )
            _mark_pending(classification_ids[len(detailed_ids):])
            detail_requests = [
                _fetch_classification_detail(
                    stage,
                    classification_id,
                    request,
                )
                for classification_id in detailed_ids
                for stage, request in (
                    (
                        "hazard_statements",
                        api.fetch_substance_classification_hazard_statement_label(
                            http,
                            category_source,
                            classification_id,
                        ),
                    ),
                    (
                        "ghs_pictograms",
                        api.fetch_substance_classification_ghs_pictograms(
                            http,
                            category_source,
                            classification_id,
                        ),
                    ),
                )
            ]
            reporter.open(
                "details",
                description=f"物質資訊 {category_source}/{identifier}",
                total=len(detail_requests),
            )
            for completed in asyncio.as_completed(detail_requests):
                stage, classification_id, error = await completed
                reporter.update(
                    "details",
                    advance=1,
                    detail=f"{classification_id} {stage}",
                )
                if error is not None:
                    summary["errors"].append(
                        _error_record(
                            stage=stage,
                            error=error,
                            identifier=identifier,
                            rml_id=rml_id,
                            category_source=category_source,
                            classification_id=classification_id,
                        )
                    )
            reporter.close("details")

        summary["processed"].append(substance_summary)
        if on_substance is not None:
            outcome = on_substance(substance_summary)
            if inspect.isawaitable(outcome):
                await outcome
        reporter.update(
            "substances",
            advance=1,
            description=f"化學物質 {task_index}/{len(tasks)}",
        )

    reporter.close("substances")
    return summary


async def fetch_identities(
    rml_ids: Sequence[str],
    *,
    max_concurrency: int = 3,
) -> dict[str, Exception | None]:
    """只向 ECHA 取物質的識別資訊與結構圖（不碰分類），回傳每個 RML ID 的錯誤。"""

    create_tables()
    outcomes: dict[str, Exception | None] = {}
    async with api.ECHAHttpClient(
        max_concurrency=max_concurrency, show_progress=False
    ) as http:

        async def fetch(rml_id: str) -> None:
            try:
                await api.fetch_substance_identity(http, rml_id)
            except Exception as error:
                outcomes[rml_id] = error
            else:
                outcomes[rml_id] = None

        await asyncio.gather(*(fetch(rml_id) for rml_id in dict.fromkeys(rml_ids)))
    return outcomes


async def sync_classifications(
    identifiers: Iterable[str],
    *,
    category_sources: Sequence[str] = DEFAULT_CATEGORY_SOURCES,
    refresh_substances_if_missing: bool = True,
    max_reports: int | None = None,
    detail_reports: int | None = None,
    max_concurrency: int = 3,
    progress: progress_module.ProgressReporter | None = None,
    on_substance: Callable[[dict[str, Any]], Any] | None = None,
) -> dict[str, Any]:
    """Synchronize ECHA C&L data with bounded asynchronous HTTP requests."""

    async with api.ECHAHttpClient(max_concurrency=max_concurrency) as http:
        return await _sync_with_http(
            http,
            identifiers,
            category_sources=category_sources,
            refresh_substances_if_missing=refresh_substances_if_missing,
            max_reports=max_reports,
            detail_reports=detail_reports,
            progress=progress,
            on_substance=on_substance,
        )
