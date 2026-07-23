import datetime
from typing import TYPE_CHECKING

import sqlmodel

if TYPE_CHECKING:
    from models.classification_ghs_pictogram import (
        ClassificationGHSPictogramLink,
    )
    from models.classification_hazard_statement import (
        ClassificationHazardStatementLink,
    )


class Classification(sqlmodel.SQLModel, table=True):
    __tablename__ = "Classifications"

    id: str = sqlmodel.Field(primary_key=True)
    rml_id: str = sqlmodel.Field(foreign_key="Substances.rml_id")

    # 分類來源，Industry (產業界) 或 Harmonised (法規)
    category_source: str = sqlmodel.Field()
    data_source: str = sqlmodel.Field()
    display_order: int = sqlmodel.Field()
    last_update_date: datetime.date = sqlmodel.Field()

    # 是否被 ECHA CHEM 標記為突出／主要展示的分類紀錄
    is_prominent_flag: bool = sqlmodel.Field()

    # 分類元素在格式和組合上符合 CLP Annex I，例如危害類別與危害敘述彼此一致
    clp_annex_i_compliance_flag: bool = sqlmodel.Field()

    # 物質分類通報占比
    substance_notification_percentage: float = sqlmodel.Field()

    hazard_statement_links: list["ClassificationHazardStatementLink"] = (
        sqlmodel.Relationship(
            back_populates="classification",
            cascade_delete=True,
        )
    )
    ghs_pictogram_links: list["ClassificationGHSPictogramLink"] = (
        sqlmodel.Relationship(
            back_populates="classification",
            cascade_delete=True,
        )
    )
