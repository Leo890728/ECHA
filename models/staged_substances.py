import datetime

import sqlmodel


class StagedSubstance(sqlmodel.SQLModel, table=True):
    """暫存清單：使用者挑出來要一起匯出的物質，跨次執行保留。"""

    __tablename__ = "StagedSubstances"

    rml_id: str = sqlmodel.Field(
        foreign_key="Substances.rml_id",
        ondelete="CASCADE",
        primary_key=True,
    )
    added_at: datetime.datetime = sqlmodel.Field()
