import datetime
from typing import Optional

import sqlmodel


class SubstanceIdentity(sqlmodel.SQLModel, table=True):
    """ECHA CHEM 物質頁 Identity 區塊的資料（api-substance/v1/substance/{rml_id}）。

    獨立成一張表而不是加在 Substances 上：create_all 不會替既有的表加欄位，
    分開放就不必遷移舊資料庫。有這一列代表已經向 ECHA 問過，欄位可能仍是空的。
    """

    __tablename__ = "SubstanceIdentities"

    rml_id: str = sqlmodel.Field(
        foreign_key="Substances.rml_id",
        ondelete="CASCADE",
        primary_key=True,
    )
    description: Optional[str] = sqlmodel.Field(default=None)
    molecular_formula: Optional[str] = sqlmodel.Field(default=None)
    iupac_name: Optional[str] = sqlmodel.Field(default=None)
    inchi: Optional[str] = sqlmodel.Field(default=None)
    smiles: Optional[str] = sqlmodel.Field(default=None)

    # 結構圖原始檔（ECHA 給的是 base64 編碼的 JPEG，這裡存解碼後的位元組）
    structure_image: Optional[bytes] = sqlmodel.Field(
        default=None,
        sa_column=sqlmodel.Column(sqlmodel.LargeBinary, nullable=True),
    )
    fetched_at: datetime.datetime = sqlmodel.Field()
