import sqlmodel

from typing import Optional


class Substance(sqlmodel.SQLModel, table=True):
    __tablename__ = "Substances"

    rml_id: str = sqlmodel.Field(primary_key=True, index=True)
    ec_number: Optional[str] = sqlmodel.Field(default=None)
    cas_number: Optional[str] = sqlmodel.Field(default=None, index=True)
    name: str = sqlmodel.Field()
