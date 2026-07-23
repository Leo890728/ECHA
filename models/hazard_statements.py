from typing import TYPE_CHECKING

import sqlmodel

if TYPE_CHECKING:
    from models.classification_hazard_statement import (
        ClassificationHazardStatementLink,
    )


class HazardStatement(sqlmodel.SQLModel, table=True):
    __tablename__ = "HazardStatements"

    code: str = sqlmodel.Field(primary_key=True)
    description: str = sqlmodel.Field()

    classification_links: list["ClassificationHazardStatementLink"] = (
        sqlmodel.Relationship(
            back_populates="hazard_statement",
            cascade_delete=True,
        )
    )
