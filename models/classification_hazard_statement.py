from typing import TYPE_CHECKING

import sqlmodel

if TYPE_CHECKING:
    from models.classifications import Classification
    from models.hazard_statements import HazardStatement


class ClassificationHazardStatementLink(sqlmodel.SQLModel, table=True):
    __tablename__ = "ClassificationHazardStatementLinks"

    # ECHA API: labellingHazardStatementId
    id: str = sqlmodel.Field(primary_key=True)
    classification_id: str = sqlmodel.Field(
        foreign_key="Classifications.id",
        ondelete="CASCADE",
        index=True,
    )
    hazard_statement_code: str = sqlmodel.Field(
        foreign_key="HazardStatements.code",
        ondelete="CASCADE",
        index=True,
    )

    # These values describe this classification-hazard-statement link.
    display_order: int = sqlmodel.Field()
    signal_word_code: str | None = sqlmodel.Field(default=None)
    signal_word_text: str | None = sqlmodel.Field(default=None)

    classification: "Classification" = sqlmodel.Relationship(
        back_populates="hazard_statement_links",
    )
    hazard_statement: "HazardStatement" = sqlmodel.Relationship(
        back_populates="classification_links",
    )
