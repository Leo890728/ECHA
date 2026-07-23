from typing import TYPE_CHECKING

import sqlmodel

if TYPE_CHECKING:
    from models.classifications import Classification
    from models.ghs_pictogram import GHSPictogram


class ClassificationGHSPictogramLink(sqlmodel.SQLModel, table=True):
    __tablename__ = "ClassificationGHSPictogramLinks"

    classification_id: str = sqlmodel.Field(
        foreign_key="Classifications.id",
        ondelete="CASCADE",
        primary_key=True,
    )
    ghs_pictogram_code: str = sqlmodel.Field(
        foreign_key="GHSPictograms.code",
        ondelete="CASCADE",
        primary_key=True,
    )
    display_order: int = sqlmodel.Field()

    classification: "Classification" = sqlmodel.Relationship(
        back_populates="ghs_pictogram_links",
    )
    ghs_pictogram: "GHSPictogram" = sqlmodel.Relationship(
        back_populates="classification_links",
    )
