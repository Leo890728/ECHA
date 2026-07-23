from typing import TYPE_CHECKING

import sqlmodel

if TYPE_CHECKING:
    from models.classification_ghs_pictogram import (
        ClassificationGHSPictogramLink,
    )


class GHSPictogram(sqlmodel.SQLModel, table=True):
    __tablename__ = "GHSPictograms"

    code: str = sqlmodel.Field(primary_key=True)
    description: str = sqlmodel.Field()
    pictogram: bytes | None = sqlmodel.Field(
        default=None,
        sa_column=sqlmodel.Column(sqlmodel.LargeBinary, nullable=True),
    )

    classification_links: list["ClassificationGHSPictogramLink"] = (
        sqlmodel.Relationship(
            back_populates="ghs_pictogram",
            cascade_delete=True,
        )
    )
