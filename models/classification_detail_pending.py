import sqlmodel


class ClassificationDetailPending(sqlmodel.SQLModel, table=True):
    """只存了摘要、還沒抓危害聲明與 GHS 圖示的分類報告。

    抓分類時一次就能拿到所有報告的摘要，但每份報告的細節要另外兩個請求；
    只先抓第一份，其餘記在這裡，等使用者切換到那份報告時再補。
    用「待補」而不是「已抓」來記錄，舊資料庫裡的報告就全部視為已有細節，不需遷移。
    """

    __tablename__ = "ClassificationDetailsPending"

    classification_id: str = sqlmodel.Field(
        foreign_key="Classifications.id",
        ondelete="CASCADE",
        primary_key=True,
    )
