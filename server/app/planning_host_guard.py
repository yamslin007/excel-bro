"""Fixed host capability facts, without exception text or source identities."""

IDENTITY_UNAVAILABLE_CODE = "identity_unavailable"
IDENTITY_UNAVAILABLE_MESSAGE = (
    "当前宿主未提供来源工作表的稳定身份，无法建立可信的来源与恢复材料，本次未生成写入计划。"
    "原需求已保留，请保留现场；需要补齐宿主身份适配后才能安全继续。"
    "重复读取、重新选表、手填来源值或改写为公式不能替代身份证据。"
)


class PlanningIdentityUnavailable(RuntimeError):
    def __init__(self) -> None:
        super().__init__(IDENTITY_UNAVAILABLE_MESSAGE)
