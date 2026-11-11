from __future__ import annotations

from dataclasses import dataclass


FLAG_RESULT_HEADERS = (
    "Requested Complete Flag", "Requested Purch Org Flag",
    "Actual Complete Flag", "Actual Purch Org Flag",
)


@dataclass(frozen=True)
class FlagActions:
    complete: str = "on"
    purchasing_org: str = "on"

    def __post_init__(self):
        if any(value not in {"on", "off", "keep"} for value in (self.complete, self.purchasing_org)):
            raise ValueError("Flag ต้องเป็น on, off หรือ keep")
        if self.complete == self.purchasing_org == "keep":
            raise ValueError("กรุณาเลือกตั้งหรือยกเลิก Flag อย่างน้อยหนึ่งช่อง")

    def for_name(self, name: str) -> str:
        return {"EINA-LOEKZ": self.complete, "EINE-LOEKZ": self.purchasing_org}[name]

    def as_tuple(self) -> tuple[str, str]:
        return self.complete, self.purchasing_org
