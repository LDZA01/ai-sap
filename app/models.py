from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class SapConfig:
    sap_logon_path: str
    connection_name: str
    client: str
    username: str
    password: str
    language: str = "EN"
    multi_logon_option: str = "continue_without_ending"


@dataclass(frozen=True)
class EmailConfig:
    smtp_host: str
    smtp_port: int
    sender_email: str
    sender_password: str
    recipients: list[str]
    subject: str
    body: str


@dataclass(frozen=True)
class RuntimeConfig:
    skip_success_rows: bool = True
    stop_on_error: bool = False
    screenshot_on_error: bool = True
    dry_run: bool = True
    send_email: bool = False
    output_folder: str = "outputs"
    log_folder: str = "logs"


@dataclass(frozen=True)
class AppConfig:
    sap: SapConfig
    email: EmailConfig
    runtime: RuntimeConfig


@dataclass
class BomItem:
    row_number: int
    bom_group: str
    material: str
    plant: str
    bom_usage: str
    valid_from: str
    component: str
    component_quantity: float
    component_uom: str
    item_category: str
    output_status: str = ""
    output_message: str = ""
    sap_result: str = ""
    processed_at: str = ""


@dataclass
class BomGroup:
    key: str
    material: str
    plant: str
    bom_usage: str
    valid_from: str
    items: list[BomItem]


@dataclass(frozen=True)
class RunResult:
    output_path: Path
    log_path: Path
    success_count: int
    error_count: int
    skipped_count: int
    email_sent: bool
    stopped: bool = False
    halted: bool = False
    halt_reason: str = ""
