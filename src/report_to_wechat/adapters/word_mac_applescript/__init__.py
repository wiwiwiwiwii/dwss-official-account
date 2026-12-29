"""Public interface for macOS Microsoft Word AppleScript host and orphan recovery."""

from __future__ import annotations

from report_to_wechat.adapters.word_mac_applescript.exported_html import (
    copy_html_and_companions,
)
from report_to_wechat.adapters.word_mac_applescript.host import (
    MacAppleScriptWordHost,
    MacWordConfig,
)
from report_to_wechat.adapters.word_mac_applescript.lifecycle import (
    DEFAULT_WORD_CONTAINER_TMP,
    DEFAULT_WORD_LOCK_FILE,
    MacWordDeps,
    OwnerRecord,
    WordProbeStatus,
    WordProcessIdentity,
    WordProcessProbe,
    cleanup_word_orphans,
    default_pid_alive,
    default_word_identity,
    default_word_process_probe,
    ensure_not_encrypted,
    find_word_app,
    is_word_encrypted,
    read_owner_record,
    validate_docx_probe,
    word_process_lock,
    write_owner_record,
)
from report_to_wechat.adapters.word_mac_applescript.scripts import (
    WordOsascriptError,
    default_osascript_finder,
    default_osascript_runner,
    describe_word_error,
)

__all__ = [
    "DEFAULT_WORD_CONTAINER_TMP",
    "DEFAULT_WORD_LOCK_FILE",
    "MacAppleScriptWordHost",
    "MacWordConfig",
    "MacWordDeps",
    "OwnerRecord",
    "WordOsascriptError",
    "WordProbeStatus",
    "WordProcessIdentity",
    "WordProcessProbe",
    "cleanup_word_orphans",
    "copy_html_and_companions",
    "default_osascript_finder",
    "default_osascript_runner",
    "default_pid_alive",
    "default_word_identity",
    "default_word_process_probe",
    "describe_word_error",
    "ensure_not_encrypted",
    "find_word_app",
    "is_word_encrypted",
    "read_owner_record",
    "validate_docx_probe",
    "word_process_lock",
    "write_owner_record",
]
