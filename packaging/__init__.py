"""Cross-platform packaging metadata, naming, and maintenance bundle rules."""

from __future__ import annotations

from packaging.build_meta import (
    APP_DISPLAY_NAME,
    APP_IDENTIFIER,
    GITHUB_REPO,
    MAINTENANCE_SOURCE_TREES,
    MAINTENANCE_STATIC_FILES,
    PAYLOAD_FOOTER_FORMAT,
    PAYLOAD_FOOTER_MAGIC,
    PAYLOAD_FOOTER_SIZE,
    SHELL_VERSION_MARKER_PREFIX,
    WINDOWS_RELEASE_ASSET,
    BuildMetadata,
    collect_maintenance_files,
    load_build_metadata,
    macos_asset_filename,
    read_app_version,
    release_tag,
    version_quad,
    version_stem,
    windows_asset_filename,
)

__all__ = [
    "APP_DISPLAY_NAME",
    "APP_IDENTIFIER",
    "GITHUB_REPO",
    "MAINTENANCE_SOURCE_TREES",
    "MAINTENANCE_STATIC_FILES",
    "PAYLOAD_FOOTER_FORMAT",
    "PAYLOAD_FOOTER_MAGIC",
    "PAYLOAD_FOOTER_SIZE",
    "SHELL_VERSION_MARKER_PREFIX",
    "WINDOWS_RELEASE_ASSET",
    "BuildMetadata",
    "collect_maintenance_files",
    "load_build_metadata",
    "macos_asset_filename",
    "read_app_version",
    "release_tag",
    "version_quad",
    "version_stem",
    "windows_asset_filename",
]
