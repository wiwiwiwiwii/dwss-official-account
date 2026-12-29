"""Build the workbench job status payload and redacted error report."""

from __future__ import annotations

import platform
import sys
import time

from report_to_wechat import APP_VERSION
from report_to_wechat.app.ports import PlatformHost
from report_to_wechat.app.workbench.state import JobItemState, JobState
from report_to_wechat.domain.diagnostics import (
    ErrorReportContext,
    ErrorReportItem,
    ErrorReportJob,
    build_error_report,
)
from report_to_wechat.domain.eta import (
    EtaHistory,
    EtaProfile,
    compute_item_eta,
)


def build_job_payload(
    job: JobState,
    now_s: float,
    store: EtaHistory,
    *,
    profile: EtaProfile | None = None,
) -> dict[str, object]:
    """Serialize job status and estimate running items using the supplied Unix time."""
    rows = [
        item.to_api_dict(
            compute_item_eta(
                item.to_eta_snapshot(),
                now_s,
                store,
                job_modes=job.modes,
                profile=profile,
            )
            if item.state == "running"
            else None
        )
        for item in job.items
    ]
    return {
        "id": job.job_id,
        "state": job.state,
        "now": now_s,
        "modes": list(job.modes),
        "items": rows,
    }


def snapshot_item_error_report(
    job: JobState, item: JobItemState
) -> tuple[ErrorReportJob, ErrorReportItem]:
    """Copy the failed item and its job options while the caller holds the job lock."""
    report_job = ErrorReportJob(
        modes=job.modes,
        toc=job.toc,
        forecast_tables=job.forecast_tables,
        title_type=job.title_type,
    )
    report_item = ErrorReportItem(
        name=item.name,
        state=item.state,
        exit_code=item.exit_code,
        hint=item.hint,
        log=tuple(item.log),
        error=item.error,
    )
    return report_job, report_item


def format_item_error_report(
    report_job: ErrorReportJob,
    report_item: ErrorReportItem,
    *,
    packaged: bool,
    host: PlatformHost,
) -> str:
    """Collect runtime diagnostics and format the failed item snapshot with redaction."""
    context = ErrorReportContext(
        app_version=APP_VERSION,
        packaged=packaged,
        os_info=platform.platform(),
        python_version=sys.version.split()[0],
        timestamp=time.strftime("%Y-%m-%d %H:%M:%S"),
        environment_lines=tuple(host.collect_diagnostic_env_lines()),
    )
    return build_error_report(context, report_job, report_item)
