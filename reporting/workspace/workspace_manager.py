"""
Report Workspace Manager.
Handles report persistence, drafts, versioning, and human-in-the-loop review operations.
"""

import os
import json
from typing import List, Optional, Dict, Any
from datetime import datetime, timezone

from schemas.contracts import VerifiedReportObject, NarrativeSection


class ReportWorkspaceManager:
    """
    Manages the lifecycle, storage, and retrieval of report artifacts.
    """

    def __init__(self, workspace_dir: str = "data/workspace"):
        self.workspace_dir = workspace_dir
        os.makedirs(workspace_dir, exist_ok=True)

    def _get_report_path(self, report_id: str) -> str:
        return os.path.join(self.workspace_dir, f"{report_id}.json")

    def save_report(self, report: VerifiedReportObject) -> str:
        report.updated_at = datetime.now(timezone.utc).isoformat()
        filepath = self._get_report_path(report.report_id)
        with open(filepath, "w", encoding="utf-8") as f:
            f.write(report.model_dump_json(indent=2))
        return filepath

    def get_report(self, report_id: str) -> Optional[VerifiedReportObject]:
        filepath = self._get_report_path(report_id)
        if not os.path.exists(filepath):
            return None
        with open(filepath, "r", encoding="utf-8") as f:
            data = json.load(f)
        return VerifiedReportObject.model_validate(data)

    def list_reports(self) -> List[Dict[str, Any]]:
        results = []
        for fname in os.listdir(self.workspace_dir):
            if fname.endswith(".json"):
                fpath = os.path.join(self.workspace_dir, fname)
                try:
                    with open(fpath, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    results.append({
                        "report_id": data.get("report_id"),
                        "report_version": data.get("report_version"),
                        "status": data.get("status"),
                        "period": data.get("metadata", {}).get("period"),
                        "period_label": data.get("metadata", {}).get("period_label"),
                        "title": data.get("metadata", {}).get("title"),
                        "updated_at": data.get("updated_at"),
                        "facts_count": len(data.get("facts", [])),
                        "verification_summary": data.get("verification_summary", {})
                    })
                except Exception:
                    pass
        return sorted(results, key=lambda x: x.get("updated_at", ""), reverse=True)

    def update_narrative(
        self,
        report_id: str,
        section_code: str,
        new_text: str
    ) -> Optional[VerifiedReportObject]:
        report = self.get_report(report_id)
        if not report:
            return None

        for sec in report.sections:
            if sec.section_code == section_code:
                sec.text = new_text
                # Reset verification status until re-verified
                sec.verified = False

        self.save_report(report)
        return report

    def approve_report(self, report_id: str) -> Optional[VerifiedReportObject]:
        report = self.get_report(report_id)
        if not report:
            return None
        report.status = "approved"
        self.save_report(report)
        return report
