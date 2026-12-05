"""Short-lived, server-captured evidence for read-only ripple verification (#61).

The MCP client cannot replace the pre-edit inventory when verifying by plan_id.
This is NOT a transaction, edit executor, or proof of YMM4 project identity.
"""
from collections import OrderedDict
from dataclasses import dataclass
import hashlib
import json
import ntpath
import posixpath
import secrets
import time

from ripple_verification import _inventory, snapshot_timeline_id, verify_ripple_result


@dataclass(frozen=True)
class RippleEvidence:
    created: float
    before_json: bytes
    parameters_json: bytes
    sha256: str
    project_path: str
    timeline_id: str | None
    video_settings: tuple[tuple[str, int], ...]


def project_identity(project):
    """Require a saved, named project; normalize the host's path for comparison.

    A path is a useful guard against switching to another project, but is NOT
    an immutable project instance ID or proof of an atomic edit.
    """
    if (not isinstance(project, dict) or project.get("success") is not True
            or "error" in project or "error_code" in project
            or project.get("outcome_unknown", False) is not False):
        raise ValueError("YMM4 project identity is unavailable")
    path = project.get("projectPath")
    if (not isinstance(path, str) or not path or path != path.strip()
            or len(path) > 4096 or any(ord(c) < 32 or ord(c) == 127
                                        or 0xD800 <= ord(c) <= 0xDFFF for c in path)):
        raise ValueError("A valid saved project path is required")
    # ntpath.isabs("/tmp/movie.ymmp") is True even on Linux. Classify
    # drive-qualified/UNC Windows paths first, then POSIX absolute paths.
    # Otherwise two distinct case-sensitive POSIX projects could be treated
    # as the same project and falsely pass a captured ripple verification.
    if path.startswith(("\\\\?\\", "\\\\.\\", "//?/", "//./")):
        raise ValueError("Device namespace is not a supported saved project path")
    drive, tail = ntpath.splitdrive(path)
    if drive:
        if len(drive) == 2 and drive[1] == ":" and drive[0].isascii() and drive[0].isalpha():
            if not tail.startswith(("\\", "/")) or not tail.strip("\\/"):
                raise ValueError("Drive-relative or root-only paths are not saved projects")
        elif drive.startswith(("\\\\", "//")):
            # A UNC identity must include both server and share and a path
            # below that share. Do not accept a bare network authority.
            parts = drive.replace("/", "\\").lstrip("\\").split("\\")
            if (len(parts) != 2 or not all(parts)
                    or not tail.startswith(("\\", "/")) or not tail.strip("\\/")):
                raise ValueError("Incomplete UNC project path")
        else:
            raise ValueError("Unsupported Windows project path")
        return "windows:" + ntpath.normcase(ntpath.normpath(path))
    if path.startswith("\\"):
        raise ValueError("Root-relative Windows project paths are not absolute")
    if posixpath.isabs(path):
        return "posix:" + posixpath.normpath(path)
    raise ValueError("An absolute saved project path is required")


def _project_video_settings(project):
    settings = {}
    for field, maximum in (("fps", 240), ("width", 16384), ("height", 16384)):
        value = project.get(field)
        if value is None:
            continue
        if type(value) is not int or not 1 <= value <= maximum:
            raise ValueError(f"Invalid project {field}")
        settings[field] = value
    return settings


def check_captured_video_settings(project, captured_settings):
    """Reject any change in the values or availability of reported video settings."""
    try:
        observed = _project_video_settings(project)
    except ValueError:
        return {"success": False, "passed": False,
                "error_code": "RIPPLE_PROJECT_SETTINGS_UNAVAILABLE"}
    expected = dict(captured_settings)
    fields = dict.fromkeys((*expected, *observed))
    changed = [field for field in fields if expected.get(field) != observed.get(field)]
    if changed:
        return {"success": False, "passed": False,
                "error_code": "RIPPLE_PROJECT_SETTINGS_CHANGED",
                "mismatched_fields": changed}
    return None


def snapshot_project_error(project_before, snapshot, project_after):
    """Compare the project observations surrounding the inventory read."""
    try:
        before_settings = _project_video_settings(project_before)
        after_settings = _project_video_settings(project_after)
    except ValueError:
        return "RIPPLE_PROJECT_SETTINGS_UNAVAILABLE"
    if before_settings != after_settings:
        return "RIPPLE_PROJECT_SETTINGS_CHANGED"
    if not isinstance(snapshot, dict):
        return "RIPPLE_TIMELINE_UNAVAILABLE"
    if all("timeline_id" not in observation for observation in (project_before, snapshot, project_after)):
        return None
    try:
        before_id = snapshot_timeline_id(project_before)
        snapshot_id = snapshot_timeline_id(snapshot)
        after_id = snapshot_timeline_id(project_after)
    except ValueError:
        return "RIPPLE_TIMELINE_UNAVAILABLE"
    if None in (before_id, snapshot_id, after_id):
        return "RIPPLE_TIMELINE_UNAVAILABLE"
    if before_id != snapshot_id or after_id != snapshot_id:
        return "RIPPLE_TIMELINE_CHANGED"
    return None


class RippleEvidenceStore:
    TTL_SECONDS = 600
    MAX_RECORDS = 8
    MAX_BYTES = 2_000_000

    def __init__(self, *, clock=None):
        self._clock = clock or time.monotonic
        self._records = OrderedDict()

    def _prune(self):
        now = self._clock()
        for key, record in list(self._records.items()):
            if now - record.created >= self.TTL_SECONDS:
                del self._records[key]

    def capture(self, before, *, project_info, start_frame, end_frame, layers,
                expected_revisions):
        """Capture a validated *host-returned* snapshot after successful preflight.

        Call without awaiting between host preflight and capture. This stores
        immutable JSON bytes, never a reference to a mutable caller dictionary.
        """
        identity = project_identity(project_info)
        video_settings = tuple(_project_video_settings(project_info).items())
        if _inventory(before) is None:
            raise ValueError("complete host inventory with count/items is required")
        timeline_id = snapshot_timeline_id(before)
        parameters = dict(start_frame=start_frame, end_frame=end_frame,
                          layers=layers, expected_revisions=expected_revisions)
        try:
            before_json = json.dumps(before, sort_keys=True, ensure_ascii=False,
                                     separators=(",", ":"), allow_nan=False).encode("utf-8")
            parameters_json = json.dumps(parameters, sort_keys=True, ensure_ascii=False,
                                         separators=(",", ":"), allow_nan=False).encode("utf-8")
        except (ValueError, TypeError, OverflowError, UnicodeError, RecursionError) as exc:
            raise ValueError("host inventory is not safe JSON evidence") from exc
        if len(before_json) > self.MAX_BYTES or len(parameters_json) > self.MAX_BYTES:
            raise ValueError("host inventory or plan parameters exceed evidence limit")
        self._prune()
        while len(self._records) >= self.MAX_RECORDS:
            self._records.popitem(last=False)
        token = secrets.token_urlsafe(24)
        digest = hashlib.sha256(before_json).hexdigest()
        self._records[token] = RippleEvidence(self._clock(), before_json,
                                               parameters_json, digest, identity, timeline_id, video_settings)
        return {"plan_id": token, "before_sha256": digest,
                "project_identity_checked": True,
                "timeline_identity_captured": timeline_id is not None,
                "project_video_settings_captured": dict(video_settings),
                "evidence_source": "server_captured_host_inventory",
                "evidence_expires_in_seconds": self.TTL_SECONDS}

    def lookup(self, plan_id):
        self._prune()
        if not isinstance(plan_id, str) or len(plan_id) > 128:
            return None
        return self._records.get(plan_id)

    def verify(self, record, after, *, project_info):
        if self._clock() - record.created >= self.TTL_SECONDS:
            return {"success": False, "passed": False,
                    "error_code": "RIPPLE_EVIDENCE_EXPIRED"}
        try:
            identity = project_identity(project_info)
        except ValueError:
            return {"success": False, "passed": False,
                    "error_code": "RIPPLE_PROJECT_UNAVAILABLE"}
        if identity != record.project_path:
            return {"success": False, "passed": False,
                    "error_code": "RIPPLE_PROJECT_CHANGED"}
        settings_error = check_captured_video_settings(project_info, record.video_settings)
        if settings_error is not None:
            return settings_error
        before = json.loads(record.before_json)
        params = json.loads(record.parameters_json)
        result = verify_ripple_result(before, after, **params)
        result["evidence_source"] = "server_captured_host_inventory"
        result["project_identity_checked"] = True
        result["project_video_settings_checked"] = dict(record.video_settings)
        result["before_sha256"] = record.sha256
        result["atomicity_verified"] = False
        return result
