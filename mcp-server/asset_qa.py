"""Turn read-only host asset checks into an explicit final QA criterion."""

import ntpath
import posixpath
import re
import unicodedata
from urllib.parse import quote

import httpx

import scene_media
from jobs import is_absolute_media_path

MAX_ITEM_ID_LENGTH = 256
MAX_POSIX_PATH_LENGTH = 4096
MAX_WINDOWS_PATH_LENGTH = 32767
MAX_PATH_COMPONENT_LENGTH = 255

# Windows device names are aliases even when an extension is appended.
_RESERVED_WINDOWS_NAME = re.compile(
    r"(?i)^(?:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|COM[1-9¹²³]|LPT[1-9¹²³])(?:\..*)?$"
)
_INVALID_WINDOWS_CHARS = re.compile(r'[<>"|?*]')

# Reject invisible control/format characters that can disguise QA identities.
_BIDI_CONTROLS = frozenset("\u061c\u200e\u200f\u202a\u202b\u202c\u202d\u202e\u2066\u2067\u2068\u2069")


def _unsafe_controls(value: str) -> bool:
    return any(ord(char) < 32 or 0x7f <= ord(char) <= 0x9f
               or 0xd800 <= ord(char) <= 0xdfff
               or unicodedata.category(char) == "Cf"
               or char in _BIDI_CONTROLS for char in value)


def _path_too_long(path: str) -> bool:
    """Use native path code units, not Python's Unicode character count."""
    if ntpath.splitdrive(path)[0]:
        return len(path.encode("utf-16-le")) // 2 > MAX_WINDOWS_PATH_LENGTH
    return len(path.encode("utf-8")) > MAX_POSIX_PATH_LENGTH


def _oversized_path_component(path: str) -> bool:
    """Check per-component filesystem limits in native encoded units."""
    if ntpath.splitdrive(path)[0]:
        parts = re.split(r"[\\/]", path)
        return any(len(part.encode("utf-16-le")) // 2 > MAX_PATH_COMPONENT_LENGTH
                   for part in parts if part)
    return any(len(part.encode("utf-8")) > MAX_PATH_COMPONENT_LENGTH
               for part in path.split("/") if part)


def _invalid_windows_component(part: str) -> bool:
    return (not part or part in (".", "..") or part.endswith((".", " "))
            or _INVALID_WINDOWS_CHARS.search(part) is not None
            or _RESERVED_WINDOWS_NAME.fullmatch(part) is not None
            or _unsafe_controls(part) or ":" in part)


def _valid_item_id(value: object) -> bool:
    # Whitespace-padded IDs are ambiguous aliases, not distinct timeline items.
    return (isinstance(value, str) and 0 < len(value) <= MAX_ITEM_ID_LENGTH
            and value.strip() == value
            and unicodedata.normalize("NFC", value) == value
            and not _unsafe_controls(value))


def _ambiguous_windows_path(path: str) -> bool:
    """Reject Win32 aliases, device namespaces, and invalid file components."""
    # Extended-length and Win32 device paths bypass normal filename rules.
    if path.startswith(("\\\\?\\", "\\\\.\\", "//?/", "//./")):
        return True
    drive, tail = ntpath.splitdrive(path)
    if not drive:
        return False  # POSIX filenames can legally contain Windows punctuation.
    if not tail:
        return True  # A UNC share root is not a media file.
    # ntpath.splitdrive strips UNC server/share components from the tail.
    # Validate those components, not only the final file path.
    if drive.startswith(("\\\\", "//")):
        share_parts = re.split(r"[\\/]", drive[2:])
        if len(share_parts) != 2 or any(
                _invalid_windows_component(part) for part in share_parts):
            return True
    elif not re.fullmatch(r"[A-Za-z]:", drive):
        return True
    # Keep empty segments rather than normalizing them away.
    parts = re.split(r"[\\/]", tail)
    return any(_invalid_windows_component(part) for part in parts[1:])


def _ambiguous_posix_path(path: str) -> bool:
    """Do not accept alternate spellings of the same POSIX media file."""
    if ntpath.splitdrive(path)[0] or not path.startswith("/"):
        return False
    # A single initial slash is expected. Empty interior components and
    # dot segments are aliases of other paths; ordinary punctuation is fine.
    parts = path.split("/")
    return any(part in ("", ".", "..") for part in parts[1:])


def _valid_source_path(path: object) -> bool:
    return (isinstance(path, str) and is_absolute_media_path(path) and path.strip() == path
            and not _unsafe_controls(path) and not _path_too_long(path)
            and not _oversized_path_component(path) and not path.endswith("/")
            and not (ntpath.splitdrive(path)[0] and path.endswith("\\"))
            and not (_ambiguous_windows_path(path) or _ambiguous_posix_path(path)))


def source_path_key(path: str) -> str:
    """Match Windows path aliases without folding distinct POSIX paths."""
    if ntpath.splitdrive(path)[0]:
        return ntpath.normcase(ntpath.normpath(path))
    return posixpath.normpath(path)


def inventory_error(snapshot: object, *, require_receipt: bool = False) -> dict | None:
    if (not isinstance(snapshot, dict) or
            ("success" in snapshot and snapshot["success"] is not True) or
            (require_receipt and "success" not in snapshot and "count" not in snapshot) or
            "error" in snapshot or "error_code" in snapshot or
            snapshot.get("outcome_unknown", False) is not False or
            not isinstance(snapshot.get("items"), list)):
        return {"success": False, "error_code": "ITEMS_UNAVAILABLE", "details": snapshot}
    items = snapshot["items"]
    if "count" in snapshot:
        count = snapshot["count"]
        if type(count) is not int or count != len(items):
            return {"success": False, "error_code": "ITEMS_INVENTORY_INCOMPLETE",
                    "reported_count": count, "observed_count": len(items)}
    seen_ids = set()
    for item in items:
        if not isinstance(item, dict):
            return {"success": False, "error_code": "ITEMS_UNAVAILABLE"}
        item_id = item.get("item_id")
        if _valid_item_id(item_id):
            if item_id in seen_ids:
                return {"success": False, "error_code": "ITEM_ID_AMBIGUOUS", "item_id": item_id}
            seen_ids.add(item_id)
    return None


async def inspect_timeline_assets(snapshot: object, get) -> dict:
    problem = inventory_error(snapshot, require_receipt=True)
    if problem is not None:
        return problem
    sources = {}
    unknown = []
    for index, item in enumerate(snapshot["items"]):
        kind = item.get("type")
        if not scene_media._safe_item_type(kind):
            return {"success": False, "error_code": "ASSET_ITEM_TYPE_UNAVAILABLE", "index": index}
        classifiable = scene_media.is_valid_item_type_name(kind)
        if classifiable and not scene_media.is_known_item_type(kind, ("videoitem", "audioitem", "imageitem")):
            continue
        item_id = item.get("item_id")
        if not _valid_item_id(item_id):
            return {"success": False, "error_code": "ASSET_ITEM_ID_UNAVAILABLE", "index": index}
        path = item.get("source_path")
        # A readable custom type may still use media. Keep checking the known
        # sources and leave this item's contribution to the report unverified.
        if not classifiable or not _valid_source_path(path):
            unknown.append(item_id)
            continue
        sources.setdefault(source_path_key(path),
                           {"path": path, "item_ids": []})["item_ids"].append(item_id)
    if len(sources) > 100:
        return {"success": False, "error_code": "ASSET_CHECK_LIMIT_EXCEEDED", "count": len(sources)}
    missing = []
    unchecked = []
    for source_key, source in sources.items():
        path = source["path"]
        try:
            info = await get(f"/media/info?path={quote(path, safe='')}")
        except (httpx.HTTPError, ValueError):
            info = None
        reported_path = info.get("path") if isinstance(info, dict) else None
        if (not isinstance(info, dict) or info.get("success") is not True or
                "error" in info or "error_code" in info or
                info.get("outcome_unknown", False) is not False or
                type(info.get("exists")) is not bool or
                not _valid_source_path(reported_path) or
                source_path_key(reported_path) != source_key):
            unchecked.append(source)
        elif not info["exists"]:
            missing.append(source)
    return {"success": True, "complete": not unknown and not unchecked,
            "checked_count": len(sources) - len(unchecked), "missing": missing,
            "unknown_source_item_ids": unknown, "unchecked": unchecked}


def report(availability: dict) -> dict:
    if (not isinstance(availability, dict) or availability.get("success") is not True or
            "error" in availability or "error_code" in availability):
        raise ValueError("asset availability check failed")
    missing = availability.get("missing")
    unknown = availability.get("unknown_source_item_ids")
    unchecked = availability.get("unchecked")
    if not all(isinstance(value, list) for value in (missing, unknown, unchecked)):
        raise ValueError("asset availability report is incomplete")
    complete = availability.get("complete")
    count = availability.get("checked_count")
    if not isinstance(complete, bool) or complete != (not unknown and not unchecked):
        raise ValueError("asset availability completeness is inconsistent")
    # The producer checks at most 100 distinct source paths. Reject a
    # contradictory count rather than certifying an impossible host snapshot.
    if type(count) is not int or not 0 <= count <= 100:
        raise ValueError("checked_count must be an integer in 0..100")
    if count + len(unchecked) > 100:
        raise ValueError("asset source count exceeds the host check limit")

    # Host paths are grouped by canonical Windows path: a source cannot be
    # both missing and unchecked, and an item cannot have multiple statuses.
    # Reject contradictory snapshots instead of reporting a misleading QA result.
    seen_paths = set()
    seen_item_ids = set()
    for item_id in unknown:
        if not _valid_item_id(item_id) or item_id in seen_item_ids:
            raise ValueError("unknown source item IDs must be unique valid strings")
        seen_item_ids.add(item_id)

    for source in [*missing, *unchecked]:
        if not isinstance(source, dict) or not _valid_source_path(source.get("path")):
            raise ValueError("asset source entries require a valid path")
        item_ids = source.get("item_ids")
        if not isinstance(item_ids, list) or not item_ids:
            raise ValueError("asset source entries require item IDs")
        canonical_path = source_path_key(source["path"])
        if canonical_path in seen_paths:
            raise ValueError("asset source path appears in multiple states")
        seen_paths.add(canonical_path)
        for item_id in item_ids:
            if not _valid_item_id(item_id) or item_id in seen_item_ids:
                raise ValueError("asset item IDs must be unique valid strings")
            seen_item_ids.add(item_id)

    if len(missing) > count:
        raise ValueError("missing asset count exceeds checked_count")

    issues = []
    for source in missing:
        issues.append({"code": "ASSET_MISSING", "severity": "error", "path": source["path"],
                       "item_ids": list(source["item_ids"])})
    if unknown:
        issues.append({"code": "ASSET_SOURCE_UNKNOWN", "severity": "error", "item_ids": list(unknown)})
    for source in unchecked:
        issues.append({"code": "ASSET_CHECK_UNAVAILABLE", "severity": "error", "path": source["path"],
                       "item_ids": list(source["item_ids"])})
    if not complete and not issues:
        raise ValueError("incomplete asset check has no explanation")
    return {"success": True, "passed": not issues, "issues": issues,
            "checked_count": count}
