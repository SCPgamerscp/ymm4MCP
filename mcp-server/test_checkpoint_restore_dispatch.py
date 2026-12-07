"""MCP backup restoration must never fall through to item rollback."""

import unittest
from unittest.mock import AsyncMock, call, patch
from urllib.parse import quote

import httpx

import server


CHECKPOINT = "cp_12345678"
ROLLBACK = {"action": "control", "sub_action": "rollback", "checkpoint_id": CHECKPOINT}
RESTORE = {**ROLLBACK, "restore_backup": True, "confirm_restore_backup": True}
RESTORED = {
    "success": True,
    "action": "restore_backup",
    "checkpoint_id": CHECKPOINT,
    "backup_path": "C:/checkpoints/cp_12345678.ymmp",
    "backup_sha256": "A" * 64,
    "backup_bytes": 128,
    "original_project_path": "C:/projects/original.ymmp",
}
OPENED = {"success": True, "projectPath": "C:/CHECKPOINTS/cp_12345678.ymmp", "isSaved": True}
BACKUP_FILE = {"success": True, "exists": True, "path": OPENED["projectPath"], "bytes": 128}
BACKUP_QUERY = f"/media/info?path={quote(RESTORED['backup_path'], safe='')}"
VERIFIED_MODIFIED = "2026-12-05T05:00:00.0000000Z"


class CheckpointRestoreDispatchTests(unittest.IsolatedAsyncioTestCase):
    async def test_confirmed_restore_uses_only_the_restore_endpoint(self):
        for file_info, opened in (
            (BACKUP_FILE, OPENED),
            ({**BACKUP_FILE, "last_write_utc": "2026-12-05T05:00:00.0000000Z"},
             {**OPENED, "timeline_id": "timeline:" + "a" * 32}),
        ):
            with (
                self.subTest(file_info=file_info),
                patch.object(server, "ymm4_post", AsyncMock(return_value=RESTORED)) as post,
                patch.object(server, "ymm4_get",
                             AsyncMock(side_effect=[file_info, opened, file_info, opened])) as get,
            ):
                self.assertEqual(await server.dispatch(RESTORE), RESTORED)
            post.assert_awaited_once_with("/edits/restore-backup", {
                "checkpoint_id": CHECKPOINT, "confirm_restore_backup": True})
            self.assertEqual(get.await_args_list, [
                call(BACKUP_QUERY), call("/project"), call(BACKUP_QUERY), call("/project")])

    async def test_success_receipt_does_not_certify_a_different_or_unverified_open_project(self):
        for state in (
            {**OPENED, "projectPath": RESTORED["original_project_path"]},
            {**OPENED, "isSaved": False},
            {**OPENED, "isSaved": 1},
            {**OPENED, "hasUnsavedChanges": True},
            {**OPENED, "hasUnsavedChanges": None},
            {**OPENED, "error_code": "UNAVAILABLE"},
            {**OPENED, "outcome_unknown": True},
            None,
            httpx.ReadTimeout("project readback timed out"),
            ValueError("invalid project JSON"),
        ):
            with self.subTest(state=state):
                with (
                    patch.object(server, "ymm4_post", AsyncMock(return_value=RESTORED)) as post,
                    patch.object(server, "ymm4_get", AsyncMock(side_effect=[BACKUP_FILE, state])) as get,
                ):
                    result = await server.dispatch(RESTORE)
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], "RESTORE_OUTCOME_UNKNOWN")
                self.assertIs(result["outcome_unknown"], True)
                self.assertEqual(result["backup_path"], RESTORED["backup_path"])
                post.assert_awaited_once_with("/edits/restore-backup", {
                    "checkpoint_id": CHECKPOINT, "confirm_restore_backup": True})
                self.assertEqual(get.await_args_list, [call(BACKUP_QUERY), call("/project")])

    async def test_saved_project_cannot_certify_a_missing_or_changed_backup_file(self):
        for state in (
            {**BACKUP_FILE, "exists": False}, {**BACKUP_FILE, "bytes": 0},
            {**BACKUP_FILE, "bytes": 127}, {**BACKUP_FILE, "bytes": 128.0},
            {**BACKUP_FILE, "path": RESTORED["original_project_path"]},
            {**BACKUP_FILE, "outcome_unknown": True}, httpx.ReadTimeout("backup stat timed out"),
        ):
            async def get_reply(path):
                if path == "/project":
                    return OPENED
                self.assertEqual(path, BACKUP_QUERY)
                if isinstance(state, Exception):
                    raise state
                return state

            with (self.subTest(state=state),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=RESTORED)) as post,
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=get_reply)) as get):
                result = await server.dispatch(RESTORE)
                self.assertEqual(result.get("error_code"), "RESTORE_OUTCOME_UNKNOWN")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["backup_path"], RESTORED["backup_path"])
                get.assert_awaited_once_with(BACKUP_QUERY)
                post.assert_awaited_once()

    async def test_backup_recheck_rejects_a_change_during_project_readback(self):
        original = {**BACKUP_FILE, "last_write_utc": "2026-12-05T05:00:00.0000000Z"}
        for final in (
            {**original, "exists": False},
            {**original, "bytes": 129},
            {**original, "last_write_utc": "2026-12-05T05:00:01.0000000Z"},
            BACKUP_FILE,
            httpx.ReadTimeout("final backup readback timed out"),
        ):
            with (self.subTest(final=final),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=RESTORED)) as post,
                  patch.object(server, "ymm4_get",
                               AsyncMock(side_effect=[original, OPENED, final])) as get):
                result = await server.dispatch(RESTORE)
                self.assertEqual(result.get("error_code"), "RESTORE_OUTCOME_UNKNOWN")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["check"], "backup_file")
                post.assert_awaited_once()
                self.assertEqual(get.await_args_list, [
                    call(BACKUP_QUERY), call("/project"), call(BACKUP_QUERY)])

    async def test_restore_matches_the_timestamp_of_the_native_verified_backup(self):
        receipt = {**RESTORED, "backup_last_write_utc": VERIFIED_MODIFIED}
        for fields, verified in (
            ({"last_write_utc": VERIFIED_MODIFIED}, True),
            ({"last_write_utc": "2026-12-05T05:00:00.0000001Z"}, False),
            ({"last_write_utc": None}, False),
            ({}, False),
        ):
            observed = {**BACKUP_FILE, **fields}
            with (self.subTest(fields=fields),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post,
                  patch.object(server, "ymm4_get", AsyncMock(
                      side_effect=[observed, OPENED, observed, OPENED])) as get):
                result = await server.dispatch(RESTORE)
                self.assertIs(result["success"], verified, result)
                if verified:
                    self.assertEqual(result, receipt)
                    self.assertEqual(get.await_count, 4)
                else:
                    self.assertEqual(result["error_code"], "RESTORE_OUTCOME_UNKNOWN")
                    self.assertEqual(result["check"], "backup_file")
                    get.assert_awaited_once_with(BACKUP_QUERY)
                post.assert_awaited_once()

    async def test_restore_rejects_invalid_native_and_legacy_backup_timestamps(self):
        for invalid in (None, "no timestamp", "2026-02-30T05:00:00.0000000Z"):
            with (self.subTest(invalid=invalid),
                  patch.object(server, "ymm4_post", AsyncMock(return_value={
                      **RESTORED, "backup_last_write_utc": invalid})),
                  patch.object(server, "ymm4_get", new_callable=AsyncMock) as get):
                result = await server.dispatch(RESTORE)
                self.assertEqual(result.get("error_code"), "RESTORE_OUTCOME_UNKNOWN", result)
                get.assert_not_awaited()
            with (self.subTest(invalid=invalid, legacy=True),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=RESTORED)),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {**BACKUP_FILE, "last_write_utc": invalid}, OPENED,
                      {**BACKUP_FILE, "last_write_utc": invalid}, OPENED])) as get):
                result = await server.dispatch(RESTORE)
                self.assertEqual(result.get("error_code"), "RESTORE_OUTCOME_UNKNOWN", result)
                get.assert_awaited_once_with(BACKUP_QUERY)

    async def test_restore_rechecks_active_project_after_last_backup_observation(self):
        opened = {**OPENED, "timeline_id": "timeline:" + "a" * 32}
        for after in (
            {**opened, "projectPath": RESTORED["original_project_path"]},
            {**opened, "hasUnsavedChanges": True},
            {**opened, "timeline_id": "timeline:" + "b" * 32},
            {**opened, "timeline_id": None},
            OPENED,
            httpx.ReadTimeout("last project read timed out"),
        ):
            with (self.subTest(after=after),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=RESTORED)) as post,
                  patch.object(server, "ymm4_get", AsyncMock(
                      side_effect=[BACKUP_FILE, opened, BACKUP_FILE, after])) as get):
                result = await server.dispatch(RESTORE)
                self.assertEqual(result.get("error_code"), "RESTORE_OUTCOME_UNKNOWN")
                self.assertIs(result["outcome_unknown"], True)
                self.assertEqual(result["backup_path"], RESTORED["backup_path"])
                post.assert_awaited_once()
                self.assertEqual(get.await_args_list, [
                    call(BACKUP_QUERY), call("/project"), call(BACKUP_QUERY), call("/project")])

    async def test_unconfirmed_or_invalid_restore_sends_no_edit(self):
        with patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            unconfirmed = await server.dispatch({**ROLLBACK, "restore_backup": True})
            self.assertEqual(unconfirmed["error_code"], "RESTORE_CONFIRMATION_REQUIRED")
            for invalid in ({"confirm_restore_backup": True},
                            {"restore_backup": "true", "confirm_restore_backup": True},
                            {"restore_backup": True, "confirm_restore_backup": 1}):
                with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                    await server.dispatch({**ROLLBACK, **invalid})
        post.assert_not_awaited()

    async def test_old_plugin_does_not_fall_back_to_item_deletion(self):
        unsupported = {"success": False, "error_code": "NOT_FOUND", "outcome_unknown": False}
        with patch.object(server, "ymm4_post", AsyncMock(return_value=unsupported)) as post:
            result = await server.dispatch(RESTORE)
        self.assertEqual(result["error_code"], "CHECKPOINT_RESTORE_UNAVAILABLE")
        post.assert_awaited_once_with("/edits/restore-backup", {
            "checkpoint_id": CHECKPOINT, "confirm_restore_backup": True})

    async def test_http_rejections_distinguish_unavailable_busy_and_unknown(self):
        route = "/api/edits/restore-backup"
        busy = {"success": False, "error_code": "EDIT_BUSY", "error": "別の操作が進行中です",
                "retryable": False, "outcome_unknown": False}
        cases = (
            (404, {"error": "Not Found", "path": route}, "CHECKPOINT_RESTORE_UNAVAILABLE"),
            (404, {"error": "Not Found", "path": "/api/edits/rollback"}, "RESTORE_OUTCOME_UNKNOWN"),
            (500, {"error": "Not Found", "path": route}, "RESTORE_OUTCOME_UNKNOWN"),
            (409, busy, "EDIT_BUSY"),
            (409, {**busy, "error_code": "INTERNAL_ERROR"}, "RESTORE_OUTCOME_UNKNOWN"),
            (409, {**busy, "outcome_unknown": True}, "RESTORE_OUTCOME_UNKNOWN"),
            (409, {**busy, "checkpoint_id": "cp_00000000"}, "RESTORE_OUTCOME_UNKNOWN"),
            (500, busy, "RESTORE_OUTCOME_UNKNOWN"),
        )
        for status, body, expected in cases:
            with self.subTest(status=status, body=body):
                requests = []

                def respond(request):
                    requests.append((request.method, request.url.path))
                    return httpx.Response(status, json=body)

                async with httpx.AsyncClient(transport=httpx.MockTransport(respond)) as client:
                    with (
                        patch.object(server, "_get_http_client", return_value=client),
                        patch.object(server, "connection_settings",
                                     return_value=("http://127.0.0.1:8765/api", {})),
                    ):
                        result = await server.dispatch(RESTORE)
                self.assertEqual(result["error_code"], expected)
                self.assertEqual(result.get("outcome_unknown", False),
                                 expected == "RESTORE_OUTCOME_UNKNOWN")
                self.assertEqual(result["checkpoint_id"], CHECKPOINT)
                self.assertEqual(requests, [("POST", route)])

    async def test_restore_failures_cannot_hide_unknown_or_mismatched_results(self):
        for receipt in (
            {"success": False, "error_code": "RESTORE_OUTCOME_UNKNOWN"},
            {"success": False, "error_code": "NOT_FOUND"},
            {"success": False, "error_code": "UNSAVED_CHANGES", "checkpoint_id": CHECKPOINT},
            {"success": False, "error_code": "RESTORE_OUTCOME_UNKNOWN", "outcome_unknown": False},
            {"success": False, "error_code": "UNSAVED_CHANGES", "checkpoint_id": "cp_00000000"},
            {"success": False, "error_code": "RESTORE_OUTCOME_UNKNOWN",
             "outcome_unknown": True, "checkpoint_id": "cp_00000000"},
        ):
            with self.subTest(receipt=receipt), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post, \
                 patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
                result = await server.dispatch(RESTORE)
                self.assertEqual(result["error_code"], "RESTORE_OUTCOME_UNKNOWN")
                self.assertIs(result["outcome_unknown"], True)
                self.assertEqual(result["checkpoint_id"], CHECKPOINT)
                post.assert_awaited_once()
                get.assert_not_awaited()

    async def test_structured_restore_failure_is_preserved(self):
        for code in ("UNSAVED_CHANGES", "CHECKPOINT_BACKUP_UNAVAILABLE", "RESTORE_OUTCOME_UNKNOWN"):
            rejected = {"success": False, "error_code": code,
                        "outcome_unknown": code == "RESTORE_OUTCOME_UNKNOWN"}
            with self.subTest(code=code), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=rejected)):
                self.assertEqual(await server.dispatch(RESTORE), rejected)

    async def test_partial_or_mismatched_receipt_does_not_report_success(self):
        for reply in (None, {"success": True, "removed": 3},
                      {**RESTORED, "checkpoint_id": "cp_00000000"},
                      {**RESTORED, "backup_sha256": "abc"},
                      {**RESTORED, "backup_bytes": None},
                      {**RESTORED, "backup_bytes": True},
                      {**RESTORED, "backup_bytes": 0},
                      {**RESTORED, "backup_path": "C:/PROJECTS/original.ymmp"},
                      {**RESTORED, "backup_path": "C:/checkpoints/cp_00000000.ymmp"},
                      {**RESTORED, "backup_path": "/checkpoints/CP_12345678.ymmp"}):
            with self.subTest(reply=reply), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=reply)) as post, \
                 patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
                result = await server.dispatch(RESTORE)
            self.assertEqual(result["error_code"], "RESTORE_OUTCOME_UNKNOWN")
            self.assertTrue(result["outcome_unknown"])
            post.assert_awaited_once()
            get.assert_not_awaited()

    async def test_backup_filename_accepts_windows_case_aliases(self):
        receipt = {**RESTORED, "backup_path": "c:\\CHECKPOINTS\\CP_12345678.YMMP"}
        with (patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)),
              patch.object(server, "ymm4_get", AsyncMock(
                  side_effect=[BACKUP_FILE, OPENED, BACKUP_FILE, OPENED]))):
            self.assertEqual(await server.dispatch(RESTORE), receipt)

    async def test_indeterminate_failure_cannot_claim_the_restore_route_is_unavailable(self):
        for flag in (True, None, 0, "false"):
            receipt = {"success": False, "error_code": "NOT_FOUND", "outcome_unknown": flag}
            with self.subTest(flag=flag), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post:
                result = await server.dispatch(RESTORE)
                self.assertEqual(result["error_code"], "RESTORE_OUTCOME_UNKNOWN")
                self.assertIs(result["outcome_unknown"], True)
                post.assert_awaited_once()

    async def test_only_explicit_false_outcome_unknown_can_confirm_restore(self):
        for flag in (True, None, 0, "false", False):
            receipt = {**RESTORED, "outcome_unknown": flag}
            with (
                self.subTest(flag=flag),
                patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post,
                patch.object(server, "ymm4_get", AsyncMock(
                    side_effect=[BACKUP_FILE, OPENED, BACKUP_FILE, OPENED])) as get,
            ):
                result = await server.dispatch(RESTORE)
                if flag is False:
                    self.assertEqual(result, receipt)
                    self.assertEqual(get.await_args_list, [
                        call(BACKUP_QUERY), call("/project"), call(BACKUP_QUERY), call("/project")])
                else:
                    self.assertIs(result["success"], False)
                    self.assertEqual(result["error_code"], "RESTORE_OUTCOME_UNKNOWN")
                    get.assert_not_awaited()
            post.assert_awaited_once()

    async def test_restore_timeout_is_indeterminate_and_is_not_retried(self):
        with patch.object(server, "ymm4_post",
                          AsyncMock(side_effect=httpx.ReadTimeout("editing host timed out"))) as post:
            result = await server.dispatch(RESTORE)
        self.assertEqual(result["error_code"], "RESTORE_OUTCOME_UNKNOWN")
        self.assertTrue(result["outcome_unknown"])
        post.assert_awaited_once()
