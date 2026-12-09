"""Template creation must guard source and destination before opening YMM4 projects."""
import unittest
from unittest.mock import AsyncMock, patch
from urllib.parse import quote

import server


ARGS = {"action": "create_from_template", "template_path": "C:/projects/template.ymmp",
        "path": "C:/projects/new.ymmp"}
CAPABILITIES = {"success": True, "features": {
    "guarded_template_open": True, "guarded_template_save": True,
    "guarded_template_video_settings": True,
    "guarded_template_file_state": True,
    "guarded_template_save_file_state": True,
}}
SAVED_PROJECT = {"success": True, "isSaved": True, "projectPath": "C:/projects/old.ymmp"}


SOURCE_FILE = {"bytes": 512, "last_write_utc": "2026-12-02T14:00:00.1234567Z"}
TEMPLATE_FOUND = {"success": True, "exists": True, "path": ARGS["template_path"], **SOURCE_FILE}
DESTINATION_AVAILABLE = {"success": True, "exists": False, "path": ARGS["path"],
                         "save_destination_available": True}
OPENED = {"success": True, "action": "open", "path": r"c:\PROJECTS\template.ymmp"}
SAVED = {"success": True, "action": "save-as", "path": r"c:\PROJECTS\new.ymmp"}
VIDEO_SETTINGS = {"fps": 60, "width": 1920, "height": 1080}


class TemplateProjectTests(unittest.IsolatedAsyncioTestCase):
    async def test_saved_video_settings_match_the_opened_template(self):
        source = {"success": True, "isSaved": True, "projectPath": ARGS["template_path"],
                  **VIDEO_SETTINGS}
        saved = {"success": True, "isSaved": True, "projectPath": ARGS["path"], **VIDEO_SETTINGS}
        written = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}
        for final, mismatches in (
                (saved, []),
                ({**saved, "fps": 30}, ["fps"]),
                ({**saved, "width": 1280, "height": 720}, ["width", "height"]),
                ({**saved, "fps": 60.0}, ["fps"]),
                ({**saved, "height": None}, ["height"])):
            with (self.subTest(final=final),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                      source, saved, written, saved, written, final])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post):
                result = await server.dispatch(ARGS)
                self.assertEqual(post.await_count, 2)
                if mismatches:
                    self.assertEqual(result["error_code"], "TEMPLATE_VERIFY_FAILED")
                    self.assertEqual(result["mismatched_fields"], mismatches)
                    self.assertTrue(result["outcome_unknown"])
                else:
                    self.assertEqual(result["verified_video_settings"], VIDEO_SETTINGS)
                    self.assertTrue(result["verified"])

    async def test_invalid_video_settings_stop_before_saving_the_template(self):
        source = {"success": True, "isSaved": True, "projectPath": ARGS["template_path"], "fps": True}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES, source])),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post):
            result = await server.dispatch(ARGS)
        self.assertEqual(result["error_code"], "TEMPLATE_SOURCE_SETTINGS_UNVERIFIED")
        self.assertEqual(result["field"], "fps")
        self.assertEqual(post.await_count, 1)

    async def test_changed_video_settings_stop_the_native_save_at_the_same_path(self):
        source = {**SAVED_PROJECT, "projectPath": ARGS["template_path"], **VIDEO_SETTINGS}
        changed = {**VIDEO_SETTINGS, "fps": 30}
        destination = {**SAVED_PROJECT, "projectPath": ARGS["path"], **changed}
        writes = []

        async def post(path, body):
            if path == "/project/open-template":
                return OPENED
            expected = body.get("expected_template_video_settings")
            if expected is not None and expected != changed:
                return {"success": False, "error_code": "TEMPLATE_SOURCE_SETTINGS_CHANGED"}
            writes.append(body["path"])
            return SAVED

        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                  source, destination])),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=post)) as sender):
            result = await server.dispatch(ARGS)
        self.assertEqual(writes, [])
        self.assertEqual(result["error_code"], "TEMPLATE_SOURCE_SETTINGS_CHANGED")
        self.assertEqual(sender.await_args.args, ("/project/save-template-as", {
            "path": ARGS["path"], "expected_template_path": ARGS["template_path"],
            "expected_template_file": SOURCE_FILE,
            "expected_template_video_settings": VIDEO_SETTINGS,
        }))

    async def test_older_plugin_cannot_save_a_template_with_verified_settings(self):
        source = {**SAVED_PROJECT, "projectPath": ARGS["template_path"], **VIDEO_SETTINGS}
        capabilities = {"success": True, "features": {
            "guarded_template_open": True, "guarded_template_save": True,
            "guarded_template_file_state": True, "guarded_template_save_file_state": True}}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, capabilities, source])),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post):
            result = await server.dispatch(ARGS)
        self.assertEqual(post.await_count, 1)
        self.assertEqual(result["error_code"], "TEMPLATE_SOURCE_SETTINGS_GUARD_UNAVAILABLE")

    async def test_dry_run_only_reads_host_state(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                TEMPLATE_FOUND, DESTINATION_AVAILABLE,
                SAVED_PROJECT])) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({**ARGS, "dry_run": True})
        self.assertTrue(result["dry_run"])
        self.assertEqual(get.await_count, 3)
        self.assertEqual(get.await_args_list[1].args, (
            f"/media/info?path={quote(ARGS['path'], safe='')}&check_save_destination=true",))
        post.assert_not_awaited()

    async def test_incomplete_source_file_info_stops_before_open(self):
        for metadata in ({}, {**SOURCE_FILE, "bytes": 0}, {**SOURCE_FILE, "bytes": True},
                         {**SOURCE_FILE, "bytes": 1 << 63},
                         {**SOURCE_FILE, "last_write_utc": "2026-02-30T00:00:00.0000000Z"}):
            source = {"success": True, "exists": True, "path": ARGS["template_path"], **metadata}
            with (self.subTest(metadata=metadata),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      source, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES])),
                  patch.object(server, "ymm4_post", AsyncMock(return_value={
                      "success": False, "error_code": "FILE_NOT_FOUND"})) as post):
                result = await server.dispatch(ARGS)
                self.assertEqual(result.get("error_code"), "TEMPLATE_SOURCE_FILE_UNVERIFIED")
                post.assert_not_awaited()

    async def test_plugin_without_source_file_check_does_not_open(self):
        capabilities = {"success": True, "features": {
            **CAPABILITIES["features"], "guarded_template_file_state": False}}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, capabilities])),
              patch.object(server, "ymm4_post", AsyncMock(return_value={
                  "success": False, "error_code": "FILE_NOT_FOUND"})) as post):
            result = await server.dispatch(ARGS)
        self.assertEqual(result.get("error_code"), "TEMPLATE_SOURCE_FILE_GUARD_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_file_replaced_before_open_stops_without_saving(self):
        replaced = {**SOURCE_FILE, "last_write_utc": "2026-12-02T14:00:00.1234568Z"}

        async def post(path, body):
            if path == "/project/open-template" and body.get("expected_template_file") == SOURCE_FILE:
                self.assertNotEqual(body["expected_template_file"], replaced)
                return {"success": False, "error_code": "TEMPLATE_SOURCE_FILE_CHANGED"}
            return OPENED

        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                  {**SAVED_PROJECT, "projectPath": ARGS["template_path"]}])),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=post)) as sender):
            result = await server.dispatch(ARGS)
        self.assertEqual(result.get("error_code"), "TEMPLATE_SOURCE_FILE_CHANGED")
        sender.assert_awaited_once_with("/project/open-template", {
            "path": ARGS["template_path"], "expected_current_project_path": SAVED_PROJECT["projectPath"],
            "expected_template_file": SOURCE_FILE,
        })

    async def test_plugin_without_save_source_file_guard_does_not_open(self):
        features = dict(CAPABILITIES["features"])
        features.pop("guarded_template_save_file_state")
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT,
                  {"success": True, "features": features}])),
              patch.object(server, "ymm4_post", AsyncMock(return_value=OPENED)) as post):
            result = await server.dispatch(ARGS)
        self.assertEqual(result["error_code"], "TEMPLATE_SOURCE_FILE_SAVE_GUARD_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_file_replaced_after_open_stops_the_native_save_at_the_same_path(self):
        # YMM4 still shows the same template path and video settings, while
        # another process has replaced the file at that path.
        source = {**SAVED_PROJECT, "projectPath": ARGS["template_path"], **VIDEO_SETTINGS}
        destination = {**SAVED_PROJECT, "projectPath": ARGS["path"], **VIDEO_SETTINGS}
        written = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}
        replacement = {**SOURCE_FILE, "last_write_utc": "2026-12-02T14:00:00.1234568Z"}

        async def post(path, body):
            if path == "/project/open-template":
                return OPENED
            if body.get("expected_template_file", replacement) != replacement:
                return {"success": False, "error_code": "TEMPLATE_SOURCE_FILE_CHANGED"}
            return SAVED

        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES, source,
                  destination, written, destination, written, destination])) as get,
              patch.object(server, "ymm4_post", AsyncMock(side_effect=post)) as sender):
            result = await server.dispatch(ARGS)
        self.assertEqual(result.get("error_code"), "TEMPLATE_SOURCE_FILE_CHANGED")
        self.assertEqual(get.await_count, 5)
        self.assertEqual(sender.await_args.args, ("/project/save-template-as", {
            "path": ARGS["path"], "expected_template_path": ARGS["template_path"],
            "expected_template_file": SOURCE_FILE, "expected_template_video_settings": VIDEO_SETTINGS,
        }))

    async def test_open_save_as_then_verify(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {**TEMPLATE_FOUND, "path": "c:\\PROJECTS\\template.ymmp"},
                {**DESTINATION_AVAILABLE, "path": "c:\\PROJECTS\\new.ymmp"},
                SAVED_PROJECT, CAPABILITIES,
                {"success": True, "isSaved": True, "projectPath": "C:/projects/template.ymmp"},
                {"success": True, "isSaved": True, "projectPath": "c:\\projects\\new.ymmp"},
                {"success": True, "exists": True, "bytes": 123, "path": "c:\\projects\\new.ymmp",
                 "last_write_utc": "2026-12-02T15:00:00.0000000Z"},
                {"success": True, "isSaved": True, "projectPath": "c:\\projects\\new.ymmp"},
                {"success": True, "exists": True, "bytes": 123, "path": "c:\\projects\\new.ymmp",
                 "last_write_utc": "2026-12-02T15:00:00.0000000Z"},
                {"success": True, "isSaved": True, "projectPath": "c:\\projects\\new.ymmp"}])) as get, \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post:
            result = await server.dispatch(ARGS)
        self.assertTrue(result["verified"])
        self.assertEqual([call.args[0] for call in post.await_args_list],
                         ["/project/open-template", "/project/save-template-as"])
        self.assertEqual(post.await_args_list[0].args[1], {
            "path": ARGS["template_path"], "expected_current_project_path": SAVED_PROJECT["projectPath"],
            "expected_template_file": SOURCE_FILE})
        self.assertEqual(post.await_args_list[-1].args[1], {
            "path": ARGS["path"], "expected_template_path": ARGS["template_path"],
            "expected_template_file": SOURCE_FILE})
        target_info = f"/media/info?path={quote(ARGS['path'], safe='')}"
        self.assertEqual([call.args[0] for call in get.await_args_list[-5:]],
                         ["/project", target_info, "/project", target_info, "/project"])

    async def test_unconfirmed_write_receipt_stops_without_retry(self):
        for phase in ("OPEN", "SAVE"):
            for reply in (None, {}, {"success": 1},
                          {"success": False, "outcome_unknown": True},
                          {"success": True, "outcome_unknown": True},
                          {"success": True, "error_code": "PROJECT_UNAVAILABLE"}):
                reads = [TEMPLATE_FOUND, DESTINATION_AVAILABLE,
                         SAVED_PROJECT, CAPABILITIES,
                         {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
                         {"success": True, "isSaved": True, "projectPath": ARGS["path"]},
                         {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}]
                writes = [reply] if phase == "OPEN" else [OPENED, reply]
                with self.subTest(phase=phase, reply=reply), \
                     patch.object(server, "ymm4_get", AsyncMock(side_effect=reads)) as get, \
                     patch.object(server, "ymm4_post", AsyncMock(side_effect=writes)) as post:
                    result = await server.dispatch(ARGS)
                    self.assertEqual(result["error_code"], f"TEMPLATE_{phase}_OUTCOME_UNKNOWN")
                    self.assertTrue(result["outcome_unknown"])
                    self.assertEqual(get.await_count, 4 if phase == "OPEN" else 5)
                    self.assertEqual(post.await_count, len(writes))

    async def test_success_receipt_must_identify_the_action_and_path(self):
        for phase, expected in (("OPEN", OPENED), ("SAVE", SAVED)):
            replies = ({"success": True},
                       {**expected, "action": "another-operation"},
                       {**expected, "path": "C:/projects/unrelated.ymmp"},
                       {**expected, "path": "relative.ymmp"},
                       {**expected, "path": None})
            for reply in replies:
                reads = [TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                         {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
                         {"success": True, "isSaved": True, "projectPath": ARGS["path"]},
                         {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]},
                         {"success": True, "isSaved": True, "projectPath": ARGS["path"]}]
                writes = [reply, SAVED] if phase == "OPEN" else [OPENED, reply]
                with self.subTest(phase=phase, reply=reply), \
                     patch.object(server, "ymm4_get", AsyncMock(side_effect=reads)) as get, \
                     patch.object(server, "ymm4_post", AsyncMock(side_effect=writes)) as post:
                    result = await server.dispatch(ARGS)
                    self.assertEqual(result["error_code"], f"TEMPLATE_{phase}_OUTCOME_UNKNOWN")
                    self.assertTrue(result["outcome_unknown"])
                    self.assertEqual(get.await_count, 4 if phase == "OPEN" else 5)
                    self.assertEqual(post.await_count, 1 if phase == "OPEN" else 2)

    async def test_project_switch_during_destination_probe_is_not_verified(self):
        for changed in ({"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
                        {"success": True, "isSaved": False, "projectPath": ARGS["path"]}):
            with self.subTest(changed=changed), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                TEMPLATE_FOUND, DESTINATION_AVAILABLE,
                SAVED_PROJECT, CAPABILITIES,
                {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
                {"success": True, "isSaved": True, "projectPath": ARGS["path"]},
                {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}, changed,
            ])), patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post:
                result = await server.dispatch(ARGS)
                self.assertEqual(result["error_code"], "TEMPLATE_VERIFY_FAILED")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(post.await_count, 2)

    async def test_destination_readbacks_require_the_same_live_timeline(self):
        opened = {**SAVED_PROJECT, "projectPath": ARGS["template_path"]}
        saved = {**SAVED_PROJECT, "projectPath": ARGS["path"]}
        timeline = "timeline:" + "1" * 32
        active = {**saved, "timeline_id": timeline}
        written = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}
        for first, last, failed in (
                (saved, saved, False),
                (active, active, False),
                (active, {**saved, "timeline_id": "timeline:" + "2" * 32}, True),
                (active, saved, True),
                (saved, active, True),
                (active, {**saved, "timeline_id": None}, True),
                (active, {**active, "hasUnsavedChanges": True}, True)):
            with (self.subTest(first=first, last=last),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                      opened, first, written, first, written, last])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post):
                result = await server.dispatch(ARGS)
                self.assertEqual(post.await_count, 2)
                if failed:
                    self.assertEqual(result.get("error_code"), "TEMPLATE_VERIFY_FAILED", result)
                    self.assertTrue(result["outcome_unknown"])
                else:
                    self.assertTrue(result["verified"])

    async def test_saved_ui_state_requires_nonempty_file_at_the_destination(self):
        found = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}
        for receipt in ({"success": True, "exists": False, "path": ARGS["path"]},
                        {**found, "bytes": 0}, {**found, "bytes": True},
                        {**found, "path": ARGS["template_path"]},
                        {**found, "error_code": "FILE_UNAVAILABLE"}, None,
                        ValueError("Unreadable media response")):
            with self.subTest(receipt=receipt), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                TEMPLATE_FOUND, DESTINATION_AVAILABLE,
                SAVED_PROJECT, CAPABILITIES,
                {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
                {"success": True, "isSaved": True, "projectPath": ARGS["path"]}, receipt,
            ])) as get, patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post:
                result = await server.dispatch(ARGS)
                self.assertFalse(result["success"])
                expected = ("TEMPLATE_VERIFY_OUTCOME_UNKNOWN" if isinstance(receipt, ValueError)
                            else "TEMPLATE_VERIFY_FAILED")
                self.assertEqual(result["error_code"], expected)
                self.assertEqual(result["check"], "destination_file")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["destination_path"], ARGS["path"])
                self.assertNotIn("verified", result)
                self.assertEqual(get.await_count, 7)
                self.assertEqual(post.await_count, 2)

    async def test_destination_file_must_still_match_after_project_readback(self):
        found = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"],
                 "last_write_utc": "2026-12-02T15:00:00.0000000Z"}
        live_destination = {"success": True, "isSaved": True, "projectPath": ARGS["path"]}
        for receipt in (DESTINATION_AVAILABLE, {**found, "bytes": 124},
                        {**found, "last_write_utc": "2026-12-02T15:00:01.0000000Z"},
                        {key: value for key, value in found.items() if key != "last_write_utc"},
                        {**found, "last_write_utc": None},
                        ValueError("Unreadable final media response")):
            with self.subTest(receipt=receipt), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
                live_destination, found, live_destination, receipt,
            ])), patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post:
                result = await server.dispatch(ARGS)
                self.assertFalse(result["success"])
                expected = ("TEMPLATE_VERIFY_OUTCOME_UNKNOWN" if isinstance(receipt, ValueError)
                            else "TEMPLATE_VERIFY_FAILED")
                self.assertEqual(result["error_code"], expected)
                self.assertEqual(result["check"], "destination_file")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(post.await_count, 2)

    async def test_readback_must_match_the_destination_observed_by_native_save(self):
        metadata = {"bytes": 123, "last_write_utc": "2026-12-02T15:00:00.0000001Z"}
        native = {**SAVED, "saved_file": metadata}
        written = {"success": True, "exists": True, "path": ARGS["path"], **metadata}
        live_destination = {**SAVED_PROJECT, "projectPath": ARGS["path"]}
        for reads, succeeds in (
                ((written, written), True),
                (({**written, "bytes": 924}, {**written, "bytes": 924}), False),
                (({**written, "last_write_utc": "2026-12-02T15:00:00.0000002Z"}, written), False),
                ((written, {**written, "last_write_utc": "2026-12-02T15:00:00.0000002Z"}), False)):
            with (
                self.subTest(reads=reads),
                patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                    {**SAVED_PROJECT, "projectPath": ARGS["template_path"]},
                    live_destination, reads[0], live_destination, reads[1], live_destination])) as get,
                patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, native])) as post,
            ):
                result = await server.dispatch(ARGS)
                self.assertIs(result["success"], succeeds, result)
                self.assertEqual(post.await_count, 2)
                if succeeds:
                    self.assertTrue(result["verified"])
                else:
                    self.assertEqual(result["error_code"], "TEMPLATE_VERIFY_FAILED")
                    self.assertEqual(result["check"], "destination_file")
                    self.assertTrue(result["outcome_unknown"])
                    self.assertEqual(get.await_count, 7 if reads[0] != written else 9)

    async def test_invalid_native_saved_file_receipt_stops_before_readback(self):
        for metadata in (None, {"bytes": 123}, {**SOURCE_FILE, "bytes": 0},
                         {**SOURCE_FILE, "last_write_utc": "2026-02-30T15:00:00.0000000Z"}):
            with (
                self.subTest(metadata=metadata),
                patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                    {**SAVED_PROJECT, "projectPath": ARGS["template_path"]}])) as get,
                patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                    OPENED, {**SAVED, "saved_file": metadata}])) as post,
            ):
                result = await server.dispatch(ARGS)
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], "TEMPLATE_SAVE_OUTCOME_UNKNOWN")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["check"], "destination_file")
                self.assertEqual(get.await_count, 5)
                self.assertEqual(post.await_count, 2)

    async def test_stable_destination_receipts_without_timestamps_are_supported(self):
        written = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}
        live_destination = {"success": True, "isSaved": True, "projectPath": ARGS["path"]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
            TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
            {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
            live_destination, written, live_destination, written, live_destination,
        ])), patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])):
            result = await server.dispatch(ARGS)
        self.assertTrue(result["verified"])

    async def test_destination_cannot_verify_consistently_invalid_file_metadata(self):
        written = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}
        live_destination = {"success": True, "isSaved": True, "projectPath": ARGS["path"]}
        for metadata in ({"last_write_utc": "just now"},
                         {"last_write_utc": "2026-02-30T15:00:00.0000000Z"},
                         {"last_write_utc": "2026-12-02T15:00:00.123456Z"},
                         {"bytes": 1 << 63}):
            observed = {**written, **metadata}
            with (self.subTest(metadata=metadata),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                      {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
                      live_destination, observed, live_destination, observed, live_destination])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED]))):
                result = await server.dispatch(ARGS)
                self.assertEqual(result.get("error_code"), "TEMPLATE_VERIFY_FAILED", result)
                self.assertEqual(result.get("check"), "destination_file")
                self.assertTrue(result.get("outcome_unknown"))

    async def test_project_switch_during_final_file_probe_is_not_verified(self):
        written = {"success": True, "exists": True, "bytes": 123, "path": ARGS["path"]}
        live_destination = {"success": True, "isSaved": True, "projectPath": ARGS["path"]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
            TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
            {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]},
            live_destination, written, live_destination, written, SAVED_PROJECT,
        ])), patch.object(server, "ymm4_post", AsyncMock(side_effect=[OPENED, SAVED])) as post:
            result = await server.dispatch(ARGS)
        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "TEMPLATE_VERIFY_FAILED")
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(post.await_count, 2)

    async def test_existing_destination_and_unsaved_project_do_not_open(self):
        for results, expected in (
            ([TEMPLATE_FOUND, {**DESTINATION_AVAILABLE, "exists": True}],
             "TEMPLATE_DESTINATION_UNAVAILABLE"),
            ([TEMPLATE_FOUND, DESTINATION_AVAILABLE,
              {"success": True, "isSaved": False}], "CURRENT_PROJECT_NOT_SAVED")):
            with self.subTest(expected=expected), \
                 patch.object(server, "ymm4_get", AsyncMock(side_effect=results)), \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch(ARGS)
            self.assertEqual(result["error_code"], expected)
            post.assert_not_awaited()

    async def test_destination_without_explicit_host_preflight_does_not_open(self):
        for dry_run in (False, True):
            for destination in (
                    {"success": True, "exists": False, "path": ARGS["path"]},
                    {"success": True, "exists": False, "path": ARGS["path"], "save_destination_available": False},
                    {"success": True, "exists": False, "path": ARGS["path"], "save_destination_available": 1},
                    {"success": False, "error_code": "SAVE_DESTINATION_UNAVAILABLE"}):
                with (self.subTest(dry_run=dry_run, destination=destination),
                      patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                          TEMPLATE_FOUND, destination, SAVED_PROJECT, CAPABILITIES])),
                      patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                    result = await server.dispatch({**ARGS, "dry_run": dry_run})
                self.assertEqual(result["error_code"], "TEMPLATE_DESTINATION_UNAVAILABLE")
                post.assert_not_awaited()

    async def test_wrong_media_path_cannot_authorize_opening_template(self):
        current = SAVED_PROJECT
        for reported in ({"path": "C:/projects/other.ymmp"}, {"path": None}, {}):
            for results, expected in (
                ([{"success": True, "exists": True, **reported}, DESTINATION_AVAILABLE], "TEMPLATE_NOT_FOUND"),
                ([TEMPLATE_FOUND, {"success": True, "exists": False, **reported}],
                 "TEMPLATE_DESTINATION_UNAVAILABLE"),
            ):
                with self.subTest(reported=reported, expected=expected), \
                     patch.object(server, "ymm4_get", AsyncMock(side_effect=[*results, current, CAPABILITIES])), \
                     patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                    result = await server.dispatch(ARGS)
                    self.assertEqual(result["error_code"], expected)
                    post.assert_not_awaited()

    async def test_save_failure_reports_opened_template(self):
        for code, expected in (
            ("DIRECTORY_NOT_FOUND", "TEMPLATE_DESTINATION_UNAVAILABLE"),
            ("FILE_EXISTS", "TEMPLATE_DESTINATION_UNAVAILABLE"),
            ("SAVE_DESTINATION_UNAVAILABLE", "TEMPLATE_DESTINATION_UNAVAILABLE"),
            ("SAVE_AS_METHOD_UNAVAILABLE", "TEMPLATE_SAVE_FAILED"),
        ):
            with (self.subTest(code=code),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT, CAPABILITIES,
                      {"success": True, "isSaved": True, "projectPath": "C:/projects/template.ymmp"}])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                      OPENED, {"success": False, "error_code": code}])) as post):
                result = await server.dispatch(ARGS)
            self.assertEqual(result["error_code"], expected)
            self.assertEqual(result["opened_template_path"], ARGS["template_path"])
            self.assertEqual(result["details"]["error_code"], code)
            self.assertEqual(post.await_count, 2)

    async def test_open_without_verified_template_never_saves_previous_project(self):
        states = iter([TEMPLATE_FOUND, DESTINATION_AVAILABLE,
                       SAVED_PROJECT, CAPABILITIES])
        async def get(_path):
            return next(states, {"success": True, "isSaved": True,
                                 "projectPath": "C:/projects/old.ymmp"})
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), \
             patch.object(server, "ymm4_post", AsyncMock(return_value=OPENED)) as post, \
             patch.object(server.asyncio, "sleep", new_callable=AsyncMock):
            result = await server.dispatch(ARGS)
        self.assertEqual(result["error_code"], "TEMPLATE_OPEN_NOT_VERIFIED")
        self.assertEqual(post.await_count, 1)

    async def test_plugin_without_guard_does_not_open_template(self):
        for capability in ({"success": True, "features": {"project_open_save_as": True}},
                           {"success": True, "features": {"guarded_template_save": 1}},
                           {**CAPABILITIES, "error_code": "UNAVAILABLE"}):
            with self.subTest(capability=capability), \
                 patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                     TEMPLATE_FOUND, DESTINATION_AVAILABLE,
                     SAVED_PROJECT, capability])) as get, \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch(ARGS)
            self.assertEqual(result["error_code"], "TEMPLATE_GUARDED_SAVE_UNAVAILABLE")
            self.assertEqual(get.await_args.args, ("/capabilities",))
            post.assert_not_awaited()

    async def test_old_plugin_without_open_guard_cannot_trigger_template_open(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                TEMPLATE_FOUND, DESTINATION_AVAILABLE, SAVED_PROJECT,
                {"success": True, "features": {"guarded_template_save": True}}])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch(ARGS)
        self.assertEqual(result["error_code"], "TEMPLATE_GUARDED_OPEN_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_missing_or_invalid_current_project_path_does_not_open(self):
        for fields in ({}, {"projectPath": True}, {"projectPath": "relative.ymmp"}):
            current = {"success": True, "isSaved": True, **fields}
            with self.subTest(fields=fields), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    TEMPLATE_FOUND, DESTINATION_AVAILABLE, current])) as get, \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch(ARGS)
                self.assertEqual(result["error_code"], "TEMPLATE_CURRENT_PROJECT_UNAVAILABLE")
                self.assertEqual(get.await_count, 3)
                post.assert_not_awaited()

    async def test_switch_at_open_stops_before_save(self):
        for current in (SAVED_PROJECT, {**SAVED_PROJECT, "projectPath": None},
                        {**SAVED_PROJECT, "projectPath": ""}):
            conflict = {"success": False, "error_code": "TEMPLATE_CURRENT_PROJECT_CHANGED"}
            with self.subTest(current=current), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    TEMPLATE_FOUND, DESTINATION_AVAILABLE, current, CAPABILITIES])) as get, \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=conflict)) as post:
                result = await server.dispatch(ARGS)
                self.assertEqual(result["error_code"], "TEMPLATE_CURRENT_PROJECT_CHANGED")
                self.assertEqual(get.await_count, 4)
                post.assert_awaited_once_with("/project/open-template", {
                    "path": ARGS["template_path"],
                    "expected_current_project_path": current["projectPath"] or None,
                    "expected_template_file": SOURCE_FILE,
                })

    async def test_template_switch_at_save_does_not_verify_or_retry(self):
        gets = [TEMPLATE_FOUND, DESTINATION_AVAILABLE,
                SAVED_PROJECT, CAPABILITIES,
                {"success": True, "isSaved": True, "projectPath": ARGS["template_path"]}]
        conflict = {"success": False, "error_code": "TEMPLATE_SOURCE_CHANGED"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)) as get, \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                 OPENED, conflict])) as post:
            result = await server.dispatch(ARGS)
        self.assertEqual(result["error_code"], "TEMPLATE_SOURCE_CHANGED")
        self.assertEqual(result["template_path"], ARGS["template_path"])
        self.assertNotIn("opened_template_path", result)
        self.assertEqual(get.await_count, len(gets))
        self.assertEqual(post.await_count, 2)
        self.assertEqual(post.await_args.args, ("/project/save-template-as", {
            "path": ARGS["path"], "expected_template_path": ARGS["template_path"],
            "expected_template_file": SOURCE_FILE}))

    async def test_same_path_rejected_before_host_call(self):
        for template, destination in (
            (ARGS["template_path"], r"c:\projects\TEMPLATE.ymmp"),
            ("//host/share/template.ymmp", r"\\HOST\SHARE\template.ymmp"),
        ):
            with self.subTest(template=template, destination=destination), \
                 patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
                with self.assertRaisesRegex(ValueError, "must differ"):
                    await server.dispatch({**ARGS, "template_path": template, "path": destination})
                get.assert_not_awaited()


if __name__ == "__main__":
    unittest.main()
