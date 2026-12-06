"""Missing assets are checked on the host, not on the MCP process machine."""
import unittest
from urllib.parse import parse_qs, urlsplit
from unittest.mock import AsyncMock, patch

import httpx
import server


class MissingAssetTests(unittest.IsolatedAsyncioTestCase):
    async def test_only_matching_media_receipts_count_as_checked(self):
        snapshot = {"count": 2, "items": [
            {"item_id": "a", "type": "VideoItem", "source_path": "/media/Clip.mp4"},
            {"item_id": "b", "type": "AudioItem", "source_path": "/media/clip.mp4"}]}
        for uncertain in (
                {"success": True, "exists": True, "path": "/media/clip.mp4"},
                {"success": True, "exists": False, "path": None},
                {"success": True, "exists": False},
                {"success": True, "exists": True},
                {"success": True, "exists": True, "outcome_unknown": True},
                httpx.ReadTimeout("media read timed out"),
                ValueError("invalid media JSON")):
            with self.subTest(uncertain=uncertain), patch.object(server, "ymm4_get", AsyncMock(
                    side_effect=[snapshot, uncertain,
                                 {"success": True, "exists": False, "path": "/media/clip.mp4"}])) as get:
                result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
                self.assertFalse(result["complete"])
                self.assertEqual(result["checked_count"], 1)
                self.assertEqual(result["unchecked"], [{"path": "/media/Clip.mp4", "item_ids": ["a"]}])
                self.assertEqual(result["missing"], [{"path": "/media/clip.mp4", "item_ids": ["b"]}])
                self.assertEqual(get.await_count, 3)

    async def test_native_inventory_without_success_flag_checks_media(self):
        snapshot = {"count": 1, "items": [{"item_id": "native:video", "type": "VideoItem",
                                          "source_path": "C:/Media/missing.mp4"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                snapshot, {"success": True, "exists": False, "path": r"c:\MEDIA\missing.mp4"}])) as get:
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
        self.assertTrue(result["complete"])
        self.assertEqual(result["checked_count"], 1)
        self.assertEqual(result["missing"], [{"path": "C:/Media/missing.mp4", "item_ids": ["native:video"]}])
        get.assert_awaited_with("/media/info?path=C%3A%2FMedia%2Fmissing.mp4")

    async def test_native_missing_assets_are_reported_by_qa_gate(self):
        snapshot = {"count": 1, "items": [{"item_id": "native:video", "type": "VideoItem",
                    "revision": "r1", "frame": 0, "length": 30, "layer": 0,
                    "source_path": "C:/Media/missing.mp4"}]}

        async def get(path):
            if path == "/items":
                return snapshot
            self.assertEqual(path, "/media/info?path=C%3A%2FMedia%2Fmissing.mp4")
            return {"success": True, "exists": False, "path": "C:/Media/missing.mp4"}

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)):
            result = await server.dispatch({"action": "qa_gate", "assets_check": {}})
        self.assertEqual(result["decision"], "repair")
        self.assertTrue(any(issue["code"] == "ASSET_MISSING" for issue in result["qa"]["issues"]))

    async def test_incomplete_asset_inventory_fails_before_media_probes(self):
        for fields, code in (({}, "ITEMS_UNAVAILABLE"), ({"count": 0}, "ITEMS_INVENTORY_INCOMPLETE"),
                             ({"count": True}, "ITEMS_INVENTORY_INCOMPLETE"),
                             ({"count": "1"}, "ITEMS_INVENTORY_INCOMPLETE"),
                             ({"success": True, "count": 2}, "ITEMS_INVENTORY_INCOMPLETE")):
            snapshot = {"items": [{"item_id": "a", "type": "ImageItem",
                                   "source_path": "C:/Media/a.png"}], **fields}
            with self.subTest(fields=fields), patch.object(
                    server, "ymm4_get", AsyncMock(return_value=snapshot)) as get:
                result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
            self.assertFalse(result["success"])
            self.assertEqual(result["error_code"], code)
            get.assert_awaited_once_with("/items")

    async def test_duplicate_item_ids_stop_before_file_availability_checks(self):
        inventory = {"count": 2, "items": [
            {"item_id": "duplicate", "type": "ImageItem", "source_path": "C:/Media/image.png"},
            {"item_id": "duplicate", "type": "TextItem"},
        ]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                inventory, {"success": True, "exists": True}])) as get:
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "ITEM_ID_AMBIGUOUS")
        self.assertEqual(result["item_id"], "duplicate")
        get.assert_awaited_once_with("/items")

    async def test_asset_inventory_requires_a_valid_id_for_each_media_item(self):
        good = {"item_id": "good", "type": "VideoItem", "source_path": "/media/ok.mp4"}
        for item_id in (None, " padded ", 42):
            invalid = {**good, "item_id": item_id}
            snapshot = {"count": 2, "items": [good, invalid]}

            async def get(path):
                if path == "/items":
                    return snapshot
                requested = parse_qs(urlsplit(path).query)["path"][0]
                return {"success": True, "exists": True, "path": requested}

            with self.subTest(item_id=item_id), patch.object(
                    server, "ymm4_get", AsyncMock(side_effect=get)) as host:
                result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], "ASSET_ITEM_ID_UNAVAILABLE")
                self.assertEqual(result["index"], 1)
                host.assert_awaited_once_with("/items")

    async def test_ambiguous_path_is_unknown_even_if_the_host_could_open_it(self):
        source = "/media/old/../clip.mp4"
        snapshot = {"count": 1, "items": [
            {"item_id": "video", "type": "VideoItem", "source_path": source}]}

        async def get(path):
            if path == "/items":
                return snapshot
            return {"success": True, "exists": True, "path": "/media/clip.mp4"}

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)) as host:
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
        self.assertFalse(result["complete"])
        self.assertEqual(result["checked_count"], 0)
        self.assertEqual(result["unknown_source_item_ids"], ["video"])
        host.assert_awaited_once_with("/items")

    async def test_deduplicates_paths_and_reports_unknown_sources(self):
        items = {"success": True, "items": [
            {"item_id": "a", "type": "VideoItem", "source_path": "C:/Media/x.mp4"},
            {"item_id": "b", "type": "VideoItem", "source_path": "c:\\media\\X.mp4"},
            {"item_id": "c", "type": "AudioItem"},
            {"item_id": "d", "type": "TextItem"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                items, {"success": True, "exists": False, "path": "C:/Media/x.mp4"}])) as get:
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
        self.assertEqual(result["missing"], [{"path": "C:/Media/x.mp4", "item_ids": ["a", "b"]}])
        self.assertEqual(result["unknown_source_item_ids"], ["c"])
        self.assertFalse(result["complete"])
        self.assertEqual(get.await_count, 2)

    async def test_asset_checks_only_recognize_exact_known_media_types(self):
        # Unknown suffix-matching CLR names are not necessarily media assets.
        # Namespaced/nested real types must still be checked.
        snapshot = {"success": True, "items": [
            {"item_id": "fake-video", "type": "NotVideoItem"},
            {"item_id": "fake-audio", "type": "BrokenAudioItem"},
            {"item_id": "fake-image", "type": "FakeImageItem"},
            {"item_id": "video", "type": "YukkuriMovieMaker.Project.Items.VideoItem",
             "source_path": "C:/Media/video.mp4"},
            {"item_id": "audio", "type": "YukkuriMovieMaker.Items+AudioItem",
             "source_path": "C:/Media/audio.wav"},
            {"item_id": "image", "type": "IMAGEITEM",
             "source_path": "C:/Media/image.png"},
        ]}

        async def get(path):
            if path == "/items":
                return snapshot
            requested = parse_qs(urlsplit(path).query)["path"][0]
            return {"success": True, "exists": True, "path": requested}

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)) as host:
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
        self.assertTrue(result["success"])
        self.assertTrue(result["complete"])
        self.assertEqual(result["checked_count"], 3)
        self.assertEqual(result["unknown_source_item_ids"], [])
        self.assertEqual(result["missing"], [])
        self.assertEqual(result["unchecked"], [])
        self.assertEqual(host.await_count, 4)

    async def test_unreadable_type_cannot_certify_timeline_assets(self):
        for fields in ({}, {"type": None}, {"type": 2},
                       {"type": " VideoItem "}, {"type": "Video\u200bItem"}):
            with self.subTest(fields=fields):
                snapshot = {"count": 2, "items": [
                    {"item_id": "known", "type": "VideoItem", "source_path": "C:/Media/clip.mp4"},
                    {"item_id": "unknown", **fields},
                ]}
                with patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)) as get:
                    result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
                self.assertFalse(result["success"], result)
                self.assertEqual(result["error_code"], "ASSET_ITEM_TYPE_UNAVAILABLE")
                self.assertEqual(result["index"], 1)
                get.assert_awaited_once_with("/items")

    async def test_unclassifiable_type_preserves_other_asset_checks(self):
        source = "C:/Media/missing.mp4"
        unknown_types = ("MarkerItem`1", "字幕Item", "Other..VideoItem")
        snapshot = {"count": 1 + len(unknown_types), "items": [
            {"item_id": "video", "type": "VideoItem", "source_path": source},
            *({"item_id": f"custom:{index}", "type": kind}
              for index, kind in enumerate(unknown_types)),
        ]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
            snapshot, {"success": True, "exists": False, "path": source},
        ])) as get:
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})

        self.assertTrue(result["success"], result)
        self.assertFalse(result["complete"])
        self.assertEqual(result["checked_count"], 1)
        self.assertEqual(result["missing"], [{"path": source, "item_ids": ["video"]}])
        self.assertEqual(result["unknown_source_item_ids"], ["custom:0", "custom:1", "custom:2"])
        self.assertEqual(get.await_count, 2)
        report = server.asset_qa.report(result)
        self.assertFalse(report["passed"])
        self.assertEqual([issue["code"] for issue in report["issues"]],
                         ["ASSET_MISSING", "ASSET_SOURCE_UNKNOWN"])

    async def test_unknown_suffix_type_does_not_create_false_missing_asset(self):
        snapshot = {"success": True, "items": [
            {"item_id": "fake", "type": "NotVideoItem",
             "source_path": "C:/Media/absent.mp4"}]}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)) as host:
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
        self.assertEqual(result["checked_count"], 0)
        self.assertTrue(result["complete"])
        self.assertEqual(result["missing"], [])
        host.assert_awaited_once_with("/items")

    async def test_unavailable_host_does_not_claim_assets_present(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"success": True, "items": [{"item_id": "a", "type": "ImageItem",
                                            "source_path": "C:/Media/a.png"}]},
                {"error": "unavailable"}])):
            result = await server.dispatch({"action": "get_info", "sub_action": "missing_assets"})
        self.assertEqual(result["checked_count"], 0)
        self.assertFalse(result["complete"])

    async def test_error_snapshot_with_items_is_rejected_before_probing_files(self):
        # YMM4 returns an error alongside an empty items array when the VM is unavailable.
        # Even success=true and a stale items array must never override an error.
        snapshots = [
            {"error": "MainViewModel取得失敗", "items": []},
            {"success": True, "error": "timeline unavailable", "items": [
                {"item_id": "a", "type": "VideoItem",
                 "source_path": "C:/Media/a.mp4"}]},
            {"success": True, "error": None, "items": []},
        ]
        for snapshot in snapshots:
            with self.subTest(snapshot=snapshot):
                with patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)) as get:
                    result = await server.dispatch({"action": "get_info",
                                                    "sub_action": "missing_assets"})
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")
                get.assert_awaited_once_with("/items")

    async def test_error_media_info_with_exists_true_is_not_trusted(self):
        snapshot = {"success": True, "items": [
            {"item_id": "a", "type": "ImageItem",
             "source_path": "C:/Media/a.png"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                snapshot, {"success": True, "exists": True, "error": "access denied"}])) as get:
            result = await server.dispatch({"action": "get_info",
                                            "sub_action": "missing_assets"})
        self.assertFalse(result["complete"])
        self.assertEqual(result["checked_count"], 0)
        self.assertEqual(result["missing"], [])
        self.assertEqual(result["unchecked"], [
            {"path": "C:/Media/a.png", "item_ids": ["a"]}])
        self.assertEqual(get.await_count, 2)
