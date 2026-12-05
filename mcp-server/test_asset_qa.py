"""A final QA gate must not pass with missing or unverified media."""
import unittest
from unittest.mock import AsyncMock, patch

import asset_qa
import server


class AssetQaTests(unittest.IsolatedAsyncioTestCase):
    def test_missing_and_unknown_sources_are_errors(self):
        result = asset_qa.report({"success": True, "complete": False, "checked_count": 1,
                                  "missing": [{"path": "C:/lost.mp4", "item_ids": ["v"]}],
                                  "unknown_source_item_ids": ["a"], "unchecked": []})
        self.assertFalse(result["passed"])
        self.assertEqual([issue["code"] for issue in result["issues"]],
                         ["ASSET_MISSING", "ASSET_SOURCE_UNKNOWN"])

    async def test_gate_checks_host_paths_and_blocks_missing_file(self):
        items = {"success": True, "items": [{"item_id": "v", "type": "VideoItem",
                                            "source_path": "C:/lost.mp4", "frame": 0,
                                            "length": 10, "layer": 1}]}
        async def get(path):
            if path == "/items":
                return items
            self.assertEqual(path, "/media/info?path=C%3A%2Flost.mp4")
            return {"success": True, "exists": False, "path": "C:/lost.mp4"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)):
            result = await server.dispatch({"action": "qa_gate", "assets_check": {},
                                            "include_gaps": False})
        self.assertEqual(result["decision"], "repair")
        self.assertEqual(result["qa"]["issues"][0]["code"], "ASSET_MISSING")

    async def test_gate_requires_the_probed_path_before_accepting_assets(self):
        items = {"count": 1, "items": [{"item_id": "v", "type": "VideoItem",
                                       "source_path": "C:/clip.mp4", "frame": 0,
                                       "length": 10, "layer": 1}]}

        async def get(path):
            if path == "/items":
                return items
            self.assertEqual(path, "/media/info?path=C%3A%2Fclip.mp4")
            return {"success": True, "exists": True}

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)):
            result = await server.dispatch({"action": "qa_gate", "assets_check": {},
                                            "include_gaps": False})
        self.assertEqual(result["decision"], "repair")
        issue = next(i for i in result["qa"]["issues"] if i["code"] == "ASSET_CHECK_UNAVAILABLE")
        self.assertEqual(issue["path"], "C:/clip.mp4")
        self.assertEqual(issue["item_ids"], ["v"])

    async def test_gate_reports_an_unverifiable_source_without_probing_it(self):
        items = {"count": 1, "items": [
            {"item_id": "v", "type": "VideoItem", "source_path": "C:/media/./clip.mp4",
             "frame": 0, "length": 10, "layer": 1}
        ]}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=items)) as host:
            result = await server.dispatch({"action": "qa_gate", "assets_check": {}})
        self.assertEqual(result["decision"], "repair")
        self.assertEqual(result["qa"]["issues"][0]["code"], "ASSET_SOURCE_UNKNOWN")
        self.assertEqual([call.args[0] for call in host.await_args_list], ["/items", "/items"])

    async def test_gate_checks_assets_from_the_same_snapshot_as_timeline_structure(self):
        original = {"count": 1, "items": [{"item_id": "v", "type": "VideoItem",
                                           "source_path": "C:/missing.mp4", "frame": 0,
                                           "length": 10, "layer": 1}]}
        switched = {"count": 0, "items": []}
        item_reads = 0
        checked_asset = False

        async def get(path):
            nonlocal item_reads, checked_asset
            if path == "/items":
                item_reads += 1
                # If an extra inventory is fetched before checking the source,
                # it sees an empty timeline. The closing read sees the original.
                return switched if item_reads == 2 and not checked_asset else original
            self.assertEqual(path, "/media/info?path=C%3A%2Fmissing.mp4")
            checked_asset = True
            return {"success": True, "exists": False, "path": "C:/missing.mp4"}

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)) as host:
            result = await server.dispatch({"action": "qa_gate", "assets_check": {},
                                            "include_gaps": False})
        self.assertEqual(result["decision"], "repair")
        self.assertTrue(any(issue["code"] == "ASSET_MISSING" for issue in result["qa"]["issues"]))
        self.assertEqual([call.args[0] for call in host.await_args_list],
                         ["/items", "/media/info?path=C%3A%2Fmissing.mp4", "/items"])
