"""Preview QA boundaries, decode failures, and position restoration."""
import asyncio
import base64
from io import BytesIO
import unittest
from unittest.mock import AsyncMock, patch

from PIL import Image

import server
import visual_qa


def png(color):
    output = BytesIO()
    Image.new("RGB", (80, 45), color).save(output, format="PNG")
    return base64.b64encode(output.getvalue()).decode()


class VisualQaTests(unittest.IsolatedAsyncioTestCase):
    async def test_scene_range_samples_only_half_open_scene_and_restores_position(self):
        requested = []
        async def seek(_path, body, **_kwargs):
            requested.append(body["frame"])
            return {"success": True, "image": png("white"), "currentFrame": body["frame"]}
        ranges = [{"id": "intro", "start_frame": 30, "end_frame": 65}]
        with patch.object(server, "ymm4_get", AsyncMock(return_value={
                "success": True, "currentFrame": 8, "totalFrames": 100})), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)):
            result = await server.dispatch({"action": "visual_qa", "scene_ranges": ranges,
                                            "scene_id": "intro"})
        self.assertEqual(requested, [30, 60, 64, 8])
        self.assertEqual((result["start_frame"], result["end_frame"], result["scene_id"]),
                         (30, 64, "intro"))

    async def test_invalid_scene_is_rejected_before_host_call(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaisesRegex(ValueError, "scene_id"):
                await server.dispatch({"action": "visual_qa", "scene_id": "missing",
                                       "scene_ranges": [{"id": "intro", "start_frame": 0, "end_frame": 30}]})
            get.assert_not_awaited()

    async def test_black_static_and_restore_position(self):
        images = {0: png("black"), 30: png("black"), 60: png("black"),
                  90: png("white")}

        async def seek(_path, body, **_kwargs):
            return {"success": True, "image": images.get(body["frame"], png("white")),
                    "currentFrame": body["frame"]}

        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True, "currentFrame": 15, "totalFrames": 120})), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)) as post:
            result = await server.dispatch({"action": "visual_qa", "end_frame": 90,
                                            "black_as_error": True})
        self.assertFalse(result["passed"])
        self.assertTrue(result["restored_position"])
        self.assertEqual([i["code"] for i in result["issues"]], ["BLACK_FRAME", "STATIC_PREVIEW", "WHITE_FRAME"])
        self.assertEqual(post.await_args_list[-1].args[1], {"frame": 15, "verify_frame": True})

    async def test_concurrent_visual_qa_cannot_use_a_temporary_playhead_position(self):
        current_frame = 8
        image = png("white")
        restoring = asyncio.Event()
        allow_restore = asyncio.Event()

        async def position(_path):
            return {"success": True, "currentFrame": current_frame, "totalFrames": 100}

        async def seek(_path, body, **_kwargs):
            nonlocal current_frame
            frame = body["frame"]
            if frame == 8:
                restoring.set()
                await allow_restore.wait()
            current_frame = frame
            return {"success": True, "image": image, "currentFrame": frame}

        first = {"action": "visual_qa", "start_frame": 12, "end_frame": 12}
        second = {"action": "visual_qa", "start_frame": 20, "end_frame": 20}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=position)) as get, \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)) as post:
            active = asyncio.create_task(server.dispatch(first))
            try:
                await asyncio.wait_for(restoring.wait(), timeout=5)
                overlap = await asyncio.wait_for(server.dispatch(second), timeout=5)
                self.assertEqual(overlap.get("error_code"), "VISUAL_QA_IN_PROGRESS")
                self.assertFalse(overlap["success"])
                self.assertFalse(overlap["passed"])
                self.assertEqual(get.await_count, 1)
                self.assertEqual([call.args[1]["frame"] for call in post.await_args_list], [12, 8])
            finally:
                allow_restore.set()
                completed = await asyncio.wait_for(active, timeout=5)
            self.assertTrue(completed["restored_position"])
            self.assertEqual(current_frame, 8)
            retried = await server.dispatch(second)
            self.assertTrue(retried["restored_position"])
            self.assertEqual(current_frame, 8)

    async def test_failed_capture_is_not_reported_as_pass(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True, "currentFrame": 2})), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[{"success": False, "error": "missing"},
                                                                  {"success": True, "currentFrame": 2}])) as post:
            result = await server.dispatch({"action": "visual_qa", "end_frame": 0})
        self.assertFalse(result["success"])
        self.assertFalse(result["passed"])
        self.assertEqual(post.await_count, 2)

    async def test_cancelled_visual_qa_waits_for_the_inflight_seek_and_restores(self):
        for cancelled_during in (12, 8):
            for seek_without_capture in (False, True):
                with self.subTest(cancelled_during=cancelled_during, seek_without_capture=seek_without_capture):
                    await self._check_cancelled_visual_qa(cancelled_during, seek_without_capture)

    async def _check_cancelled_visual_qa(self, cancelled_during, seek_without_capture):
        current_frame = 8
        seeks = []
        started = asyncio.Event()
        finish = asyncio.Event()
        image = png("white")
        preview_id = "c" * 32

        async def position(_path):
            data = {"success": True, "currentFrame": current_frame, "totalFrames": 100}
            if seek_without_capture:
                data.update(preview_timeline_id=preview_id, supports_expected_current_frame=True,
                            supports_seek_without_capture=True)
            return data

        async def seek(_path, body, **_kwargs):
            nonlocal current_frame
            frame = body["frame"]
            seeks.append(frame)
            if seek_without_capture:
                self.assertEqual(body.get("expected_current_frame"), current_frame)
                self.assertEqual(body.get("expected_preview_timeline_id"), preview_id)
                self.assertEqual(body.get("capture_image") is False, frame == 8)
            if frame == cancelled_during and not started.is_set():
                started.set()
                await finish.wait()
            current_frame = frame
            data = {"success": True, "currentFrame": frame}
            if seek_without_capture:
                data["preview_timeline_id"] = preview_id
            if body.get("capture_image") is not False:
                data["image"] = image
            return data

        end_frame = 13 if cancelled_during == 12 else 12
        request = {"action": "visual_qa", "start_frame": 12, "end_frame": end_frame}
        retry = {"action": "visual_qa", "start_frame": 20, "end_frame": 20}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=position)),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=seek))):
            caller = asyncio.create_task(server.dispatch(request))
            worker = None
            try:
                await asyncio.wait_for(started.wait(), timeout=5)
                worker = getattr(server, "_active_visual_qa", None)
                caller.cancel()
                with self.assertRaises(asyncio.CancelledError):
                    await asyncio.wait_for(caller, timeout=5)
                overlap = await asyncio.wait_for(server.dispatch(retry), timeout=5)
                self.assertEqual(overlap.get("error_code"), "VISUAL_QA_IN_PROGRESS")
                self.assertEqual(seeks, [12] if cancelled_during == 12 else [12, 8])
            finally:
                finish.set()
                if worker is not None:
                    await asyncio.wait_for(worker, timeout=5)
                if not caller.done():
                    caller.cancel()
                    await asyncio.gather(caller, return_exceptions=True)
            self.assertEqual(seeks, [12, 8])
            self.assertEqual(current_frame, 8)
            self.assertTrue((await server.dispatch(retry))["restored_position"])

    async def test_guarded_visual_qa_preserves_playhead_if_someone_moves_it(self):
        for moved_before in (None, 13, 8):
            with self.subTest(moved_before=moved_before):
                current = 8
                requests = []
                image = png("white")

                async def seek(_path, body, **_kwargs):
                    nonlocal current
                    target = body["frame"]
                    requests.append((target, body.get("expected_current_frame")))
                    if target == moved_before:
                        # The new position can even match the sample target.
                        current = 13 if moved_before == 13 else 21
                    if body.get("expected_current_frame") != current:
                        return {"success": False, "error_code": "PREVIEW_POSITION_CHANGED"}
                    current = target
                    return {"success": True, "currentFrame": current, "image": image}

                position = {"success": True, "currentFrame": 8, "totalFrames": 100,
                            "supports_expected_current_frame": True}
                with (patch.object(server, "ymm4_get", AsyncMock(return_value=position)),
                      patch.object(server, "ymm4_post", AsyncMock(side_effect=seek))):
                    result = await server.dispatch({"action": "visual_qa",
                                                    "start_frame": 12, "end_frame": 13})
                if moved_before is None:
                    self.assertTrue(result["restored_position"])
                    self.assertEqual(current, 8)
                else:
                    self.assertEqual(result.get("error_code"), "PREVIEW_POSITION_CHANGED", result)
                    self.assertFalse(result["restored_position"])
                    self.assertEqual(current, 13 if moved_before == 13 else 21)
                expected = [(12, 8), (13, 12)]
                if moved_before != 13:
                    expected.append((8, 13))
                self.assertEqual(requests, expected)

    async def test_visual_qa_restoration_does_not_capture_an_image_when_supported(self):
        preview_id = "d" * 32
        position = {"success": True, "currentFrame": 8, "preview_timeline_id": preview_id,
                    "supports_expected_current_frame": True, "supports_seek_without_capture": True}
        sample = {"success": True, "currentFrame": 12, "preview_timeline_id": preview_id,
                  "image": png("white")}
        for acknowledgement in (
                {"success": True, "currentFrame": 8, "preview_timeline_id": preview_id},
                {"success": True, "currentFrame": 9, "preview_timeline_id": preview_id},
                {"success": False, "error_code": "PREVIEW_POSITION_CHANGED"}):
            with self.subTest(acknowledgement=acknowledgement):
                async def seek(_path, body, **_kwargs):
                    if body["frame"] == 12:
                        self.assertIsNot(body.get("capture_image"), False)
                        return sample
                    if body.get("capture_image") is not False:
                        return {"success": False, "error": "image capture unavailable during restoration"}
                    return acknowledgement

                with (patch.object(server, "ymm4_get", AsyncMock(return_value=position)),
                      patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)) as post):
                    result = await server.dispatch({"action": "visual_qa", "start_frame": 12, "end_frame": 12})
                restored = acknowledgement.get("currentFrame") == 8
                self.assertEqual(result["restored_position"], restored, result)
                self.assertEqual(result["passed"], restored, result)
                if acknowledgement.get("error_code"):
                    self.assertEqual(result.get("error_code"), "PREVIEW_POSITION_CHANGED")
                self.assertEqual(post.await_args.args[1], {
                    "frame": 8, "verify_frame": True, "expected_preview_timeline_id": preview_id,
                    "expected_current_frame": 12, "capture_image": False})

    async def test_failed_capture_uses_verified_seek_position_to_restore(self):
        preview_id = "c" * 32
        position = {"success": True, "currentFrame": 8, "preview_timeline_id": preview_id,
                    "supports_expected_current_frame": True}
        for later_frame in (12, 27):
            with self.subTest(later_frame=later_frame):
                current = 8

                async def seek(_path, payload, **_kwargs):
                    nonlocal current
                    if payload["expected_current_frame"] != current:
                        return {"success": False, "error_code": "PREVIEW_POSITION_CHANGED"}
                    target = payload["frame"]
                    # The image fails for both requests. Only the sample can
                    # lose ownership of the playhead before the next request.
                    current = later_frame if target == 12 else target
                    return {"success": False, "error_code": "PREVIEW_CAPTURE_FAILED",
                            "seek_position_confirmed": True, "currentFrame": target,
                            "preview_timeline_id": preview_id}

                with (patch.object(server, "ymm4_get", AsyncMock(return_value=position)),
                      patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)) as post):
                    result = await server.dispatch({"action": "visual_qa",
                                                    "start_frame": 12, "end_frame": 13})
                self.assertEqual([call.args[1]["frame"] for call in post.await_args_list], [12, 8])
                self.assertEqual(post.await_args.args[1]["expected_current_frame"], 12)
                self.assertFalse(result["passed"])
                self.assertEqual(result["sample_count"], 0)
                self.assertEqual(result["restored_position"], later_frame == 12)
                self.assertEqual(current, 8 if later_frame == 12 else 27)
                if later_frame == 27:
                    self.assertEqual(result.get("error_code"), "PREVIEW_POSITION_CHANGED")

    async def test_failed_capture_cannot_claim_an_unverified_seek(self):
        preview_id = "c" * 32
        position = {"success": True, "currentFrame": 8, "preview_timeline_id": preview_id,
                    "supports_expected_current_frame": True}
        failed = {"success": False, "error_code": "PREVIEW_CAPTURE_FAILED",
                  "seek_position_confirmed": True, "currentFrame": 12,
                  "preview_timeline_id": preview_id}
        for invalid in ({"currentFrame": 13}, {"preview_timeline_id": "d" * 32},
                        {"seek_position_confirmed": 1}, {"outcome_unknown": True}):
            restoration = {"success": True, "currentFrame": 8, "preview_timeline_id": preview_id}
            with (self.subTest(invalid=invalid),
                  patch.object(server, "ymm4_get", AsyncMock(return_value=position)),
                  patch.object(server, "ymm4_post",
                               AsyncMock(side_effect=[{**failed, **invalid}, restoration])) as post):
                result = await server.dispatch({"action": "visual_qa", "start_frame": 12, "end_frame": 12})
            self.assertFalse(result["passed"])
            self.assertEqual(result["sample_count"], 0)
            self.assertEqual(post.await_args.args[1]["expected_current_frame"], 8)

    async def test_unrestorable_original_frame_prevents_seeking(self):
        position = {"success": True, "currentFrame": 2_147_483_648,
                    "supports_expected_current_frame": True}
        with (patch.object(server, "ymm4_get", AsyncMock(return_value=position)),
              patch.object(server, "ymm4_post", AsyncMock()) as post):
            result = await server.dispatch({"action": "visual_qa", "end_frame": 12})
        self.assertFalse(result["success"])
        post.assert_not_awaited()

    async def test_wrong_or_uncertain_captured_position_does_not_count_as_a_sample(self):
        image = {"success": True, "image": png("white")}
        for invalid in ({"currentFrame": 1}, {"currentFrame": False},
                        {"currentFrame": 0, "outcome_unknown": True},
                        {"currentFrame": 0, "error_code": "CAPTURE_UNAVAILABLE"}):
            with self.subTest(invalid=invalid), patch.object(
                    server, "ymm4_get", AsyncMock(return_value={"success": True, "currentFrame": 2})), \
                 patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                     {**image, **invalid}, {"success": True, "currentFrame": 2}])) as post:
                result = await server.dispatch({"action": "visual_qa", "end_frame": 0})
            self.assertFalse(result["passed"])
            self.assertTrue(result["restored_position"])
            self.assertEqual(result["sample_count"], 0)
            self.assertEqual(post.await_args.args[1], {"frame": 2, "verify_frame": True})

    async def test_qa_gate_requires_the_preview_on_the_inventoried_timeline(self):
        timeline = "timeline:" + "a" * 32
        other_timeline = "timeline:" + "b" * 32
        preview_id = "c" * 32
        inventory = {"items": [], "count": 0, "timeline_id": timeline}
        position = {"success": True, "currentFrame": 8, "totalFrames": 100}
        image = png("red")

        async def seek(_path, payload, **_kwargs):
            return {"success": True, "currentFrame": payload["frame"],
                    "preview_timeline_id": preview_id, "image": image}

        cases = [
            ({"timeline_id": other_timeline, "preview_timeline_id": preview_id}, "PREVIEW_TIMELINE_CHANGED"),
            ({"preview_timeline_id": preview_id}, "QA_PREVIEW_TIMELINE_UNAVAILABLE"),
            ({"timeline_id": timeline}, "QA_PREVIEW_TIMELINE_UNAVAILABLE"),
            ({"timeline_id": timeline, "preview_timeline_id": preview_id}, None),
        ]
        for evidence, expected in cases:
            with self.subTest(evidence=evidence), patch.object(
                    server, "ymm4_get", AsyncMock(side_effect=[inventory, {**position, **evidence}, inventory])) as get, \
                 patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)) as post:
                report = await server.dispatch({"action": "qa_gate", "visual_check": {"end_frame": 0}})
                if expected is None:
                    self.assertEqual(report["decision"], "pass")
                    self.assertEqual(get.await_count, 3)
                    self.assertEqual([call.args[1]["expected_preview_timeline_id"]
                                      for call in post.await_args_list], [preview_id, preview_id])
                else:
                    self.assertEqual(report.get("error_code"), "QA_CHECK_FAILED")
                    self.assertEqual(report["details"]["error_code"], expected)
                    self.assertFalse(report["passed"])
                    self.assertEqual(get.await_count, 2)
                    post.assert_not_awaited()

    async def test_a_wrong_restore_position_blocks_passing_qa(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True, "currentFrame": 2})), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                 {"success": True, "image": png("white"), "currentFrame": 0},
                 {"success": True, "currentFrame": 0}])):
            result = await server.dispatch({"action": "visual_qa", "end_frame": 0})
        self.assertFalse(result["passed"])
        self.assertFalse(result["restored_position"])
        self.assertEqual(result["sample_count"], 1)

    async def test_timeline_switch_never_seeks_or_restores_the_other_timeline(self):
        original = "a" * 32
        active = original
        positions = {original: 8, "b" * 32: 90}

        async def seek(_path, body, **_kwargs):
            nonlocal active
            expected = body.get("expected_preview_timeline_id")
            if expected is not None and expected != active:
                return {"success": False, "error_code": "PREVIEW_TIMELINE_CHANGED"}
            positions[active] = body["frame"]
            response = {"success": True, "currentFrame": body["frame"],
                        "preview_timeline_id": active, "image": png("white")}
            active = "b" * 32
            return response

        with patch.object(server, "ymm4_get", AsyncMock(return_value={
                "success": True, "currentFrame": 8, "preview_timeline_id": original})), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)) as post:
            result = await server.dispatch({"action": "visual_qa", "end_frame": 30})
        self.assertFalse(result["success"])
        self.assertFalse(result["restored_position"])
        self.assertEqual(result["sample_count"], 1)
        self.assertEqual(positions["b" * 32], 90)
        self.assertEqual([call.args[1]["expected_preview_timeline_id"] for call in post.await_args_list],
                         [original, original, original])

    async def test_guarded_capture_must_confirm_the_requested_timeline(self):
        original = "a" * 32
        for identity in ({}, {"preview_timeline_id": "b" * 32}):
            with self.subTest(identity=identity), patch.object(
                    server, "ymm4_get", AsyncMock(return_value={
                        "success": True, "currentFrame": 8, "preview_timeline_id": original})), \
                 patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                     {"success": True, "currentFrame": 0, "image": png("white"), **identity},
                     {"success": True, "currentFrame": 8, "preview_timeline_id": original},
                 ])):
                result = await server.dispatch({"action": "visual_qa", "end_frame": 0})
            self.assertFalse(result["success"])
            self.assertEqual(result["sample_count"], 0)
            self.assertTrue(result["restored_position"])

    async def test_unavailable_preview_timeline_blocks_seeking(self):
        for identity in (None, "", "invalid"):
            with self.subTest(identity=identity), patch.object(server, "ymm4_get", AsyncMock(
                    return_value={"success": True, "currentFrame": 8, "preview_timeline_id": identity})), \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch({"action": "visual_qa", "end_frame": 0})
            self.assertFalse(result["success"])
            post.assert_not_awaited()

    async def test_legacy_receipts_are_checked_by_reading_the_playhead(self):
        for sampled in (0, 1):
            with self.subTest(sampled=sampled), patch.object(server, "ymm4_get", AsyncMock(
                    side_effect=[{"success": True, "currentFrame": frame}
                                 for frame in (2, sampled, 2)])) as get, \
                 patch.object(server, "ymm4_post", AsyncMock(return_value={
                     "success": True, "image": png("white")})):
                result = await server.dispatch({"action": "visual_qa", "end_frame": 0})
            self.assertEqual(result["passed"], sampled == 0)
            self.assertTrue(result["restored_position"])
            self.assertEqual(get.await_count, 3)

    async def test_rejects_too_many_samples_before_seek(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            for end in (1200, 2_147_483_647):
                with self.assertRaises(ValueError):
                    await server.dispatch({"action": "visual_qa", "end_frame": end})
        get.assert_not_awaited()

    async def test_always_samples_requested_final_frame(self):
        requests = []
        async def seek(_path, body, **_kwargs):
            frame = body["frame"]
            requests.append(frame)
            return {"success": True, "image": png("black" if frame == 65 else "white"),
                    "currentFrame": frame}

        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True, "currentFrame": 10,
                                                                        "totalFrames": 100})), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=seek)):
            result = await server.dispatch({"action": "visual_qa", "end_frame": 65,
                                            "black_as_error": True})
        self.assertEqual(requests, [0, 30, 60, 65, 10])
        black_issue = next(issue for issue in result["issues"] if issue["code"] == "BLACK_FRAME")
        self.assertEqual(black_issue["start_frame"], 65)
        self.assertEqual(black_issue["end_frame"], 65)
        self.assertFalse(result["passed"])

    def test_irregular_last_sample_has_exact_observed_end(self):
        black = visual_qa.thumbnail(png("black"))
        white = visual_qa.thumbnail(png("white"))
        result = visual_qa.inspect([(0, black), (30, black), (60, black), (65, white)],
                                   step_frames=30, min_static_frames=60)
        self.assertEqual(result["issues"][0]["end_frame"], 60)
        self.assertEqual(result["issues"][1]["end_frame"], 60)

    def test_invalid_image(self):
        with self.assertRaises(ValueError):
            visual_qa.thumbnail(base64.b64encode(b"not png").decode())

    def test_malformed_samples_cannot_produce_passing_qa(self):
        image = visual_qa.thumbnail(png("white"))
        for samples in ([(3, image), (3, image)], [(4, image), (2, image)],
                        [(0, image[:-1])], [(0, b"")]):
            with self.subTest(samples=samples), self.assertRaises(ValueError):
                visual_qa.inspect(samples, step_frames=30)

    def test_color_change_with_similar_luminance_is_not_static(self):
        red = visual_qa.thumbnail(png((255, 0, 0)))
        green = visual_qa.thumbnail(png((0, 130, 0)))
        self.assertNotEqual(red, green)
        result = visual_qa.inspect([(0, red), (30, green), (60, red), (90, green)],
                                   step_frames=30, min_static_frames=60)
        self.assertNotIn("STATIC_PREVIEW", [i["code"] for i in result["issues"]])

    def test_white_screen_is_warning_unless_requested_as_error(self):
        white = visual_qa.thumbnail(png("white"))
        black = visual_qa.thumbnail(png("black"))
        samples = [(0, white), (30, white), (60, black)]
        warning = visual_qa.inspect(samples, step_frames=30)
        self.assertTrue(warning["passed"])
        self.assertEqual(warning["issues"][0]["code"], "WHITE_FRAME")
        self.assertEqual(warning["issues"][0]["end_frame"], 30)
        error = visual_qa.inspect(samples, step_frames=30, white_as_error=True)
        self.assertFalse(error["passed"])
        self.assertEqual(error["issues"][0]["severity"], "error")


if __name__ == "__main__":
    unittest.main()
