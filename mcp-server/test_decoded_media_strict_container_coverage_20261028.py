"""Regressions for strict container head/tail coverage (#61)."""
import json
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import decoded_media_qa as qa


class StrictContainerCoverageTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.path = Path(directory.name) / "export.mp4"
        self.path.write_bytes(b"fake media " * 16)

    def inspect_tracks(self, streams, *, container_start="0", container_duration="4", **options):
        metadata = {"format": {"duration": container_duration, "start_time": container_start},
                    "streams": streams}

        def fake_run(command, timeout):
            if command[0] == "ffprobe":
                return subprocess.CompletedProcess(command, 0, json.dumps(metadata), "")
            return subprocess.CompletedProcess(command, 0, "", "")

        with patch.object(qa, "run", side_effect=fake_run):
            return qa.inspect(str(self.path), sample_seconds=4,
                              require_audio=any(
                                  stream["codec_type"] == "audio" for stream in streams),
                              **options)

    @staticmethod
    def codes(report):
        return {issue["code"] for issue in report["issues"]}

    def test_require_tracks_to_end_rejects_subsecond_tail_truncation(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "3.7"}],
            require_tracks_to_end=True)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_STREAM_ENDS_EARLY", self.codes(report))

    def test_require_tracks_to_end_allows_small_encoder_rounding(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "3.97"}],
            require_tracks_to_end=True)
        self.assertTrue(report["passed"], report)

    def test_default_track_tail_remains_advisory_for_short_gap(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "3.7"}])
        self.assertTrue(report["passed"], report)

    def test_strict_audio_gate_catches_unrendered_head(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "4"},
            {"codec_type": "audio", "start_time": "0.4", "duration": "3.6"}],
            max_silence_seconds=0.2)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_AUDIO_HEAD_GAP_EXCEEDED", self.codes(report))

    def test_strict_audio_gate_catches_unrendered_tail(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "4"},
            {"codec_type": "audio", "start_time": "0", "duration": "3.6"}],
            max_silence_seconds=0.2)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_AUDIO_TAIL_GAP_EXCEEDED", self.codes(report))

    def test_strict_video_gate_catches_unrendered_head(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0.4", "duration": "3.6"}],
            max_black_seconds=0.2)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_VIDEO_HEAD_GAP_EXCEEDED", self.codes(report))

    def test_strict_video_gate_catches_unrendered_tail(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "3.6"}],
            max_black_seconds=0.2)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_VIDEO_TAIL_GAP_EXCEEDED", self.codes(report))

    def test_staggered_tracks_cover_each_others_gaps(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0.5", "duration": "3.5"},
            {"codec_type": "video", "start_time": "0", "duration": "2"}],
            max_black_seconds=0.1)
        self.assertTrue(report["passed"], report)
        self.assertNotIn("EXPORT_VIDEO_HEAD_GAP_EXCEEDED", self.codes(report))
        self.assertNotIn("EXPORT_VIDEO_TAIL_GAP_EXCEEDED", self.codes(report))

    def test_missing_track_timing_fails_closed_without_inventing_a_gap(self):
        report = self.inspect_tracks([
            {"codec_type": "video"}], max_black_seconds=0.1)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_VIDEO_COVERAGE_UNVERIFIABLE", self.codes(report))
        self.assertNotIn("EXPORT_VIDEO_HEAD_GAP_EXCEEDED", self.codes(report))

    def test_small_gap_within_tolerance_is_allowed(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0.12", "duration": "3.88"}],
            max_black_seconds=0.1)
        self.assertTrue(report["passed"], report)

    def test_coverage_accepts_a_gap_at_the_exact_tolerance(self):
        cases = (
            ("head", "10", [{"start_time": "10.15", "duration": "3.85"}], 0.1),
            ("tail", "0", [{"start_time": "0", "duration": "3.8"}], 0.15),
            ("internal", "0", [{"start_time": "0", "duration": "2"},
                               {"start_time": "2.2", "duration": "1.8"}], 0.15),
        )
        for gap, origin, intervals, limit in cases:
            for kind, option in (("video", "max_black_seconds"),
                                 ("audio", "max_silence_seconds")):
                with self.subTest(gap=gap, kind=kind):
                    streams = [{"codec_type": kind, **interval} for interval in intervals]
                    if kind == "audio":
                        streams.insert(0, {"codec_type": "video", "start_time": origin, "duration": "4"})
                    report = self.inspect_tracks(streams, container_start=origin, **{option: limit})
                    self.assertTrue(report["passed"], report["issues"])

    def test_coverage_rejects_a_gap_just_above_the_tolerance(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "3.799999"}],
            max_black_seconds=0.15)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_VIDEO_TAIL_GAP_EXCEEDED", self.codes(report))

    def test_tracks_touching_container_bounds_without_overlap_are_rejected(self):
        cases = (
            ("0.2", "0.1", "0.3", "0.04"),
            ("0.3", "0.1", "0.1", "0.2"),
        )
        for origin, duration, track_start, track_length in cases:
            for kind in ("video", "audio"):
                with self.subTest(origin=origin, track_start=track_start, kind=kind):
                    streams = [{"codec_type": kind, "start_time": track_start, "duration": track_length}]
                    if kind == "audio":
                        streams.insert(0, {"codec_type": "video", "start_time": origin,
                                           "duration": duration})
                    report = self.inspect_tracks(streams, container_start=origin, container_duration=duration)
                    self.assertFalse(report["success"], report)
                    self.assertEqual(report["error_code"], "EXPORT_PROBE_FAILED")

    def test_tracks_overlapping_container_bounds_remain_valid(self):
        for track_start, track_length in (("0.29", "0.02"), ("0.1", "0.11")):
            with self.subTest(track_start=track_start):
                report = self.inspect_tracks([
                    {"codec_type": "video", "start_time": "0.2", "duration": "0.1"},
                    {"codec_type": "audio", "start_time": track_start, "duration": track_length},
                ], container_start="0.2", container_duration="0.1")
                self.assertTrue(report["passed"], report)

    def test_large_container_origin_rejects_track_at_exact_end(self):
        origin = "1000000000000.000001"
        duration = "0.123456"
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": origin, "duration": duration},
            {"codec_type": "audio", "start_time": "1000000000000.123457", "duration": "0.01"},
        ], container_start=origin, container_duration=duration)
        self.assertEqual(report.get("error_code"), "EXPORT_PROBE_FAILED", report)

    def test_large_container_origin_distinguishes_last_microsecond_of_overlap(self):
        origin = "1000000000000.000001"
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": origin, "duration": "0.1"},
            {"codec_type": "audio", "start_time": "1000000000000.1", "duration": "0.04"},
        ], container_start=origin, container_duration="0.1")
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["audio_details"][0]["start_seconds"], 0.099999)

    def test_large_container_origin_preserves_a_microsecond_above_gap_tolerance(self):
        origin = "1000000000000.000000"
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": origin, "duration": "4"},
            {"codec_type": "audio", "start_time": "1000000000000.200001", "duration": "3.8"},
        ], container_start=origin, max_silence_seconds=0.15)
        self.assertFalse(report["passed"], report)
        gap = next(issue for issue in report["issues"]
                   if issue["code"] == "EXPORT_AUDIO_HEAD_GAP_EXCEEDED")
        self.assertEqual(gap["missing_head_seconds"], 0.200001)

    def test_out_of_range_timestamp_exponent_is_rejected(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "1e-999999999", "duration": "4"},
        ])
        self.assertEqual(report.get("error_code"), "EXPORT_PROBE_FAILED", report)

    def test_video_gap_between_staggered_tracks_is_blocking(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "1"},
            {"codec_type": "video", "start_time": "3", "duration": "1"}],
            max_black_seconds=0.2)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_VIDEO_INTERNAL_GAP_EXCEEDED", self.codes(report))

    def test_audio_gap_between_staggered_tracks_is_blocking(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "4"},
            {"codec_type": "audio", "start_time": "0", "duration": "1"},
            {"codec_type": "audio", "start_time": "3", "duration": "1"}],
            max_silence_seconds=0.2)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_AUDIO_INTERNAL_GAP_EXCEEDED", self.codes(report))

    def test_overlapping_audio_tracks_have_no_internal_gap(self):
        report = self.inspect_tracks([
            {"codec_type": "video", "start_time": "0", "duration": "4"},
            {"codec_type": "audio", "start_time": "0", "duration": "3"},
            {"codec_type": "audio", "start_time": "2", "duration": "2"}],
            max_silence_seconds=0.2)
        self.assertTrue(report["passed"], report)
        self.assertNotIn("EXPORT_AUDIO_INTERNAL_GAP_EXCEEDED", self.codes(report))


if __name__ == "__main__":
    unittest.main()
