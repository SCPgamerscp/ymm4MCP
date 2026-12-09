"""Regression tests for opt-in export codec and signal-quality gates (#61)."""
import json
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import decoded_media_qa as qa


class ExportQualityGateTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.video = Path(directory.name) / "export.mp4"
        self.video.write_bytes(b"test export media " * 8)

    def inspect(self, *, video_codec="h264", audio_codec="aac", include_audio=True,
                video_log="", audio_log="", video_frames=None,
                audio_channels=2, full_audio_log=None, **options):
        streams = [{"codec_type": "video", "start_time": "0",
                    "duration": "4"}]
        if video_frames is not None:
            streams[0]["nb_frames"] = video_frames
        if video_codec is not None:
            streams[0]["codec_name"] = video_codec
        if include_audio:
            audio = {"codec_type": "audio", "start_time": "0",
                     "duration": "4"}
            if audio_channels is not None:
                audio["channels"] = audio_channels
            if audio_codec is not None:
                audio["codec_name"] = audio_codec
            streams.append(audio)
        metadata = {"format": {"duration": "4", "start_time": "0"},
                    "streams": streams}

        def fake_run(command, timeout):
            if command[0] == "ffprobe":
                return subprocess.CompletedProcess(command, 0, json.dumps(metadata), "")
            is_audio = "0:a:0" in command
            if is_audio and "-ss" not in command and full_audio_log is not None:
                return subprocess.CompletedProcess(command, 0, "", full_audio_log)
            return subprocess.CompletedProcess(
                command, 0, "", audio_log if is_audio else video_log)

        with patch.object(qa, "run", side_effect=fake_run):
            return qa.inspect(str(self.video), sample_seconds=4,
                              require_audio=include_audio, **options)

    def test_expected_video_codec_accepts_matching_track(self):
        report = self.inspect(expected_video_codec="h264")
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["video_details"][0]["codec"], "h264")

    def test_full_audio_peak_requires_every_declared_channel(self):
        sample = "Channel: 1\nPeak level dB: -9\nChannel: 2\nPeak level dB: -10"
        for incomplete in ("", "Channel: 1\nPeak level dB: -9",
                           sample + "\nPeak level dB: nan"):
            with self.subTest(log=incomplete):
                report = self.inspect(audio_log=sample, full_audio_log=incomplete,
                                      max_audio_peak_dbfs=-6,
                                      full_decode=True, full_signal_scan=True)
                self.assertFalse(report["passed"], report)
                self.assertIn("EXPORT_FULL_AUDIO_PEAK_UNVERIFIABLE",
                              {issue["code"] for issue in report["issues"]})
                self.assertEqual(report["full_audio_peaks"], [])

    def test_full_stereo_scan_rejects_unverifiable_channel_measurements(self):
        sample = "Channel: 1\nPeak level dB: -9\nChannel: 2\nPeak level dB: -10"
        for full_log in ("", "Channel: 1\nPeak level dB: -9", sample + "\nChannel: 3"):
            with self.subTest(full_log=full_log):
                report = self.inspect(audio_log=sample, full_audio_log=full_log,
                                      max_stereo_imbalance_db=12,
                                      full_decode=True, full_signal_scan=True)
                self.assertFalse(report["passed"], report)
                self.assertIn("EXPORT_FULL_STEREO_METRICS_UNAVAILABLE",
                              {issue["code"] for issue in report["issues"]})
                self.assertEqual(report["full_stereo_peaks"], [])

    def test_full_stereo_scan_rejects_one_silent_channel_with_both_peak_gates(self):
        sample = "Channel: 1\nPeak level dB: -9\nChannel: 2\nPeak level dB: -10"
        full_log = "Channel: 1\nPeak level dB: -9\nChannel: 2\nPeak level dB: -inf"
        report = self.inspect(audio_log=sample, full_audio_log=full_log,
                              max_stereo_imbalance_db=120, max_audio_peak_dbfs=-6,
                              full_decode=True, full_signal_scan=True)
        self.assertFalse(report["passed"], report)
        self.assertEqual(report["full_stereo_peaks"], [{
            "stream_ordinal": 0, "left_peak_dbfs": -9.0,
            "right_peak_dbfs": None, "difference_db": None,
        }])
        self.assertEqual(report["full_audio_peaks"], [{"stream_ordinal": 0, "peak_dbfs": -9.0}])
        self.assertIn("EXPORT_FULL_STEREO_IMBALANCE_EXCEEDED",
                      {issue["code"] for issue in report["issues"]})

    def test_expected_video_codec_rejects_mismatch_and_missing(self):
        for codec, code in (("hevc", "EXPORT_VIDEO_CODEC_MISMATCH"),
                            (None, "EXPORT_VIDEO_CODEC_UNKNOWN")):
            with self.subTest(codec=codec):
                report = self.inspect(video_codec=codec, expected_video_codec="h264")
                self.assertFalse(report["passed"], report)
                self.assertIn(code, {i["code"] for i in report["issues"]})

    def test_expected_audio_codec_rejects_mismatch_and_missing(self):
        for codec, code in (("opus", "EXPORT_AUDIO_CODEC_MISMATCH"),
                            (None, "EXPORT_AUDIO_CODEC_UNKNOWN")):
            with self.subTest(codec=codec):
                report = self.inspect(audio_codec=codec, expected_audio_codec="aac")
                self.assertFalse(report["passed"], report)
                self.assertIn(code, {i["code"] for i in report["issues"]})

    def test_expected_audio_codec_requires_an_audio_track(self):
        report = self.inspect(include_audio=False, expected_audio_codec="aac")
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_AUDIO_STREAM_MISSING",
                      {i["code"] for i in report["issues"]})

    def test_invalid_codec_metadata_fails_closed(self):
        for codec in ("H264", "h264 extra", "😀"):
            with self.subTest(codec=codec):
                report = self.inspect(video_codec=codec)
                self.assertEqual(report.get("error_code"), "EXPORT_PROBE_FAILED")

    def test_black_duration_gate_rejects_observed_black_frames(self):
        report = self.inspect(include_audio=False, max_black_seconds=1.0,
                              video_log="black_start: 0 black_end: 2 black_duration: 2")
        self.assertFalse(report["passed"], report)
        self.assertEqual(report["verification_scope"], "incomplete")
        self.assertIn("EXPORT_BLACK_DURATION_EXCEEDED",
                      {i["code"] for i in report["issues"]})

    def test_silence_duration_gate_rejects_observed_long_silence(self):
        report = self.inspect(max_silence_seconds=1.0,
                              audio_log="silence_start: 0 silence_end: 2 silence_duration: 2")
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_SILENCE_DURATION_EXCEEDED",
                      {i["code"] for i in report["issues"]})

    def test_freeze_duration_gate_rejects_observed_freeze(self):
        report = self.inspect(include_audio=False, max_freeze_seconds=2.0,
                              video_log="freeze_start: 0 freeze_end: 3 freeze_duration: 3")
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_FREEZE_DURATION_EXCEEDED",
                      {i["code"] for i in report["issues"]})

    def test_quality_gate_preserves_warning_only_default(self):
        report = self.inspect(include_audio=False,
                              video_log="black_start: 0 black_end: 2 black_duration: 2")
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["signal_scope"], "sampled_only")

    def test_strict_audio_metrics_rejects_unmeasured_audio(self):
        report = self.inspect(require_audio_peak_metrics=True)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_SAMPLE_AUDIO_METRICS_UNAVAILABLE",
                      {i["code"] for i in report["issues"]})

    def test_strict_audio_metrics_accepts_valid_silence_measurement(self):
        report = self.inspect(require_audio_peak_metrics=True,
                              audio_log="Overall\nPeak level dB: -inf")
        self.assertTrue(report["passed"], report)

    def test_invalid_quality_gate_arguments_rejected_before_ffprobe(self):
        for options in ({"expected_video_codec": "H264"},
                        {"expected_audio_codec": "aac", "expected_audio_streams": 0,
                         "require_audio": False},
                        {"max_black_seconds": True},
                        {"max_silence_seconds": -1},
                        {"max_freeze_seconds": float("inf")},
                        {"require_audio_peak_metrics": 1}):
            with self.subTest(options=options), self.assertRaises(ValueError):
                # Pass require_audio only once, through the fixture helper.
                require_audio = options.pop("require_audio", None)
                if require_audio is None:
                    self.inspect(**options)
                else:
                    self.inspect(include_audio=require_audio, **options)

    def test_expected_video_frame_count_checks_all_tracks(self):
        report = self.inspect(video_frames="120", expected_video_frames=120)
        self.assertTrue(report["passed"], report)
        for frames, code in (("119", "EXPORT_VIDEO_FRAME_COUNT_MISMATCH"),
                             (None, "EXPORT_VIDEO_FRAME_COUNT_UNKNOWN")):
            with self.subTest(frames=frames):
                report = self.inspect(video_frames=frames, expected_video_frames=120)
                self.assertFalse(report["passed"], report)
                self.assertIn(code, {i["code"] for i in report["issues"]})

    def test_full_decode_checks_observed_frame_count_for_each_track(self):
        metadata = {"format": {"duration": "4"}, "streams": [
            {"index": index, "codec_type": "video", "start_time": "0",
             "duration": "4", "nb_frames": "120"} for index in (0, 1)
        ]}
        for progress, actual in (("frame=119\nprogress=end\n", 119),
                                 ("frame=120\nprogress=continue\nprogress=end\n", None),
                                 ("frame=120\nframe=119\nprogress=end\n", None)):
            with self.subTest(progress=progress):
                counted = []

                def run(command, timeout):
                    if command[0] == "ffprobe":
                        return subprocess.CompletedProcess(command, 0, json.dumps(metadata), "")
                    output = ""
                    if "-progress" in command:
                        selector = command[command.index("-map") + 1]
                        counted.append(selector)
                        output = (
                            "frame=30\nprogress=continue\nframe=  120\nprogress=end\n"
                            if selector == "0:v:0" else progress
                        )
                    return subprocess.CompletedProcess(command, 0, output, "")

                with patch.object(qa, "run", side_effect=run):
                    report = qa.inspect(str(self.video), require_audio=False, full_decode=True,
                                        expected_video_frames=120)
                self.assertFalse(report["passed"], report)
                self.assertEqual(counted, ["0:v:0", "0:v:1"])
                self.assertEqual(report["video_details"][0]["decoded_frames"], 120)
                failure = next(issue for issue in report["issues"]
                               if issue["code"].startswith("EXPORT_VIDEO_FRAME_COUNT_"))
                self.assertEqual(failure["stream_ordinal"], 1)
                self.assertEqual(failure["actual"], actual)
                self.assertEqual(failure["basis"], "decoded")

    def test_audio_peak_ceiling_blocks_loud_samples(self):
        report = self.inspect(max_audio_peak_dbfs=-1.0,
                              audio_log="Overall\nPeak level dB: -0.05")
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_SAMPLE_AUDIO_PEAK_TOO_HIGH",
                      {i["code"] for i in report["issues"]})

    def test_audio_peak_floor_blocks_quiet_and_silent_samples(self):
        for log in ("Overall\nPeak level dB: -45",
                    "Overall\nPeak level dB: -inf"):
            with self.subTest(log=log):
                report = self.inspect(min_audio_peak_dbfs=-20, audio_log=log)
                self.assertFalse(report["passed"], report)
                self.assertIn("EXPORT_SAMPLE_AUDIO_PEAK_TOO_LOW",
                              {i["code"] for i in report["issues"]})

    def test_peak_gate_rejects_missing_measurement(self):
        report = self.inspect(max_audio_peak_dbfs=-1.0)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_SAMPLE_AUDIO_PEAK_UNVERIFIABLE",
                      {i["code"] for i in report["issues"]})

    def test_sample_peak_ceiling_rejects_incomplete_evidence_below_the_limit(self):
        for log in ("Channel: 1\nPeak level dB: -12",
                    "Channel: 1\nPeak level dB: -12\nChannel: 2",
                    "Overall\nPeak level dB: -12\nOverall"):
            with self.subTest(log=log):
                report = self.inspect(max_audio_peak_dbfs=-6, audio_log=log)
                self.assertFalse(report["passed"], report)
                self.assertIn("EXPORT_SAMPLE_AUDIO_PEAK_UNVERIFIABLE",
                              {issue["code"] for issue in report["issues"]})

    def test_sample_peak_ceiling_accepts_complete_channel_or_overall_evidence(self):
        for log in ("Channel: 1\nPeak level dB: -12\nChannel: 2\nPeak level dB: -9",
                    "Overall\nPeak level dB: -9",
                    "Overall\nPeak level dB: -inf"):
            with self.subTest(log=log):
                report = self.inspect(max_audio_peak_dbfs=-6, audio_log=log)
                self.assertTrue(report["passed"], report)

    def test_stereo_balance_gate_rejects_unbalanced_channels(self):
        log = ("Channel: 1\nPeak level dB: -5\n"
               "Channel: 2\nPeak level dB: -30\n"
               "Overall\nPeak level dB: -5")
        report = self.inspect(max_stereo_imbalance_db=12, audio_log=log)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_SAMPLE_STEREO_IMBALANCE_EXCEEDED",
                      {i["code"] for i in report["issues"]})

    def test_stereo_balance_gate_requires_channel_measurements(self):
        report = self.inspect(max_stereo_imbalance_db=12,
                              audio_log="Overall\nPeak level dB: -5")
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_SAMPLE_STEREO_METRICS_UNAVAILABLE",
                      {i["code"] for i in report["issues"]})

    def test_stereo_balance_gate_requires_exactly_two_observed_channels(self):
        stereo_log = "Channel: 1\nPeak level dB: -5\nChannel: 2\nPeak level dB: -6"
        report = self.inspect(max_stereo_imbalance_db=12, audio_log=stereo_log)
        self.assertTrue(report["passed"], report)

        contradictory_log = stereo_log + "\nChannel: 3"
        report = self.inspect(audio_log=contradictory_log)
        self.assertTrue(report["passed"], report)
        report = self.inspect(max_stereo_imbalance_db=12, audio_log=contradictory_log)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_SAMPLE_STEREO_METRICS_UNAVAILABLE",
                      {issue["code"] for issue in report["issues"]})

    def test_stereo_gate_rejects_unknown_or_mono_layout(self):
        for channels in (None, 1):
            with self.subTest(channels=channels):
                report = self.inspect(max_stereo_imbalance_db=12,
                                      audio_channels=channels)
                self.assertFalse(report["passed"], report)
                self.assertIn("EXPORT_SAMPLE_STEREO_CHANNELS_UNVERIFIABLE",
                              {i["code"] for i in report["issues"]})

    def test_audio_quality_options_require_audio_even_if_optional(self):
        for option in ({"max_audio_peak_dbfs": -1},
                       {"min_audio_peak_dbfs": -30},
                       {"max_stereo_imbalance_db": 12},
                       {"require_audio_peak_metrics": True}):
            with self.subTest(option=option):
                report = self.inspect(include_audio=False, **option)
                self.assertFalse(report["passed"], report)
                self.assertIn("EXPORT_AUDIO_STREAM_MISSING",
                              {i["code"] for i in report["issues"]})

    def test_additional_gate_arguments_are_strict(self):
        for options in ({"expected_video_frames": True},
                        {"expected_video_frames": 0},
                        {"min_audio_peak_dbfs": float("nan")},
                        {"max_audio_peak_dbfs": -130},
                        {"max_stereo_imbalance_db": -1},
                        {"min_audio_peak_dbfs": -1,
                         "max_audio_peak_dbfs": -10}):
            with self.subTest(options=options), self.assertRaises(ValueError):
                self.inspect(**options)


if __name__ == "__main__":
    unittest.main()
