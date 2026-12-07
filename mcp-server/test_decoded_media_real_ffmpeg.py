"""Real FFmpeg/ffprobe end-to-end regression for completed-export QA (#61).

Mocked subprocess tests cannot detect broken filter options, incompatible
stream selectors, or incorrect parsing of actual FFmpeg diagnostic output.
This creates a tiny disposable MP4; it never needs a running YMM4 instance.
"""
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

import decoded_media_qa as qa


@unittest.skipUnless(shutil.which("ffmpeg") and shutil.which("ffprobe"),
                     "real media QA requires ffmpeg and ffprobe on PATH")
class RealFfmpegExportQaTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.directory = tempfile.TemporaryDirectory()
        cls.addClassCleanup(cls.directory.cleanup)
        cls.video = Path(cls.directory.name) / "black-and-silent.mp4"
        # MPEG-4 Part 2 and AAC are widely available in stock FFmpeg builds.
        # All-black video and silent stereo audio deliberately exercise both
        # signal detectors without relying on platform-specific encoders.
        command = [
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=black:s=64x64:r=10:d=3",
            "-f", "lavfi", "-i", "anullsrc=r=48000:cl=stereo",
            "-t", "3", "-c:v", "mpeg4", "-q:v", "5", "-c:a", "aac",
            "-movflags", "+faststart", str(cls.video),
        ]
        subprocess.run(command, check=True, capture_output=True, timeout=30)
        if cls.video.stat().st_size <= 0:
            raise AssertionError("FFmpeg did not create a media fixture")

    def inspect(self, **kwargs):
        options = dict(
            sample_seconds=3, expected_duration_seconds=3.0,
            duration_tolerance_seconds=0.25,
            expected_width=64, expected_height=64, expected_fps=10,
            fps_tolerance=0, expected_audio_sample_rate=48000,
            expected_audio_channels=2, expected_video_streams=1,
            expected_audio_streams=1,
        )
        options.update(kwargs)
        return qa.inspect(str(self.video), **options)

    def test_real_full_decode_and_black_silence_detection(self):
        report = self.inspect(full_decode=True)
        self.assertTrue(report["passed"], report)
        self.assertTrue(report["fully_decoded"], report)
        self.assertEqual(report["verification_scope"], "full_audio_video_decode")
        self.assertEqual(report["resolution"], "64x64")
        self.assertEqual(report["video_streams"], 1)
        self.assertEqual(report["audio_streams"], 1)
        # Real filter logs (not fabricated mock strings) must be understood.
        self.assertTrue(report["black_frames"], report)
        self.assertTrue(report["long_silences"], report)
        self.assertIn("EXPORT_SAMPLE_BLACK_FRAMES",
                      {issue["code"] for issue in report["issues"]})
        self.assertIn("EXPORT_SAMPLE_LONG_SILENCE",
                      {issue["code"] for issue in report["issues"]})

    def test_expected_duration_accepts_exact_decimal_tolerance(self):
        for expected, passed in ((2.9, True), (3.1, True),
                                 (2.899999, False), (3.100001, False)):
            with self.subTest(expected=expected):
                report = self.inspect(expected_duration_seconds=expected,
                                      duration_tolerance_seconds=0.1)
                self.assertEqual(report["passed"], passed, report)
                codes = {issue["code"] for issue in report["issues"]}
                self.assertEqual("EXPORT_DURATION_MISMATCH" in codes, not passed, report)

    def test_required_audio_tail_accepts_exact_fifty_millisecond_gap(self):
        for duration, passed in (("1.15", True), ("1.14998", False)):
            with self.subTest(audio_duration=duration):
                path = Path(self.directory.name) / f"tail-{duration}.mov"
                subprocess.run([
                    "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
                    "-f", "lavfi", "-i", "color=c=blue:s=64x64:r=10:d=1.2",
                    "-f", "lavfi", "-i",
                    f"sine=frequency=440:sample_rate=48000:d={duration}",
                    "-c:v", "mpeg4", "-c:a", "pcm_s16le", str(path),
                ], check=True, capture_output=True, timeout=30)

                report = qa.inspect(str(path), sample_seconds=1,
                                    require_tracks_to_end=True)
                self.assertEqual(report["passed"], passed, report)
                codes = {issue["code"] for issue in report["issues"]}
                self.assertEqual("EXPORT_STREAM_ENDS_EARLY" in codes, not passed, report)

    def test_first_audio_sample_decodes_when_video_starts_after_the_window(self):
        path = Path(self.directory.name) / "audio-before-video.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-itsoffset", "1.3", "-f", "lavfi", "-i", "color=c=blue:s=64x64:r=10:d=2",
            "-f", "lavfi", "-i", "sine=frequency=1000:sample_rate=48000:d=4",
            "-c:v", "mpeg4", "-c:a", "aac", str(path),
        ], check=True, capture_output=True, timeout=30)
        report = qa.inspect(str(path), sample_seconds=1, duration_tolerance_seconds=2,
                            expected_video_streams=1, expected_audio_streams=1)
        self.assertTrue(report["passed"], report)
        self.assertTrue(any(peak["sample_start_seconds"] == 0
                            for peak in report["audio_peaks"]), report)

    def test_full_decode_counts_vfr_frames_without_container_metadata(self):
        path = Path(self.directory.name) / "variable-frame-rate.mkv"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-v", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=blue:s=64x64:r=10:d=3",
            "-vf", r"select=not(eq(mod(n\,3)\,1))", "-fps_mode", "vfr",
            "-c:v", "mpeg4", str(path),
        ], check=True, capture_output=True, timeout=30)
        sampled = qa.inspect(str(path), require_audio=False, expected_video_frames=20)
        self.assertIn("EXPORT_VIDEO_FRAME_COUNT_UNKNOWN",
                      {issue["code"] for issue in sampled["issues"]})
        report = qa.inspect(str(path), require_audio=False, expected_video_frames=20,
                            full_decode=True)
        self.assertTrue(report["passed"], report)
        self.assertIsNone(report["video_details"][0]["reported_frames"])
        self.assertEqual(report["video_details"][0]["decoded_frames"], 20)

    def test_middle_audio_sample_before_video_reports_silence_at_export_time(self):
        path = Path(self.directory.name) / "audio-lead-in-with-middle-silence.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-itsoffset", "4.5", "-f", "lavfi", "-i", "color=c=blue:s=64x64:r=10:d=1.5",
            "-f", "lavfi", "-i",
            "aevalsrc='if(between(t,2.65,3.35),0,0.1*sin(2*PI*440*t))':s=48000:d=6",
            "-c:v", "mpeg4", "-c:a", "aac", str(path),
        ], check=True, capture_output=True, timeout=30)

        report = qa.inspect(str(path), sample_seconds=1, max_silence_seconds=0.5)

        self.assertTrue(report["success"], report)
        codes = {issue["code"] for issue in report["issues"]}
        self.assertNotIn("EXPORT_DECODE_FAILED", codes, report)
        self.assertIn("EXPORT_SILENCE_DURATION_EXCEEDED", codes, report)
        self.assertFalse(report["passed"], report)
        self.assertEqual(len(report["long_silences"]), 1, report)
        silence = report["long_silences"][0]
        self.assertEqual(silence["sample_start_seconds"], 2.5)
        self.assertAlmostEqual(silence["video_start_seconds"], 2.65, delta=0.02)
        self.assertAlmostEqual(silence["video_end_seconds"], 3.35, delta=0.02)
        relaxed = qa.inspect(str(path), sample_seconds=1, max_silence_seconds=0.8)
        self.assertTrue(relaxed["passed"], relaxed)

    def test_real_probe_finds_video_dimensions_after_long_audio_lead_in(self):
        path = Path(self.directory.name) / "late-video-dimensions.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-itsoffset", "7", "-f", "lavfi", "-i", "color=c=blue:s=64x64:r=10:d=3",
            "-f", "lavfi", "-i", "sine=frequency=440:sample_rate=48000:d=10",
            "-c:v", "mpeg4", "-c:a", "aac", str(path),
        ], check=True, capture_output=True, timeout=30)

        report = qa.inspect(str(path), sample_seconds=1, full_decode=True,
                            expected_width=64, expected_height=64)

        self.assertTrue(report["passed"], report)
        self.assertTrue(report["fully_decoded"], report)
        self.assertEqual(report["resolution"], "64x64")
        self.assertEqual(report["video_details"][0]["start_seconds"], 7)
        self.assertIn(4.5, [peak["sample_start_seconds"] for peak in report["audio_peaks"]])

    def test_sampled_silence_limit_counts_contiguous_one_second_windows(self):
        report = self.inspect(sample_seconds=1, max_silence_seconds=2)

        self.assertEqual(report["signal_scope"], "sampled_only")
        self.assertFalse(report["passed"], report)
        self.assertEqual([(event["video_start_seconds"], event["video_end_seconds"])
                          for event in report["long_silences"]], [(0.0, 3.0)])
        self.assertIn("EXPORT_SILENCE_DURATION_EXCEEDED",
                      {issue["code"] for issue in report["issues"]})
        self.assertTrue(self.inspect(sample_seconds=1, max_silence_seconds=3)["passed"])

    def test_silence_gate_detects_a_gap_between_audio_packets(self):
        path = Path(self.directory.name) / "audio-timestamp-gap.mov"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "testsrc2=s=64x64:r=10:d=8",
            "-f", "lavfi", "-i", "sine=frequency=440:sample_rate=48000:d=6.6",
            "-af", "asetpts='PTS+if(gte(T,1.3),1.4/TB,0)'",
            # Fragment timestamps expose the gap without depending on how
            # an AAC encoder or decoder fills irregular packet durations.
            "-c:v", "mpeg4", "-g", "1", "-c:a", "pcm_s16le",
            "-movflags", "+frag_keyframe+empty_moov+default_base_moof", str(path),
        ], check=True, capture_output=True, timeout=30)

        short_samples = qa.inspect(str(path), sample_seconds=1, max_silence_seconds=0.5)
        self.assertTrue(short_samples["passed"], short_samples)
        for full_scan, sample_seconds in ((False, 8), (True, 1)):
            with self.subTest(full_scan=full_scan):
                report = qa.inspect(str(path), sample_seconds=sample_seconds,
                                    full_decode=full_scan, full_signal_scan=full_scan,
                                    max_silence_seconds=0.5)
                self.assertTrue(report["success"], report)
                self.assertFalse(report["passed"], report)
                self.assertIn("EXPORT_SILENCE_DURATION_EXCEEDED",
                              {issue["code"] for issue in report["issues"]})
                self.assertEqual(len(report["long_silences"]), 1, report)
                silence = report["long_silences"][0]
                self.assertAlmostEqual(silence["video_start_seconds"], 1.3, delta=0.05)
                self.assertAlmostEqual(silence["video_end_seconds"], 2.7, delta=0.05)

    def test_sampled_black_limit_counts_short_fragments_across_windows(self):
        video = Path(self.directory.name) / "black-across-windows.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=20:d=2",
            "-vf", "drawbox=c=black:t=fill:enable='gte(t,0.85)*lt(t,1.95)'",
            "-c:v", "mpeg4", "-q:v", "5", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(require_audio=False, sample_seconds=1)
        report = qa.inspect(str(video), max_black_seconds=1, **options)

        self.assertFalse(report["passed"], report)
        self.assertEqual(report["signal_scope"], "sampled_only")
        self.assertEqual([(event["video_start_seconds"], event["video_end_seconds"])
                          for event in report["black_frames"]], [(0.85, 1.95)])
        self.assertIn("EXPORT_BLACK_DURATION_EXCEEDED",
                      {issue["code"] for issue in report["issues"]})
        self.assertTrue(qa.inspect(str(video), max_black_seconds=1.1, **options)["passed"])

    def test_sampled_silence_limit_counts_short_fragments_across_windows(self):
        video = Path(self.directory.name) / "silence-across-windows.mov"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=20:d=2",
            "-f", "lavfi", "-i",
            "aevalsrc='if(gte(t,0.85)*lt(t,1.95),0,0.1*sin(2*PI*440*t))':s=48000:d=2",
            "-c:v", "mpeg4", "-q:v", "5", "-c:a", "pcm_s16le", str(video),
        ], check=True, capture_output=True, timeout=30)
        report = qa.inspect(str(video), sample_seconds=1, max_silence_seconds=1)

        self.assertFalse(report["passed"], report)
        self.assertEqual(report["signal_scope"], "sampled_only")
        self.assertEqual(len(report["long_silences"]), 1, report)
        interval = report["long_silences"][0]
        self.assertAlmostEqual(interval["video_start_seconds"], 0.85, places=3)
        self.assertAlmostEqual(interval["video_end_seconds"], 1.95, places=3)
        self.assertIn("EXPORT_SILENCE_DURATION_EXCEEDED",
                      {issue["code"] for issue in report["issues"]})
        self.assertTrue(qa.inspect(str(video), sample_seconds=1,
                                   max_silence_seconds=1.12)["passed"])

    def test_real_media_expected_format_mismatch_blocks_acceptance(self):
        report = self.inspect(expected_width=128)
        self.assertFalse(report["passed"], report)
        self.assertIn("EXPORT_VIDEO_FORMAT_MISMATCH",
                      {issue["code"] for issue in report["issues"]})
        self.assertFalse(report["fully_decoded"])

    def test_explicit_silence_gate_detects_submillisecond_pcm_dropout(self):
        video = Path(self.directory.name) / "short-pcm-dropout.mov"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=2",
            "-f", "lavfi", "-i",
            "aevalsrc='if(between(n,47988,48011)+between(n,60000,60023),0,0.25)':s=48000:d=2",
            "-c:v", "mpeg4", "-q:v", "5", "-c:a", "pcm_s16le", str(video),
        ], check=True, capture_output=True, timeout=30)

        for full_signal_scan in (False, True):
            with self.subTest(full_signal_scan=full_signal_scan):
                options = dict(sample_seconds=1, full_decode=full_signal_scan,
                               full_signal_scan=full_signal_scan)
                report = qa.inspect(str(video), max_silence_seconds=0.0004, **options)
                self.assertFalse(report["passed"], report)
                dropouts = [issue for issue in report["issues"]
                            if issue["code"] == "EXPORT_SILENCE_DURATION_EXCEEDED"]
                self.assertEqual(sorted(
                    (issue["video_start_seconds"], issue["video_end_seconds"],
                     issue["duration_seconds"]) for issue in dropouts
                ), [(0.99975, 1.00025, 0.0005), (1.25, 1.2505, 0.0005)], report)
                self.assertTrue(qa.inspect(str(video), max_silence_seconds=0.0005,
                                           **options)["passed"])


    def test_full_signal_scan_detects_blackout_between_sample_windows(self):
        # With 2s samples at 0, 7 and 14, a black segment at 4-6s
        # is invisible to sampling even when full_decode=True.
        # The opt-in signal pass must find it in the *entire* decoded movie.
        video = Path(self.directory.name) / "middle-blackout.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=16",
            "-vf", "drawbox=c=black:t=fill:enable='between(t,4,6)'",
            "-c:v", "mpeg4", "-q:v", "5", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(require_audio=False, sample_seconds=2, full_decode=True)
        sampled = qa.inspect(str(video), **options)
        self.assertTrue(sampled["passed"], sampled)
        self.assertEqual(sampled["signal_scope"], "sampled_only")
        self.assertFalse(any(3.5 <= event["video_start_seconds"] <= 6.5
                             for event in sampled["black_frames"]), sampled)

        scanned = qa.inspect(str(video), full_signal_scan=True, **options)
        self.assertTrue(scanned["passed"], scanned)
        self.assertTrue(scanned["fully_decoded"], scanned)
        self.assertEqual(scanned["signal_scope"], "full")
        self.assertEqual(scanned["samples"], sampled["samples"])
        self.assertTrue(any(3.5 <= event["video_start_seconds"] <= 4.5
                            and event["video_end_seconds"] >= 6
                            for event in scanned["black_frames"]), scanned)


    def test_full_signal_scan_checks_peak_outside_sample_windows(self):
        video = Path(self.directory.name) / "peak-between-samples.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=16",
            "-f", "lavfi", "-i",
            "aevalsrc='if(between(t,4,6),0.8,0.05)*sin(2*PI*440*t)':s=48000:d=16",
            "-c:v", "mpeg4", "-q:v", "5", "-c:a", "aac", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(sample_seconds=2, full_decode=True, max_audio_peak_dbfs=-6)
        sampled = qa.inspect(str(video), **options)
        self.assertTrue(sampled["passed"], sampled)
        self.assertLess(sampled["audio_peak_db"], -6)

        scanned = qa.inspect(str(video), full_signal_scan=True, **options)
        self.assertFalse(scanned["passed"], scanned)
        failures = [issue for issue in scanned["issues"]
                    if issue["code"] == "EXPORT_FULL_AUDIO_PEAK_TOO_HIGH"]
        self.assertEqual(len(failures), 1, scanned)
        self.assertEqual(failures[0]["stream_ordinal"], 0)
        self.assertGreater(failures[0]["peak_dbfs"], -6)
        self.assertEqual(scanned["full_audio_peaks"],
                         [{"stream_ordinal": 0, "peak_dbfs": failures[0]["peak_dbfs"]}])

    def test_sample_audio_peak_excludes_samples_past_the_window_end(self):
        video = Path(self.directory.name) / "peak-just-after-sample.mov"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "testsrc2=s=64x64:r=10:d=6",
            "-f", "lavfi", "-i",
            "aevalsrc='0.02*sin(2*PI*440*t)+0.8*between(t,1.001,1.007)':s=48000:d=6",
            "-c:v", "mpeg4", "-c:a", "pcm_s16le", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(sample_seconds=1, max_audio_peak_dbfs=-15)
        sampled = qa.inspect(str(video), **options)
        self.assertEqual(sampled["samples"][0],
                         {"start_seconds": 0.0, "duration_seconds": 1.0})
        self.assertTrue(sampled["passed"], sampled)
        self.assertLess(sampled["audio_peak_db"], -30)

        scanned = qa.inspect(str(video), full_decode=True, full_signal_scan=True, **options)
        self.assertFalse(scanned["passed"], scanned)
        issue_codes = {issue["code"] for issue in scanned["issues"]}
        self.assertIn("EXPORT_FULL_AUDIO_PEAK_TOO_HIGH", issue_codes)
        self.assertNotIn("EXPORT_SAMPLE_AUDIO_PEAK_TOO_HIGH", issue_codes)

    def test_full_signal_scan_accepts_silence_under_a_peak_ceiling(self):
        report = self.inspect(full_decode=True, full_signal_scan=True, max_audio_peak_dbfs=-6)
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["full_audio_peaks"],
                         [{"stream_ordinal": 0, "peak_dbfs": None}])

    def test_full_signal_scan_detects_stereo_peak_difference_between_samples(self):
        video = Path(self.directory.name) / "unbalanced-between-samples.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=16",
            "-f", "lavfi", "-i",
            "aevalsrc='if(between(t,4,6),0.8,0.05)*sin(2*PI*440*t)"
            "|0.05*sin(2*PI*440*t)':s=48000:d=16:c=stereo",
            "-c:v", "mpeg4", "-q:v", "5", "-c:a", "aac", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(sample_seconds=2, full_decode=True, max_stereo_imbalance_db=12)
        sampled = qa.inspect(str(video), **options)
        self.assertTrue(sampled["passed"], sampled)

        scanned = qa.inspect(str(video), full_signal_scan=True, **options)
        self.assertFalse(scanned["passed"], scanned)
        self.assertEqual(len(scanned["full_stereo_peaks"]), 1, scanned)
        peaks = scanned["full_stereo_peaks"][0]
        self.assertEqual(peaks["stream_ordinal"], 0)
        self.assertGreater(peaks["left_peak_dbfs"] - peaks["right_peak_dbfs"], 12)
        self.assertIn("EXPORT_FULL_STEREO_IMBALANCE_EXCEEDED",
                      {issue["code"] for issue in scanned["issues"]})

    def test_full_stereo_scan_accepts_two_silent_channels(self):
        report = self.inspect(full_decode=True, full_signal_scan=True,
                              max_stereo_imbalance_db=0)
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["full_stereo_peaks"], [{
            "stream_ordinal": 0, "left_peak_dbfs": None,
            "right_peak_dbfs": None, "difference_db": 0.0,
        }])

    def test_strict_black_limit_includes_last_frames_display_time(self):
        # The final six frames are black. Their timestamps span 0.5s at
        # 10 FPS, but the last frame remains visible up to the 3.0s EOF.
        video = Path(self.directory.name) / "black-at-eof.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=3",
            "-vf", "drawbox=c=black:t=fill:enable='gte(t,2.4)'",
            "-c:v", "mpeg4", "-q:v", "5", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(require_audio=False, sample_seconds=1)

        for scan in (False, True):
            with self.subTest(full_signal_scan=scan):
                report = qa.inspect(str(video), max_black_seconds=0.55,
                                    full_decode=scan, full_signal_scan=scan, **options)
                self.assertFalse(report["passed"], report)
                errors = [issue for issue in report["issues"]
                          if issue["code"] == "EXPORT_BLACK_DURATION_EXCEEDED"]
                self.assertEqual(len(errors), 1, report)
                self.assertAlmostEqual(errors[0]["video_start_seconds"], 2.4)
                self.assertAlmostEqual(errors[0]["video_end_seconds"], 3.0)
                self.assertAlmostEqual(errors[0]["duration_seconds"], 0.6)

        self.assertTrue(qa.inspect(str(video), max_black_seconds=0.6,
                                   full_decode=True, full_signal_scan=True, **options)["passed"])

    def test_full_scan_detects_trailing_blackout_longer_than_sample(self):
        video = Path(self.directory.name) / "long-black-at-eof.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=6",
            "-vf", "drawbox=c=black:t=fill:enable='gte(t,4.1)'",
            "-c:v", "mpeg4", "-q:v", "5", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(require_audio=False, sample_seconds=1, max_black_seconds=1.85)
        sampled = qa.inspect(str(video), **options)
        self.assertTrue(sampled["passed"], sampled)

        scanned = qa.inspect(str(video), full_decode=True, full_signal_scan=True, **options)
        self.assertFalse(scanned["passed"], scanned)
        issue = next(issue for issue in scanned["issues"]
                     if issue["code"] == "EXPORT_BLACK_DURATION_EXCEEDED")
        self.assertAlmostEqual(issue["video_start_seconds"], 4.1)
        self.assertAlmostEqual(issue["video_end_seconds"], 6.0)
        self.assertAlmostEqual(issue["duration_seconds"], 1.9)

    def test_full_black_scan_keeps_tail_after_many_short_transitions(self):
        # More than 9,000 short-transition records previously filled the
        # stderr budget, even though those black frames are below the limit.
        video = Path(self.directory.name) / "short-transitions-and-black-tail.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=16x16:r=120:d=126",
            "-vf", "drawbox=c=black:t=fill:enable='not(mod(n,3))+gte(t,124)'",
            "-c:v", "mpeg4", "-q:v", "5", str(video),
        ], check=True, capture_output=True, timeout=30)

        report = qa.inspect(str(video), require_audio=False, sample_seconds=1,
                            max_black_seconds=3, full_decode=True, full_signal_scan=True)
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["signal_scope"], "full")
        self.assertEqual(len(report["black_frames"]), 1, report)
        event = report["black_frames"][0]
        self.assertAlmostEqual(event["video_start_seconds"], 124.0)
        self.assertAlmostEqual(event["video_end_seconds"], 126.0)

    def test_short_black_interval_that_ends_before_eof_does_not_extend(self):
        video = Path(self.directory.name) / "black-before-eof.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=3",
            "-vf", "drawbox=c=black:t=fill:enable='gte(t,2.4)*lt(t,2.9)'",
            "-c:v", "mpeg4", "-q:v", "5", str(video),
        ], check=True, capture_output=True, timeout=30)
        report = qa.inspect(str(video), require_audio=False, sample_seconds=1,
                            max_black_seconds=0.55, full_decode=True, full_signal_scan=True)
        self.assertTrue(report["passed"], report)
        self.assertFalse(report["black_frames"], report)

    def test_sampled_freeze_limit_verifies_continuity_across_window_boundaries(self):
        for sample_seconds, limit, scene_changes in ((8, 10, False), (8, 10, True), (1, 2, False)):
            with self.subTest(sample_seconds=sample_seconds, scene_changes=scene_changes):
                duration = 3 * sample_seconds
                video = Path(self.directory.name) / f"freeze-{sample_seconds}-{scene_changes}.mp4"
                filters = []
                if scene_changes:
                    filters = ["-vf", "drawbox=c=red:t=fill:enable='gte(t,8)',"
                                      "drawbox=c=blue:t=fill:enable='gte(t,16)'"]
                subprocess.run([
                    "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
                    "-f", "lavfi", "-i", f"color=c=white:s=64x64:r=10:d={duration}",
                    *filters, "-c:v", "mpeg4", "-q:v", "5", str(video),
                ], check=True, capture_output=True, timeout=30)
                report = qa.inspect(str(video), require_audio=False,
                                    sample_seconds=sample_seconds, max_freeze_seconds=limit)
                self.assertEqual(report["signal_scope"], "sampled_only")
                self.assertEqual(report["passed"], scene_changes, report)
                spans = [(event["video_start_seconds"], event["video_end_seconds"])
                         for event in report["frozen_frames"]]
                self.assertEqual(spans, [(0, 8), (8, 16), (16, 24)] if scene_changes
                                 else [(0, duration)])

    def test_freeze_limit_includes_last_frame_display_time(self):
        video = Path(self.directory.name) / "freeze-at-eof.mp4"
        # Six identical frames starting at 2.3s have timestamps 0.5s apart,
        # but remain visible for 0.6s through EOF at 2.9s.
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "testsrc2=s=64x64:r=10:d=2.4",
            "-vf", "tpad=stop_mode=clone:stop_duration=0.5",
            "-c:v", "mpeg4", "-q:v", "5", "-g", "1", str(video),
        ], check=True, capture_output=True, timeout=30)
        for scan in (False, True):
            with self.subTest(full_signal_scan=scan):
                options = dict(require_audio=False, sample_seconds=2,
                               full_decode=scan, full_signal_scan=scan)
                report = qa.inspect(str(video), max_freeze_seconds=0.55, **options)
                self.assertFalse(report["passed"], report)
                failures = [issue for issue in report["issues"]
                            if issue["code"] == "EXPORT_FREEZE_DURATION_EXCEEDED"]
                self.assertEqual(len(failures), 1, report)
                self.assertAlmostEqual(failures[0]["video_start_seconds"], 2.3)
                self.assertAlmostEqual(failures[0]["video_end_seconds"], 2.9)
                self.assertAlmostEqual(failures[0]["duration_seconds"], 0.6)
                self.assertTrue(qa.inspect(str(video), max_freeze_seconds=0.6, **options)["passed"])

    def test_freeze_limit_counts_different_adjacent_still_scenes_separately(self):
        video = Path(self.directory.name) / "adjacent-still-scenes.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=10:d=6",
            "-vf", "drawbox=c=red:t=fill:enable='gte(t,3)'",
            "-c:v", "mpeg4", "-q:v", "5", str(video),
        ], check=True, capture_output=True, timeout=30)

        options = dict(require_audio=False, sample_seconds=1, full_decode=True,
                       full_signal_scan=True)
        report = qa.inspect(str(video), max_freeze_seconds=4, **options)
        self.assertTrue(report["passed"], report)
        self.assertEqual([(event["video_start_seconds"], event["video_end_seconds"])
                          for event in report["frozen_frames"]], [(0.0, 3.0), (3.0, 6.0)])

        strict = qa.inspect(str(video), max_freeze_seconds=2.9, **options)
        self.assertFalse(strict["passed"], strict)
        self.assertEqual([issue["duration_seconds"] for issue in strict["issues"]
                          if issue["code"] == "EXPORT_FREEZE_DURATION_EXCEEDED"], [3.0, 3.0])

    def test_fractional_frame_grid_does_not_extend_blackout_when_merging_scans(self):
        video = Path(self.directory.name) / "ntsc-blackout.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=30000/1001",
            "-vf", "drawbox=c=black:t=fill:enable='between(n,450,479)'", "-frames:v", "903",
            "-c:v", "mpeg4", "-q:v", "5", "-video_track_timescale", "30000", str(video),
        ], check=True, capture_output=True, timeout=30)

        # The 30-frame blackout lasts exactly 1.001 seconds. The fractional
        # middle sample seek must agree with the full pass on both boundaries.
        options = dict(require_audio=False, sample_seconds=10, max_black_seconds=1.001,
                       full_decode=True, full_signal_scan=True)
        report = qa.inspect(str(video), **options)
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["signal_scope"], "full")
        self.assertEqual([(event["video_start_seconds"], event["video_end_seconds"])
                          for event in report["black_frames"]], [(15.015, 16.016)])

        strict = qa.inspect(str(video), **{**options, "max_black_seconds": 1})
        self.assertFalse(strict["passed"], strict)
        self.assertIn("EXPORT_BLACK_DURATION_EXCEEDED", {issue["code"] for issue in strict["issues"]})

    def test_fractional_frame_grid_keeps_freezes_separated_at_the_cut(self):
        video = Path(self.directory.name) / "ntsc-adjacent-still-scenes.mp4"
        subprocess.run([
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-nostdin", "-y",
            "-f", "lavfi", "-i", "color=c=white:s=64x64:r=30000/1001",
            "-vf", "drawbox=c=red:t=fill:enable='gte(n,450)'", "-frames:v", "903",
            "-c:v", "mpeg4", "-q:v", "5", "-video_track_timescale", "30000", str(video),
        ], check=True, capture_output=True, timeout=30)
        options = dict(require_audio=False, sample_seconds=10, max_freeze_seconds=20)

        sampled = qa.inspect(str(video), **options)
        self.assertTrue(sampled["passed"], sampled)
        cut_at = 15.015
        self.assertIn(cut_at, {event["video_start_seconds"] for event in sampled["frozen_frames"]})
        self.assertIn(cut_at, {event["video_end_seconds"] for event in sampled["frozen_frames"]})

        scanned = qa.inspect(str(video), full_decode=True, full_signal_scan=True, **options)
        self.assertTrue(scanned["passed"], scanned)
        self.assertEqual(scanned["signal_scope"], "full")
        self.assertEqual([(event["video_start_seconds"], event["video_end_seconds"])
                          for event in scanned["frozen_frames"]],
                         [(0.0, cut_at), (cut_at, 30.1301)])


if __name__ == "__main__":
    unittest.main()
