from __future__ import annotations

# Focused regression coverage for audio fingerprint trust and rename safety.

import unittest
import subprocess
import tempfile
from pathlib import Path

from pptx_output_watermark.ffmpeg_runtime import resolve_binary
from pptx_tools.video_manager import (
    VideoProject,
    _fingerprint_confidence,
    _fingerprints_match,
    _video_fingerprint,
    probe_video,
)
from test_video_manager_e2e import make_real_video, transcode_video


def make_tone_video(path: Path, frequency: int) -> None:
    ffmpeg = resolve_binary("ffmpeg")
    assert ffmpeg is not None
    subprocess.run(
        [
            ffmpeg,
            "-y",
            "-v",
            "error",
            "-f",
            "lavfi",
            "-i",
            "color=black:s=320x180:r=15:d=2",
            "-f",
            "lavfi",
            "-i",
            f"sine=frequency={frequency}:duration=2",
            "-shortest",
            "-c:v",
            "libx264",
            "-pix_fmt",
            "yuv420p",
            "-c:a",
            "aac",
            str(path),
        ],
        check=True,
    )


def fingerprint(
    *,
    audio_status: str = "present",
    audio_hash: str | None = "80a8a08000808180",
    audio_luma: int | None = 45,
    audio_profile: list[int] | None = None,
    has_audio: bool = True,
) -> dict:
    value = {
        "duration_ms": 2_000,
        "aspect_ppm": 1_777_778,
        "frames": [
            "2466666666666c24",
            "246666666666d924",
            "246666666666d824",
            "246666666666b224",
            "2466666666666424",
        ],
        "luma": [127, 127, 126, 124, 125],
        "has_audio": has_audio,
        "audio_fingerprint_status": audio_status,
    }
    if audio_hash is not None:
        value["audio_hash"] = audio_hash
    if audio_luma is not None:
        value["audio_luma"] = audio_luma
    if audio_profile is not None:
        value["audio_profile"] = audio_profile
    return value


class AudioFingerprintMatchTest(unittest.TestCase):
    def test_nearby_reencoded_audio_still_matches(self) -> None:
        source = fingerprint()
        source["audio_profile"] = [30] * 64
        reencoded = fingerprint(audio_hash="80a8a08000808180", audio_luma=45)
        reencoded["audio_profile"] = [31] * 64
        self.assertTrue(_fingerprints_match(source, reencoded))
        self.assertTrue(_fingerprint_confidence(source, reencoded)["matched"])

    def test_different_audio_is_rejected_even_when_spectral_hash_is_close(self) -> None:
        source = fingerprint()
        source["audio_profile"] = [30] * 64
        different = fingerprint(audio_hash="8080808080000000", audio_luma=41)
        different["audio_profile"] = [100] * 64
        self.assertFalse(_fingerprints_match(source, different))
        confidence = _fingerprint_confidence(source, different)
        self.assertFalse(confidence["matched"])
        self.assertFalse(confidence["audio_consistent"])
        self.assertEqual(confidence["audio_distance"], 8)

    def test_unavailable_audio_evidence_never_counts_as_match(self) -> None:
        source = fingerprint()
        unavailable = fingerprint(
            audio_status="unavailable", audio_hash=None, audio_luma=None
        )
        self.assertFalse(_fingerprints_match(source, unavailable))
        self.assertFalse(_fingerprints_match(unavailable, unavailable))
        self.assertFalse(_fingerprint_confidence(source, unavailable)["matched"])

    def test_confirmed_absent_audio_matches_only_confirmed_absent_audio(self) -> None:
        absent = fingerprint(
            audio_status="absent", audio_hash=None, audio_luma=None, has_audio=False
        )
        present = fingerprint()
        self.assertTrue(_fingerprints_match(absent, absent))
        self.assertFalse(_fingerprints_match(absent, present))

    def test_legacy_missing_audio_evidence_fails_closed(self) -> None:
        legacy = fingerprint(audio_hash=None, audio_luma=None)
        legacy.pop("audio_fingerprint_status")
        self.assertFalse(_fingerprints_match(legacy, legacy))

    def test_legacy_absent_audio_flag_remains_ambiguous(self) -> None:
        legacy = fingerprint(audio_hash=None, audio_luma=None, has_audio=False)
        legacy.pop("audio_fingerprint_status")
        self.assertFalse(_fingerprints_match(legacy, legacy))

    def test_legacy_audio_without_profile_fails_closed(self) -> None:
        source = fingerprint()
        source.pop("audio_fingerprint_status")
        reencoded = fingerprint(audio_hash="80a8a08000808180", audio_luma=45)
        reencoded.pop("audio_fingerprint_status")
        self.assertFalse(_fingerprints_match(source, reencoded))

    def test_invalid_audio_status_fails_closed(self) -> None:
        invalid = fingerprint(audio_status="unknown")
        self.assertFalse(_fingerprints_match(invalid, invalid))

    def test_contradictory_audio_status_fails_closed(self) -> None:
        contradictory = fingerprint(audio_status="present", has_audio=False)
        self.assertFalse(_fingerprints_match(contradictory, contradictory))

    @unittest.skipUnless(
        resolve_binary("ffmpeg") and resolve_binary("ffprobe"),
        "requires FFmpeg and ffprobe",
    )
    def test_audio_only_near_name_requires_confirmation_for_different_tone(
        self,
    ) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = root / "tone.mp4"
            near_name = root / "tone (1).mp4"
            make_tone_video(first, 440)
            make_tone_video(near_name, 880)
            library = VideoProject.create(root / "library")

            created = library.import_external_video(first, defer_suggestions=True)
            self.assertEqual(created["status"], "created")
            candidate = library.import_external_video(near_name, defer_suggestions=True)

            self.assertEqual(candidate["status"], "suggested")
            self.assertTrue(candidate["candidates"])
            match = candidate["candidates"][0]
            self.assertFalse(match["strict_match"])
            self.assertFalse(match["confidence"]["matched"])
            self.assertFalse(match["confidence"]["audio_consistent"])

    @unittest.skipUnless(
        resolve_binary("ffmpeg") and resolve_binary("ffprobe"),
        "requires FFmpeg and ffprobe",
    )
    def test_multiple_tones_reject_different_audio_after_transcode(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "tone-440-source.mp4"
            make_real_video(source)
            source_metadata = probe_video(source)
            source_fingerprint = _video_fingerprint(source, source_metadata)
            self.assertIsNotNone(source_fingerprint)

            same_audio = root / "tone-440-reencoded.mp4"
            transcode_video(source, same_audio, audio_frequency=None)
            same_fingerprint = _video_fingerprint(same_audio, probe_video(same_audio))
            self.assertIsNotNone(same_fingerprint)
            self.assertTrue(_fingerprints_match(source_fingerprint, same_fingerprint))

            for frequency in (80, 200, 880):
                with self.subTest(frequency=frequency):
                    different_audio = root / f"tone-{frequency}-reencoded.mp4"
                    transcode_video(source, different_audio, audio_frequency=frequency)
                    candidate = _video_fingerprint(
                        different_audio, probe_video(different_audio)
                    )
                    self.assertIsNotNone(candidate)
                    self.assertFalse(_fingerprints_match(source_fingerprint, candidate))


if __name__ == "__main__":
    unittest.main()
