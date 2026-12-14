"""Self-contained unit tests for narration audio probing and slide timing XML."""

import sys
import tempfile
import unittest
import wave
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
SVG_TO_PPTX_DIR = SCRIPTS_DIR / "svg_to_pptx"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))
if str(SVG_TO_PPTX_DIR) not in sys.path:
    sys.path.insert(0, str(SVG_TO_PPTX_DIR))

from svg_to_pptx.pptx_package.narration import (
    apply_recorded_timing,
    probe_audio_duration,
)


class TestNarrationTiming(unittest.TestCase):
    """Test narration duration probing and OpenXML recorded timing injection."""

    def test_probe_audio_duration_wav(self) -> None:
        """Probe duration of a generated 1.5s mono PCM WAV file."""
        sample_rate = 16000
        duration_sec = 1.5
        num_frames = int(sample_rate * duration_sec)

        with tempfile.TemporaryDirectory() as tmpdir:
            wav_path = Path(tmpdir) / "sample.wav"
            with wave.open(str(wav_path), "wb") as wf:
                wf.setnchannels(1)
                wf.setsampwidth(2)
                wf.setframerate(sample_rate)
                wf.writeframes(b"\x00\x00" * num_frames)

            duration = probe_audio_duration(wav_path)
            self.assertIsNotNone(duration)
            self.assertAlmostEqual(duration, duration_sec, delta=0.1)

    def test_apply_recorded_timing_calculation(self) -> None:
        """Verify apply_recorded_timing writes advTm and disables click advance."""
        sample_xml = (
            '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            "<p:cSld><p:spTree></p:spTree></p:cSld>"
            "</p:sld>"
        )
        res_xml = apply_recorded_timing(
            sample_xml,
            advance_after=15.5,
            transition_duration=2.0,
            transition_effect="fade",
        )
        self.assertIn('advTm="15500"', res_xml)
        self.assertIn('advClick="0"', res_xml)


if __name__ == "__main__":
    unittest.main()
