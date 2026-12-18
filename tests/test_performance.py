import time

from anonymizer import NameReplacer, TranscriptAnonymizer, expected_turn_names
from sample_factory import build_large_transcript
from validator import validate_output


def test_large_transcript_with_thousands_of_avatars(tmp_path):
    source = build_large_transcript(tmp_path / "dlugi.docx", utterances=2000)
    started = time.perf_counter()
    engine = TranscriptAnonymizer(source)
    detection = engine.detect()
    assert len(detection.turns) == 2000
    output = tmp_path / "wynik.docx"
    report = engine.anonymize(output, detection.participants, overwrite=True)
    validation = validate_output(output, detection.turns, expected_turn_names(detection, detection.participants),
                                 NameReplacer(detection.participants))
    elapsed = time.perf_counter() - started
    assert report.clean.images_removed == 2000
    assert validation.passed, validation.errors
    assert elapsed < 120, f"Przetwarzanie trwało zbyt długo: {elapsed:.1f} s"
