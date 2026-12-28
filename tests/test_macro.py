import sys

from scripts.verify_facts import ROOT

sys.path.insert(0, str(ROOT / "scripts"))
from vba_compress import CHUNK, compress, decompress  # noqa: E402


def test_vba_source_survives_compression():
    source = (ROOT / "vba" / "Scenarios.bas").read_bytes()
    assert len(source) > CHUNK
    for text in (source, source * 3, source[:CHUNK], b"a" * 9000, b"x"):
        assert decompress(compress(text)) == text


def test_decoder_reads_a_known_example():
    packed = bytes.fromhex(
        "012fb000236161616263646582660070616768696a013808616b6c00306d6e6f700671027004107273747576107778797a003c")
    assert decompress(packed) == b"#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa"
