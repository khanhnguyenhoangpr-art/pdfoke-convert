import pytest

from word_job import word_font


@pytest.mark.parametrize("name,expected", [
    ("TimesNewRomanPSMT", "Times New Roman"),
    ("TimesNewRomanPS-BoldItalicMT", "Times New Roman"),
    ("ArialMT", "Arial"),
    ("Arial-BoldMT", "Arial"),
    ("ABCDEF+CourierNewPSMT", "Courier New"),
    ("Arial Narrow", "Arial Narrow"),
    ("ArialNarrow", "ArialNarrow"),
    ("Calibri", "Calibri"),
    ("VNBX12", "VNBX12"),
])
def test_word_font(name, expected):
    assert word_font(name) == expected
