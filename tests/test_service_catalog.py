import pytest
from service_catalog import estimate_quote

def test_student_report_base_and_increment():
    assert estimate_quote("student_report", 5)["estimated_price"] == 19.9
    assert estimate_quote("student_report", 6)["estimated_price"] == 27.9
    assert estimate_quote("student_report", 10)["estimated_price"] == 27.9

def test_ppt_quote():
    assert estimate_quote("ppt_redesign", 11)["estimated_price"] == 63.9

def test_sme_quote_uses_extra_documents():
    assert estimate_quote("sme_sop", extras=2)["estimated_price"] == 99.9

def test_reject_unknown_service_and_bounds():
    with pytest.raises(ValueError):
        estimate_quote("unknown")
    with pytest.raises(ValueError):
        estimate_quote("student_report", pages=101)
