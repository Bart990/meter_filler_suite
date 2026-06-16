from app.utils import normalize_meter_for_match


def test_normalize_meter_for_match():
    assert normalize_meter_for_match("27030553-16") == "27030553"
    assert normalize_meter_for_match("0220282551431") == "220282551431"
    assert normalize_meter_for_match(28805189.0) == "28805189"
    assert normalize_meter_for_match("  28805189  ") == "28805189"
