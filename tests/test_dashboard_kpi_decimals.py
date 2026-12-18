from report_automation_engine.dashboard_package import build_entity


def kpi_text(decimals):
    slot = {"label": "인원", "value_column": "n", "unit": "명"}
    if decimals is not None:
        slot["decimals"] = decimals
    entity = build_entity("e1", "기관", {"n": 628}, {"kpi_slots": [slot]}, [])
    return entity["kpis"][0]["display_value"]


def test_zero_decimals_is_kept():
    assert kpi_text(0) == "628명"
    assert kpi_text("0") == "628명"


def test_missing_decimals_defaults_to_one():
    assert kpi_text(None) == "628.0명"
    assert kpi_text(2) == "628.00명"
