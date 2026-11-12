

def test_rounded_accepts_float_statement_figures():
    from decimal import Decimal
    from automations.actuals.individual_actuals_validation_service import _rounded

    assert _rounded(137.5) == 138
    assert _rounded(Decimal("-2.5")) == -3
    assert _rounded(1178) == 1178


def test_copy_opens_on_the_captured_tab():
    import xml.etree.ElementTree as ET
    from automations.actuals.individual_actuals_validation_service import _open_on_sheet

    root = ET.fromstring(
        "<workbook><windows>"
        "<window class='worksheet' maximized='true' name='Summary'/>"
        "<window class='worksheet' name='CBL Group Monthly _Actual v Budget by Sub Account'/>"
        "</windows></workbook>"
    )
    _open_on_sheet(root, "CBL Group Monthly _Actual v Budget by Sub Account")
    maximized = [w.get("name") for w in root.iter("window") if w.get("maximized") == "true"]
    assert maximized == ["CBL Group Monthly _Actual v Budget by Sub Account"]
