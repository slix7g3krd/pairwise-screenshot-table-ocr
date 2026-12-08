import pytest
import ai.tableocr as mod

CASES = [
    ("tbo_locale_number", (1,)),
    ("tbo_merged_restore", (1,)),
    ("tbo_header_classify", (1,)),
    ("tbo_formula_detect", (1,)),
    ("tbo_date_serial", (1,)),
    ("tbo_column_autofit", (1,)),
    ("load_tableocr", (1,)),
    ("build_tableocr", (1,)),
    ("render_tableocr", (1,)),
    ("validate_tableocr", (1,)),
    ("metrics_tableocr", (1,)),
    ("audit_tableocr", (1,)),
    ("fallback_tableocr", (1,)),
    ("determinism_tableocr", (1,)),
    ("replay_tableocr", (1,)),
]

@pytest.mark.parametrize("fn_name,args", CASES)
def test_contract(fn_name, args):
    fn = getattr(mod, fn_name)
    assert fn(*args) is not None
