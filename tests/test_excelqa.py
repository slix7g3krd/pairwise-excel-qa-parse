import pytest
import ai.excelqa as mod

CASES = [
    ("xlq_sheet_locate", (1,)),
    ("xlq_header_merge", (1,)),
    ("xlq_formula_cached", (1,)),
    ("xlq_number_clean", (1,)),
    ("xlq_business_key", (1,)),
    ("xlq_cell_reference", (1,)),
    ("load_excelqa", (1,)),
    ("build_excelqa", (1,)),
    ("render_excelqa", (1,)),
    ("validate_excelqa", (1,)),
    ("metrics_excelqa", (1,)),
    ("audit_excelqa", (1,)),
    ("fallback_excelqa", (1,)),
    ("determinism_excelqa", (1,)),
    ("replay_excelqa", (1,)),
]

@pytest.mark.parametrize("fn_name,args", CASES)
def test_contract(fn_name, args):
    fn = getattr(mod, fn_name)
    assert fn(*args) is not None
