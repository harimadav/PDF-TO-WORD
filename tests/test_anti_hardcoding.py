from pathlib import Path
import re

FORBIDDEN_SAMPLES = [
    "original_sample1", "original_sample2", "sample_a_", "sample_b_", "sample_c_",
    "sample_d_", "sample_e_", "sample_f_", "sample_g_", "sample_h_", "sample_i_",
    "sample_j_", "sample_real_notes", "sample_real_resume", "sample_real_unit2",
    "sample_ui_design", "UI-DESIGN-STANDARD", "HCA UNIT 2", "HCA_UNIT_2",
]


def test_app_contains_no_sample_filenames():
    app_dir = Path("app")
    for py_file in app_dir.rglob("*.py"):
        text = py_file.read_text(encoding="utf-8", errors="ignore")
        for token in FORBIDDEN_SAMPLES:
            assert token not in text, f"Forbidden sample reference {token!r} found in {py_file}"
