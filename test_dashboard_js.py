"""The dashboard's JavaScript engine must reproduce the Python outputs (needs Node.js)."""
import shutil
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


@pytest.mark.skipif(shutil.which("node") is None, reason="Node.js not installed")
def test_dashboard_engine_matches_python():
    if not (ROOT / "outputs" / "interval_staffing_vs_plan.csv").exists():
        pytest.skip("Run `python run_pipeline.py` first")
    result = subprocess.run(["node", str(ROOT / "tests" / "js" / "check_dashboard.js")],
                            capture_output=True, text=True, timeout=120)
    assert result.returncode == 0, result.stdout + result.stderr
    assert " 0 mismatches" in result.stdout
