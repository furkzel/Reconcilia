"""Regression test ensuring lo_compile never returns false-green 0 on module-level failure."""
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import lo_compile


class FakeLO:
    def compiles(self, modules, entry_mod, probe):
        # Simulate module-combination failure: full module (>1 proc) fails, single-proc passes
        src = modules[entry_mod]
        proc_count = src.count("Public Sub ") + src.count("Private Sub ") + src.count("Public Function ")
        return proc_count <= 1

    def close(self):
        pass


class LoCompileGateTests(unittest.TestCase):
    def test_module_combination_failure_returns_nonzero(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d)
            (p / "M99_Combo.bas").write_text(
                'Attribute VB_Name = "M99_Combo"\nOption Explicit\n'
                "Public Sub A()\nEnd Sub\nPublic Sub B()\nEnd Sub\n",
                encoding="ascii",
            )
            with mock.patch.object(lo_compile, "LO", return_value=FakeLO()):
                rc = lo_compile.main(["--src", str(p)])
            self.assertEqual(rc, 1)


if __name__ == "__main__":
    unittest.main()
