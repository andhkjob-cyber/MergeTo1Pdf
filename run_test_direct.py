import importlib.util
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "tests_module",
    Path(__file__).parent / "tests" / "test_break_parser.py",
)
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

# Execute the test function directly
mod.test_parse_example_from_requirement()
print("TEST PASSED")
