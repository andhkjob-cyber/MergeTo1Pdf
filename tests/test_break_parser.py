import importlib.util
import os


def load_module_from_path(path):
    spec = importlib.util.spec_from_file_location("break_parser", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_parse_example_from_requirement():
    repo_root = os.path.dirname(os.path.dirname(__file__))
    script_path = os.path.join(repo_root, "BIllingForm", "breakBillingFormTierPricingDesc.py")
    mod = load_module_from_path(script_path)

    example = (
        "Based on number of shipments in the month. "
        "tier1:1 - 3 shipments:VND969,000.00 ; "
        "tier2:4 - 6 shipments:VND1,734,000.00 ; "
        "tier3:>= 7 shipments:VND2,499,000.00 ; No shipments no charge"
    )

    parsed = mod.parse_tier_pricing_desc(example)

    # Expect at least 4 entries (tier1, tier2, tier3, no-charge)
    assert len(parsed) >= 4

    t1 = parsed[0]
    assert t1["tier"] == "1"
    assert t1["rangeFrom"] == "1"
    assert t1["rangeTo"] == "3"
    assert t1["unit1"].lower().startswith("shipment")
    assert t1["currency"] == "VND"
    assert t1["amount"] == "969000.00"

    t3 = parsed[2]
    assert t3["tier"] == "3"
    assert t3["rangeFrom"] == "7"
    assert t3["rangeTo"] == ""

    no_charge = parsed[-1]
    assert no_charge["rangeFrom"] == "0"
    assert no_charge["amount"] == "0"
