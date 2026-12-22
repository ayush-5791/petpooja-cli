import json
from pathlib import Path
from pp_itemform import new_item, payload

FIX = Path(__file__).parent / "fixtures"


def test_payload_matches_what_the_portal_saves():
    pairs = json.loads((FIX / "forms.json").read_text(encoding="utf-8"))
    assert len(pairs) > 10
    assert any(i["modifiers"]["variants"] for i, _ in pairs) and any(o["modifiers"]["allow_addon"] for _, o in pairs)
    for item, expected in pairs:
        assert payload(item) == expected


def test_new_item_matches_the_add_item_page():
    assert new_item("New", 11, 99, "N1", [{"id": 5}, {"id": 6}], {5},
                    tax_ids=[101, 102]) == json.loads((FIX / "new_item.json").read_text(encoding="utf-8"))
