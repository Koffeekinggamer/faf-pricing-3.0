import pytest

from scripts.multipliers_data import (
    get_stored_multiplier,
    is_retail_passthrough,
    load_multipliers,
    resolve_multiplier,
    set_stored_multiplier,
)


def test_resolve_new_builder_requires_multiplier(tmp_path):
    path = tmp_path / "multipliers.json"
    with pytest.raises(ValueError, match="new builder"):
        resolve_multiplier("New Builder", None, override=False, path=path)


def test_resolve_existing_uses_saved(tmp_path):
    path = tmp_path / "multipliers.json"
    set_stored_multiplier("Acme", 2.7, path=path)
    mult, persist = resolve_multiplier("acme", None, override=False, path=path)
    assert mult == 2.7
    assert persist is False


def test_resolve_mismatch_requires_override(tmp_path):
    path = tmp_path / "multipliers.json"
    set_stored_multiplier("Acme", 2.7, path=path)
    with pytest.raises(ValueError, match="override-multiplier"):
        resolve_multiplier("Acme", 3.0, override=False, path=path)
    mult, persist = resolve_multiplier("Acme", 3.0, override=True, path=path)
    assert mult == 3.0
    assert persist is True


def test_passthrough_builder_locked_at_one(tmp_path, monkeypatch):
    mpath = tmp_path / "multipliers.json"
    ppath = tmp_path / "retail_passthrough.json"
    monkeypatch.setattr("scripts.multipliers_data.PASSTHROUGH_PATH", ppath)
    ppath.write_text('["Pass Through Co"]', encoding="utf-8")
    set_stored_multiplier("Pass Through Co", 1.0, path=mpath)
    mult, persist = resolve_multiplier(
        "Pass Through Co", None, override=False, path=mpath
    )
    assert mult == 1.0
    assert persist is False
    assert is_retail_passthrough("Pass Through Co")


def test_first_add_persists_multiplier(tmp_path):
    path = tmp_path / "multipliers.json"
    mult, persist = resolve_multiplier("First Co", 2.7, override=False, path=path)
    assert mult == 2.7
    assert persist is True
    set_stored_multiplier("First Co", mult, path=path)
    assert get_stored_multiplier("First Co", path=path) == 2.7


def test_backfill_matches_builders_json():
    from scripts.builders_data import BUILDERS_PATH, load_builders
    from scripts.multipliers_data import MULTIPLIERS_PATH

    builders = load_builders(BUILDERS_PATH)
    m = load_multipliers(MULTIPLIERS_PATH)
    names = {b["name"] for b in builders}
    assert set(m.keys()) == names
    for name, mult in m.items():
        if name in {
            "Smith Brothers",
            "Gable Valley",
            "Barnwood Furniture",
            "Levi's Outdoor Furniture",
            "Meadow Rock Furniture",
            "Millers Woodshop",
            "Ridgeview Woodcraft",
            "A&J Woodworking",
            "Creative Wood Design",
            "Schwartz Creations",
            "Schwartz Woodworking",
            "Genuine Oak Designs",
            "Salt Creek Tables",
        }:
            assert mult == 1.0
        elif name == "Rainbow Bedding":
            assert mult == 2.82
        elif name == "LuxCraft":
            assert mult == 2.5
        elif name == "Walnut Lane Poly":
            assert mult == 3.0
        else:
            assert mult == 2.7
