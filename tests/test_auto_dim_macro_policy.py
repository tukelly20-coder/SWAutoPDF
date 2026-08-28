"""Tests for macro-level auto dimension rule profiles."""

import pytest

try:
    from scripts.auto_dim_active_document import _dim_rules_for_views

    HAS_DEPS = True
except ImportError:
    HAS_DEPS = False

pytestmark = pytest.mark.skipif(
    not HAS_DEPS,
    reason="requires SolidWorks COM Python dependencies",
)


def test_semi_auto_dim_rules_skip_iso_and_order_certain_dims():
    inserted_views = [
        {"view": "front", "name": "Drawing View1"},
        {"view": "top", "name": "Drawing View2"},
        {"view": "left", "name": "Drawing View3"},
        {"view": "isometric", "name": "Drawing View4"},
    ]

    rules = _dim_rules_for_views(inserted_views, "semi_auto")

    assert [(rule["view"], rule["phase"]) for rule in rules] == [
        ("front", "bbox"),
        ("top", "bbox"),
        ("left", "bbox"),
        ("front", "circles"),
        ("top", "circles"),
        ("left", "circles"),
        ("front", "hole_locations"),
        ("top", "hole_locations"),
    ]
    assert [rule["group"] for rule in rules] == [
        "certain",
        "certain",
        "certain",
        "certain",
        "certain",
        "certain",
        "inferred",
        "inferred",
    ]
    assert "isometric" not in {rule["view"] for rule in rules}


def test_basic_dim_rules_use_left_main_view_only():
    inserted_views = [
        {"view": "front", "name": "Drawing View1"},
        {"view": "left", "name": "Drawing View3"},
    ]

    rules = _dim_rules_for_views(inserted_views, "basic")

    assert [(rule["view"], rule["phase"]) for rule in rules] == [("left", "all")]
