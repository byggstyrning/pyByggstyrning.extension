# -*- coding: utf-8 -*-
import os
import sys

LIB = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "lib"))
sys.path.insert(0, LIB)

from revit.family_elevations import (
    PLACEMENT_GRID,
    PLACEMENT_HORIZONTAL,
    PLACEMENT_VERTICAL,
    arrange_viewports,
    field_choices,
    plan_crop_xy,
    sanitize_sheet_number,
    section_box_extents,
    shift_onto_sheet,
    unique_sheet_number,
)


def test_vertical_stack_puts_the_first_view_on_top():
    centers, width, height = arrange_viewports(
        [(2.0, 1.0), (2.0, 1.0)], PLACEMENT_VERTICAL, gap=0.0
    )
    assert width == 2.0
    assert height == 2.0
    assert centers[0][1] > centers[1][1]
    assert centers[0] == (1.0, 1.5)
    assert centers[1] == (1.0, 0.5)


def test_horizontal_stack_puts_the_first_view_on_the_left():
    centers, width, height = arrange_viewports(
        [(2.0, 1.0), (4.0, 1.0)], PLACEMENT_HORIZONTAL, gap=0.0
    )
    assert width == 6.0
    assert height == 1.0
    assert centers[0][0] < centers[1][0]
    assert centers[0] == (1.0, 0.5)
    assert centers[1] == (4.0, 0.5)


def test_grid_fills_the_top_row_first():
    centers, width, height = arrange_viewports(
        [(2.0, 1.0), (2.0, 1.0), (2.0, 1.0)], PLACEMENT_GRID, gap=0.0
    )
    assert width == 4.0
    assert height == 2.0
    assert centers[0][1] == centers[1][1]
    assert centers[0][1] > centers[2][1]
    assert centers[0][0] < centers[1][0]


def test_sheet_margin_is_added_around_the_views():
    centers, width, height = arrange_viewports([(1.0, 1.0)], PLACEMENT_VERTICAL, gap=0.0)
    points, sheet_w, sheet_h = shift_onto_sheet(centers, width, height, margin=0.15)
    assert points[0] == (0.65, 0.65)
    assert sheet_w == 1.3
    assert sheet_h == 1.3


def test_sheet_number_drops_characters_revit_rejects():
    assert sanitize_sheet_number("FE-D:1") == "FE-D-1"
    assert sanitize_sheet_number("") == "FE"


def test_sheet_numbers_stay_unique():
    taken = set(["FE-D1"])
    assert unique_sheet_number("FE-", "D1", "9", taken) == "FE-D1-2"
    assert "FE-D1-2" in taken


def test_plan_crop_grows_from_the_center_to_cover_the_swing():
    from revit.family_elevations import extend_centered_crop
    # Door 13572364: centered width, then the plan swing measured in sheet axes.
    bounds = extend_centered_crop(
        2.6411, 0.9843, (-1.624, -3.2808, 1.624, 0.3773), 0.9843,
    )
    assert bounds[0] == -2.6411
    assert bounds[2] == 2.6411
    assert bounds[1] < -4.2
    assert bounds[3] > 1.3


def test_plan_crop_and_section_box_expand_by_the_padding():
    assert plan_crop_xy(0, 0, 2, 1, 0.5) == (-0.5, -0.5, 2.5, 1.5)
    low, high = section_box_extents(2.0, 4.0, 0.5)
    assert low[0] == -1.5
    assert high[0] == 1.5
    assert low[1] == -0.5
    assert high[1] == 4.5
    assert high[2] > low[2]


def test_door_plan_symbols_are_the_plan_subcategories():
    from revit.family_elevations import is_door_plan_symbol
    assert is_door_plan_symbol("Plan Swing")
    assert is_door_plan_symbol("Plansväng")
    assert not is_door_plan_symbol("Panel")
    assert not is_door_plan_symbol("Elevation Swing")


def test_parameter_names_follow_the_identity_fields():
    choices = field_choices(["Mark", "Fire Rating", "Width"])
    assert choices[:6] == ["Category", "Family", "Type", "Level", "Mark", "Comments"]
    assert choices[6:] == ["Fire Rating", "Width"]
