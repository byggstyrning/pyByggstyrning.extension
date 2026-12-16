# -*- coding: utf-8 -*-
"""Layout and naming for per-instance family elevation sheets.

Pure functions only. Revit calls stay in the Family Elevations button.
"""

try:
    text_type = unicode
except NameError:
    text_type = str

VIEW_KINDS = (
    "Elevation",
    "Elevation (back)",
    "Plan",
)

PLACEMENT_VERTICAL = "Vertical stack"
PLACEMENT_HORIZONTAL = "Horizontal stack"
PLACEMENT_GRID = "Grid, 2 across"
PLACEMENTS = (
    PLACEMENT_VERTICAL,
    PLACEMENT_HORIZONTAL,
    PLACEMENT_GRID,
)

FIXED_FIELDS = (
    "Category",
    "Family",
    "Type",
    "Level",
    "Mark",
    "Comments",
)

VIEW_OFFSET_FEET = 3.0
DEPTH_PAST_TARGET_FEET = 2.0
VIEW_GAP_FEET = 0.08
SHEET_MARGIN_FEET = 0.15
MIN_SHEET_FEET = 0.5

_INVALID_SHEET_CHARS = set(u"\\:{}[]|;<>?`~\"")


def as_text(value):
    """String form used for sheet names and parameter sorting."""
    if value is None:
        return u""
    if isinstance(value, text_type):
        return value
    try:
        return text_type(value)
    except Exception:
        return u""


def section_box_extents(width, height, crop_offset):
    """Local section box (min xyz, max xyz) around one instance.

    The camera sits VIEW_OFFSET_FEET in front of the target. X is width,
    Y is height, Z is depth looking at the instance.
    """
    half = (width / 2.0) + crop_offset
    near = 0.0
    far = VIEW_OFFSET_FEET + DEPTH_PAST_TARGET_FEET
    return (
        (-half, -crop_offset, near),
        (half, height + crop_offset, far),
    )


def plan_crop_xy(min_x, min_y, max_x, max_y, margin):
    """World XY crop expanded by margin on every side."""
    return (
        min_x - margin,
        min_y - margin,
        max_x + margin,
        max_y + margin,
    )


def extend_centered_crop(half_width, half_depth, geometry_bounds, padding):
    """Start with a crop centered on the origin, then grow it to cover geometry.

    geometry_bounds is (min_x, min_y, max_x, max_y) in the same axes, or None.
    The origin stays the door center. Only the edges move outward, by padding
    past the geometry. Returns (min_x, min_y, max_x, max_y).
    """
    min_x = -abs(half_width)
    max_x = abs(half_width)
    min_y = -abs(half_depth)
    max_y = abs(half_depth)
    if not geometry_bounds:
        return (min_x, min_y, max_x, max_y)
    geom_min_x, geom_min_y, geom_max_x, geom_max_y = geometry_bounds
    pad = abs(padding)
    return (
        min(min_x, geom_min_x - pad),
        min(min_y, geom_min_y - pad),
        max(max_x, geom_max_x + pad),
        max(max_y, geom_max_y + pad),
    )


def arrange_viewports(sizes, placement, gap=VIEW_GAP_FEET):
    """Place view paper sizes on a Y-up sheet.

    sizes is a list of (width, height). The first size is the first view.
    Vertical stack puts that view on top. Horizontal stack puts it on the
    left. Grid, 2 across fills the top row from the left.

    Returns (centers, total_width, total_height). Centers are (x, y) of each
    view, with the content box origin at (0, 0).
    """
    if not sizes:
        return [], 0.0, 0.0
    gap = gap if gap and len(sizes) > 1 else 0.0
    if placement == PLACEMENT_HORIZONTAL:
        return _arrange_horizontal(sizes, gap)
    if placement == PLACEMENT_GRID:
        return _arrange_grid(sizes, gap, columns=2)
    return _arrange_vertical(sizes, gap)


def shift_onto_sheet(centers, total_width, total_height, margin=SHEET_MARGIN_FEET):
    """Move content up and right by the sheet margin. Returns points and sheet size."""
    sheet_w = max(total_width + 2.0 * margin, MIN_SHEET_FEET)
    sheet_h = max(total_height + 2.0 * margin, MIN_SHEET_FEET)
    points = [(x + margin, y + margin) for x, y in centers]
    return points, sheet_w, sheet_h


def sanitize_sheet_number(value):
    """Sheet number Revit will accept."""
    cleaned = []
    for char in as_text(value):
        if char in _INVALID_SHEET_CHARS or ord(char) < 32:
            cleaned.append(u"-")
        else:
            cleaned.append(char)
    text = u"".join(cleaned).strip()
    if not text:
        text = u"FE"
    return text[:100]


def unique_sheet_number(prefix, mark, element_key, taken):
    """Next free sheet number. Updates taken."""
    base = sanitize_sheet_number(u"{}{}".format(as_text(prefix), as_text(mark or element_key)))
    if base not in taken:
        taken.add(base)
        return base
    index = 2
    while index < 500:
        candidate = sanitize_sheet_number(u"{}-{}".format(base, index))
        if candidate not in taken:
            taken.add(candidate)
            return candidate
        index += 1
    taken.add(base)
    return base


def sheet_name_for(mark, family_name, type_name):
    parts = [as_text(part).strip() for part in (mark, family_name, type_name)]
    parts = [part for part in parts if part]
    name = u" ".join(parts) if parts else u"Family elevation"
    return name[:120]


def is_door_plan_symbol(name):
    """True for door subcategories that are the 2D plan representation."""
    text = as_text(name).strip().lower()
    if not text:
        return False
    return "plan" in text


def field_choices(parameter_names):
    """Group/sort list: identity fields, then every other parameter name."""
    extra = []
    seen = set(FIXED_FIELDS)
    for name in parameter_names or []:
        text = as_text(name).strip()
        if not text or text in seen:
            continue
        seen.add(text)
        extra.append(text)
    extra.sort(key=lambda item: item.lower())
    return list(FIXED_FIELDS) + extra


def _arrange_vertical(sizes, gap):
    total_w = max(width for width, height in sizes)
    total_h = sum(height for width, height in sizes) + gap * (len(sizes) - 1)
    centers = []
    top = total_h
    for width, height in sizes:
        centers.append((total_w / 2.0, top - height / 2.0))
        top -= height + gap
    return centers, total_w, total_h


def _arrange_horizontal(sizes, gap):
    total_w = sum(width for width, height in sizes) + gap * (len(sizes) - 1)
    total_h = max(height for width, height in sizes)
    centers = []
    left = 0.0
    for width, height in sizes:
        centers.append((left + width / 2.0, total_h / 2.0))
        left += width + gap
    return centers, total_w, total_h


def _arrange_grid(sizes, gap, columns):
    rows = []
    index = 0
    while index < len(sizes):
        rows.append(list(sizes[index:index + columns]))
        index += columns
    row_heights = [max(height for width, height in row) for row in rows]
    row_widths = []
    for row in rows:
        width = sum(item[0] for item in row)
        if len(row) > 1:
            width += gap * (len(row) - 1)
        row_widths.append(width)
    total_w = max(row_widths)
    total_h = sum(row_heights) + gap * (len(rows) - 1)
    centers = []
    top = total_h
    for row, row_height in zip(rows, row_heights):
        left = 0.0
        for width, height in row:
            centers.append((left + width / 2.0, top - row_height / 2.0))
            left += width + gap
        top -= row_height + gap
    return centers, total_w, total_h
