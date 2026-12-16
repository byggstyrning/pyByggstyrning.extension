# -*- coding: utf-8 -*-
"""Create cropped plan and elevation views for family instances, one sheet per instance."""

__title__ = "Family\nElevations"
__author__ = "pyByggstyrning"
__highlight__ = "new"
__doc__ = """Create views for family instances and place them on one small sheet each.

Add any mix of elevations and plan crops. Place them in a vertical stack,
a horizontal stack, or a two-column grid. Group by and Sort by list every
visible parameter on the selected families. Extra parameters can be added
as columns in the instance table.
"""

import clr
clr.AddReference("System")
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")

from System.Collections.Generic import List
from System.Collections.ObjectModel import ObservableCollection
from System.ComponentModel import ListSortDirection
from System.Windows import Visibility
from System.Windows.Controls import (
    DataGridEditingUnit,
    DataGridLength,
    DataGridTextColumn,
)
from System.Windows.Data import Binding, IValueConverter

from Autodesk.Revit.DB import (
    FilteredElementCollector, BuiltInParameter,
    ViewFamilyType, ViewFamily, View, ViewSheet, Viewport, ViewSection,
    XYZ, ElementId, Transform, BoundingBoxXYZ,
    UnitUtils, Transaction, SubTransaction,
    FamilyInstance, LocationPoint, LocationCurve,
    ViewDuplicateOption,
)

import sys
import os.path as op
from pyrevit import DB
from pyrevit import forms, script

script_path = __file__
pushbutton_dir = op.dirname(script_path)
panel_dir = op.dirname(pushbutton_dir)
tab_dir = op.dirname(panel_dir)
extension_dir = op.dirname(tab_dir)
lib_path = op.join(extension_dir, "lib")

if lib_path in sys.path:
    sys.path.remove(lib_path)
sys.path.insert(0, lib_path)

# pyRevit keeps lib modules loaded for the whole Revit session, so a new
# function is missing until this module is read from disk again.
_fe_file = op.join(lib_path, "revit", "family_elevations.py")
_fe_cached = sys.modules.get("revit.family_elevations")
_fe_cached_file = getattr(_fe_cached, "__file__", "") if _fe_cached is not None else ""
_fe_same = (
    _fe_cached is not None
    and op.normcase(op.normpath(_fe_cached_file)) == op.normcase(op.normpath(_fe_file))
)
if _fe_same:
    try:
        _fe_reload = reload
    except NameError:
        from importlib import reload as _fe_reload
    _fe_reload(_fe_cached)
else:
    try:
        import imp
        imp.load_source("revit.family_elevations", _fe_file)
    except Exception:
        from importlib.machinery import SourceFileLoader
        sys.modules["revit.family_elevations"] = SourceFileLoader(
            "revit.family_elevations", _fe_file
        ).load_module()

from revit.compat import get_element_id_value
from revit.family_elevations import (
    FIXED_FIELDS,
    PLACEMENTS,
    VIEW_KINDS,
    VIEW_OFFSET_FEET,
    arrange_viewports,
    extend_centered_crop,
    field_choices,
    sanitize_sheet_number,
    section_box_extents,
    shift_onto_sheet,
    sheet_name_for,
    unique_sheet_number,
)

logger = script.get_logger()
DEBUG_MODE = False

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument

_COLUMN_WIDTHS = {
    "Category": 110,
    "Mark": 80,
    "Family": 140,
    "Type": 120,
    "Level": 100,
    "Comments": 160,
}


# =============================================================================
# Helpers
# =============================================================================

def _mm_to_feet(millimetres):
    try:
        return UnitUtils.ConvertToInternalUnits(millimetres, DB.UnitTypeId.Millimeters)
    except Exception:
        return millimetres / 304.8


def _parse_mm(text, default):
    try:
        return float(unicode(text).strip().replace(",", "."))
    except Exception:
        return default


def _get_bbox_crop_dimensions(element):
    """Return (plan width, height) in feet. Plan width is the larger of X and Y."""
    bbox = element.get_BoundingBox(None)
    if not bbox:
        return 3.0, 7.0
    plan_width = max(abs(bbox.Max.X - bbox.Min.X), abs(bbox.Max.Y - bbox.Min.Y))
    height = abs(bbox.Max.Z - bbox.Min.Z)
    if plan_width < 0.01:
        plan_width = 3.0
    if height < 0.01:
        height = 7.0
    return plan_width, height


def _get_bbox_center(element):
    bbox = element.get_BoundingBox(None)
    if not bbox:
        return XYZ(0, 0, 0)
    return XYZ(
        (bbox.Min.X + bbox.Max.X) / 2.0,
        (bbox.Min.Y + bbox.Max.Y) / 2.0,
        (bbox.Min.Z + bbox.Max.Z) / 2.0,
    )


def _get_family_instance_location_point(instance):
    try:
        loc = instance.Location
        if loc is None:
            return None
        if isinstance(loc, LocationPoint):
            return loc.Point
        if isinstance(loc, LocationCurve):
            crv = loc.Curve
            if crv:
                return crv.Evaluate(0.5, True)
    except Exception as ex:
        logger.debug("FamilyInstance location error: {}".format(ex))
    return None


def _is_annotation_category(cat):
    if not cat:
        return False
    try:
        return cat.CategoryType == DB.CategoryType.Annotation
    except Exception:
        return False


def _discover_family_instance_category_names():
    names = set()
    for fi in FilteredElementCollector(doc).OfClass(FamilyInstance).ToElements():
        try:
            cat = fi.Category
            if not cat or not cat.Name or _is_annotation_category(cat):
                continue
            names.add(cat.Name)
        except Exception:
            pass
    return sorted(names)


def _parameter_is_visible(param):
    try:
        defin = param.Definition
        if defin is None or not defin.Name:
            return False
        if hasattr(defin, "Visible") and not defin.Visible:
            return False
        return True
    except Exception:
        return False


def _parameter_names_on(instance):
    """Visible instance and type parameter names for one family instance."""
    names = set()
    elements = [instance]
    try:
        if instance.Symbol:
            elements.append(instance.Symbol)
    except Exception:
        pass
    for element in elements:
        try:
            parameters = element.Parameters
        except Exception:
            continue
        for param in parameters:
            if not _parameter_is_visible(param):
                continue
            try:
                names.add(param.Definition.Name)
            except Exception:
                pass
    return names


def _format_parameter(param):
    if param is None or not param.HasValue:
        return u""
    try:
        if param.StorageType == DB.StorageType.String:
            return param.AsString() or u""
        text = param.AsValueString()
        if text:
            return text
    except Exception:
        pass
    try:
        return param.AsString() or u""
    except Exception:
        return u""


def _lookup_parameter_text(instance, name):
    elements = [instance]
    try:
        if instance.Symbol:
            elements.append(instance.Symbol)
    except Exception:
        pass
    for element in elements:
        try:
            param = element.LookupParameter(name)
        except Exception:
            param = None
        if param is not None:
            return _format_parameter(param)
    return u""


def _horizontal_facing(instance, back):
    direction = XYZ(0, 1, 0)
    try:
        facing = instance.FacingOrientation
        flat = XYZ(facing.X, facing.Y, 0)
        if flat.GetLength() > 1e-9:
            direction = flat.Normalize()
    except Exception as ex:
        logger.debug("Facing orientation: {}".format(ex))
    if back:
        direction = direction.Negate()
    return direction


def _view_name(prefix, mark):
    raw = u"{}{}".format(prefix or u"", mark or u"").strip()
    if not raw:
        return u"View"
    return sanitize_sheet_number(raw)


def _assign_view_name(view, name):
    try:
        view.Name = name
        return
    except Exception:
        pass
    for index in range(2, 200):
        try:
            view.Name = u"{} ({})".format(name, index)
            return
        except Exception:
            continue


def _level_id_for(instance, levels):
    try:
        level_id = instance.LevelId
        if level_id and level_id != ElementId.InvalidElementId:
            if doc.GetElement(level_id):
                return level_id
    except Exception:
        pass
    center = _get_bbox_center(instance)
    best_id = None
    best_distance = None
    for level in levels:
        distance = abs(level.Elevation - center.Z)
        if best_distance is None or distance < best_distance:
            best_id = level.Id
            best_distance = distance
    return best_id


def _extent_along(bbox, origin, axis):
    """Min and max of the bbox projected onto axis, measured from origin."""
    values = []
    for x_coord in (bbox.Min.X, bbox.Max.X):
        for y_coord in (bbox.Min.Y, bbox.Max.Y):
            for z_coord in (bbox.Min.Z, bbox.Max.Z):
                point = XYZ(x_coord, y_coord, z_coord)
                values.append((point - origin).DotProduct(axis))
    return min(values), max(values)


def _door_width_and_center(instance, right):
    """Width across the elevation, and the center shifted onto that axis."""
    origin = _get_family_instance_location_point(instance) or _get_bbox_center(instance)
    bbox = instance.get_BoundingBox(None)
    if not bbox:
        return origin, 3.0
    min_along, max_along = _extent_along(bbox, origin, right)
    width = max_along - min_along
    if width < 0.5:
        width = 0.5
    midpoint = (min_along + max_along) / 2.0
    center = XYZ(
        origin.X + right.X * midpoint,
        origin.Y + right.Y * midpoint,
        origin.Z,
    )
    return center, width


def _set_oriented_plan_crop(view, center, right, sheet_up, min_x, min_y, max_x, max_y):
    """Rotate the plan about the door center, then apply the crop edges.

    Revit often ignores a plan crop's transform and keeps the project
    origin. The corners are then written in whatever coordinate system
    the view actually stored, so the box still sits on the door.
    """
    crop = view.CropBox
    z_min = crop.Min.Z
    z_max = crop.Max.Z
    transform = Transform.Identity
    transform.Origin = XYZ(center.X, center.Y, crop.Transform.Origin.Z)
    transform.BasisX = right
    transform.BasisY = sheet_up
    transform.BasisZ = XYZ(0, 0, 1)
    crop.Transform = transform
    crop.Min = XYZ(min_x, min_y, z_min)
    crop.Max = XYZ(max_x, max_y, z_max)
    view.CropBox = crop

    applied = view.CropBox
    kept = applied.Transform
    inverse = kept.Inverse
    local_x = []
    local_y = []
    for corner_x, corner_y in (
        (min_x, min_y), (min_x, max_y), (max_x, min_y), (max_x, max_y),
    ):
        world = XYZ(
            center.X + right.X * corner_x + sheet_up.X * corner_y,
            center.Y + right.Y * corner_x + sheet_up.Y * corner_y,
            kept.Origin.Z,
        )
        local = inverse.OfPoint(world)
        local_x.append(local.X)
        local_y.append(local.Y)
    applied.Min = XYZ(min(local_x), min(local_y), applied.Min.Z)
    applied.Max = XYZ(max(local_x), max(local_y), applied.Max.Z)
    view.CropBox = applied
    view.CropBoxActive = True
    view.CropBoxVisible = False


def _leaf_width(instance, fallback):
    """Door leaf length, used to extend the plan toward the swing."""
    elements = [instance]
    try:
        if instance.Symbol:
            elements.append(instance.Symbol)
    except Exception:
        pass
    built_ins = []
    for built_in_name in ("DOOR_WIDTH", "FAMILY_WIDTH_PARAM", "FURNITURE_WIDTH"):
        built_in = getattr(DB.BuiltInParameter, built_in_name, None)
        if built_in is not None:
            built_ins.append(built_in)
    for element in elements:
        for built_in in built_ins:
            try:
                param = element.get_Parameter(built_in)
            except Exception:
                param = None
            if param and param.HasValue and param.StorageType == DB.StorageType.Double:
                value = param.AsDouble()
                if value > 0.2:
                    return value
        for name in ("Width", "Bredd"):
            try:
                param = element.LookupParameter(name)
            except Exception:
                param = None
            if param and param.HasValue and param.StorageType == DB.StorageType.Double:
                value = param.AsDouble()
                if value > 0.2:
                    return value
    return fallback


def _set_plan_crop(view, min_x, min_y, max_x, max_y):
    crop = view.CropBox
    inverse = crop.Transform.Inverse
    first = inverse.OfPoint(XYZ(min_x, min_y, 0))
    second = inverse.OfPoint(XYZ(max_x, max_y, 0))
    crop.Min = XYZ(min(first.X, second.X), min(first.Y, second.Y), crop.Min.Z)
    crop.Max = XYZ(max(first.X, second.X), max(first.Y, second.Y), crop.Max.Z)
    view.CropBox = crop
    view.CropBoxActive = True
    view.CropBoxVisible = False


def _enable_annotation_crop(view):
    try:
        param = view.get_Parameter(BuiltInParameter.VIEWER_ANNOTATION_CROP_ACTIVE)
        if param and not param.IsReadOnly:
            param.Set(1)
    except Exception:
        pass


def _isolate_instance(view, instance):
    try:
        ids = List[ElementId]()
        ids.Add(instance.Id)
        view.IsolateElementsTemporary(ids)
    except Exception as ex:
        logger.debug("Could not isolate instance: {}".format(ex))


def _paper_size(view):
    try:
        if view.CropBoxActive:
            crop = view.CropBox
            model_width = abs(crop.Max.X - crop.Min.X)
            model_height = abs(crop.Max.Y - crop.Min.Y)
            scale = view.Scale or 50
            if model_width > 0.01 and model_height > 0.01:
                return (model_width / float(scale), model_height / float(scale))
    except Exception as ex:
        if DEBUG_MODE:
            logger.debug("Paper size: {}".format(ex))
    return (0.15, 0.2)


def _as_name_list(picked):
    if not picked:
        return []
    if isinstance(picked, basestring):
        return [picked]
    return list(picked)


def _taken_sheet_numbers():
    taken = set()
    for sheet in FilteredElementCollector(doc).OfClass(ViewSheet).ToElements():
        try:
            if sheet.SheetNumber:
                taken.add(sheet.SheetNumber)
        except Exception:
            pass
    return taken


# =============================================================================
# Data classes
# =============================================================================

class CategoryFilterItem(forms.Reactive):
    def __init__(self, category_name, is_selected=False):
        super(CategoryFilterItem, self).__init__()
        self._category_name = category_name
        self._is_selected = is_selected

    @property
    def CategoryName(self):
        return self._category_name

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, value):
        self._is_selected = value
        self.OnPropertyChanged("IsSelected")


class ViewRecipe(forms.Reactive):
    """One view to generate for every selected instance."""

    def __init__(self, kind, prefix, padding, isolate=False):
        super(ViewRecipe, self).__init__()
        self._kind = kind
        self._prefix = prefix
        self._padding = padding
        self._isolate = bool(isolate)
        self._rotate_plan = True
        self._scale = u"1:50"
        self._view_type = None
        self._template = None

    @property
    def Kind(self):
        return self._kind

    @Kind.setter
    def Kind(self, value):
        self._kind = value
        self.OnPropertyChanged("Kind")

    @property
    def NamePrefix(self):
        return self._prefix

    @NamePrefix.setter
    def NamePrefix(self, value):
        self._prefix = value
        self.OnPropertyChanged("NamePrefix")

    @property
    def PaddingText(self):
        return self._padding

    @PaddingText.setter
    def PaddingText(self, value):
        self._padding = value
        self.OnPropertyChanged("PaddingText")

    @property
    def Isolate(self):
        return self._isolate

    @Isolate.setter
    def Isolate(self, value):
        self._isolate = bool(value)
        self.OnPropertyChanged("Isolate")

    @property
    def RotatePlan(self):
        return self._rotate_plan

    @RotatePlan.setter
    def RotatePlan(self, value):
        self._rotate_plan = bool(value)
        self.OnPropertyChanged("RotatePlan")

    @property
    def Scale(self):
        return self._scale

    @Scale.setter
    def Scale(self, value):
        self._scale = value or u"1:50"
        self.OnPropertyChanged("Scale")

    @property
    def ViewType(self):
        return self._view_type

    @ViewType.setter
    def ViewType(self, value):
        self._view_type = value
        self.OnPropertyChanged("ViewTypeName")

    @property
    def ViewTypeName(self):
        if self._view_type is None:
            return u""
        return self._view_type.Name or u""

    @property
    def ViewTypeId(self):
        if self._view_type is None:
            return None
        return self._view_type.Id

    @property
    def Template(self):
        return self._template

    @Template.setter
    def Template(self, value):
        self._template = value
        self.OnPropertyChanged("TemplateName")

    @property
    def TemplateName(self):
        if self._template is None or self._template.Id is None:
            return u""
        return self._template.Name or u""

    @property
    def TemplateId(self):
        if self._template is None:
            return None
        return self._template.Id

    def scale_number(self):
        try:
            return int(unicode(self._scale).split(":")[1])
        except Exception:
            return 50


class FamilyInstanceData(forms.Reactive):
    """One instance row. Field values are looked up by name."""

    def __init__(self, instance):
        super(FamilyInstanceData, self).__init__()
        self.instance = instance
        self.instance_id = instance.Id

        mark = u""
        try:
            param = instance.get_Parameter(BuiltInParameter.ALL_MODEL_MARK)
            if param and param.HasValue:
                mark = param.AsString() or u""
        except Exception:
            pass

        family_name = u""
        type_name = u""
        try:
            symbol = instance.Symbol
            family_name = symbol.Family.Name if symbol and symbol.Family else u""
            type_name = instance.Name or u""
        except Exception:
            pass

        category_name = u""
        try:
            category = instance.Category
            category_name = category.Name if category else u""
        except Exception:
            pass

        level_name = u""
        try:
            if instance.LevelId and instance.LevelId != ElementId.InvalidElementId:
                level = doc.GetElement(instance.LevelId)
                if level:
                    level_name = level.Name or u""
        except Exception:
            pass

        comments = u""
        try:
            param = instance.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
            if param and param.HasValue:
                comments = param.AsString() or u""
        except Exception:
            pass

        self._values = {
            u"Category": category_name,
            u"Family": family_name,
            u"Type": type_name,
            u"Level": level_name,
            u"Mark": mark,
            u"Comments": comments,
        }

    def value_of(self, name):
        key = unicode(name or u"")
        if key in self._values:
            return self._values[key]
        return _lookup_parameter_text(self.instance, key)

    def ensure_field(self, name):
        key = unicode(name or u"")
        if key not in self._values:
            self._values[key] = _lookup_parameter_text(self.instance, key)
            self.OnPropertyChanged("Item")

    def matches_search(self, search_text):
        if not search_text:
            return True
        haystack = u" ".join(self._values.values()).lower()
        return search_text.lower() in haystack


class TemplateItem:
    def __init__(self, view=None):
        self.view = view
        self.Name = view.Name if view else "<None>"
        self.Id = view.Id if view else None
        try:
            self.ViewType = view.ViewType if view else None
        except Exception:
            self.ViewType = None

    def __str__(self):
        return self.Name


class ViewTypeItem:
    def __init__(self, vft):
        self.vft = vft
        self.Id = vft.Id if vft else None
        try:
            self.ViewFamily = vft.ViewFamily
        except Exception:
            self.ViewFamily = None
        try:
            self.Name = vft.get_Parameter(BuiltInParameter.ALL_MODEL_TYPE_NAME).AsString() or ""
        except Exception:
            self.Name = ""


class RowFieldConverter(IValueConverter):
    """Bind a grid column to FamilyInstanceData.value_of(parameter name)."""

    def Convert(self, value, target_type, parameter, culture):
        if value is None or parameter is None:
            return u""
        try:
            return value.value_of(parameter) or u""
        except Exception:
            return u""

    def ConvertBack(self, value, target_type, parameter, culture):
        return value


# =============================================================================
# Window
# =============================================================================

class FamilyElevationsWindow(forms.WPFWindow):
    """Pick instances, the views to build, and how those views sit on each sheet."""

    def __init__(self):
        xaml_file = op.join(pushbutton_dir, "FamilyElevationsWindow.xaml")
        forms.WPFWindow.__init__(self, xaml_file)

        try:
            from styles import load_styles_to_window
            load_styles_to_window(self)
        except Exception as ex:
            logger.debug("Could not load styles: {}".format(ex))

        self.all_instances_data = []
        self.instances_data = ObservableCollection[FamilyInstanceData]()
        self.view_recipes = ObservableCollection[ViewRecipe]()
        self.created_sheets = []
        self._discovered = set()
        self._column_names = []
        self._extra_columns = []
        self._field_converter = RowFieldConverter()
        self._suppress_category_reload = False
        self._failures = []
        self._loading_view_options = False
        self._section_types = []
        self._plan_types = []
        self._templates = []
        self._blank_template = TemplateItem(None)

        self._category_items = ObservableCollection[CategoryFilterItem]()
        self._category_display = ObservableCollection[CategoryFilterItem]()

        self._collect_view_types()
        self._collect_templates()
        self._setup_view_option_lists()
        self._setup_placement()
        self._setup_field_combos()
        self._setup_view_grid()
        self._setup_instance_columns()
        self._populate_category_filters()
        self._sync_category_list_display()
        self.categoryListBox.ItemsSource = self._category_display
        self._load_instances()

        self.instancesDataGrid.ItemsSource = self.instances_data
        self.view_recipes.Add(self._make_recipe("Elevation", u"Elev - ", u"300"))
        self.view_recipes.Add(self._make_recipe("Plan", u"Plan - ", u"2000"))
        self.viewsDataGrid.ItemsSource = self.view_recipes
        if self.view_recipes.Count:
            self.viewsDataGrid.SelectedIndex = 0
        self.viewOptionsPanel.IsEnabled = self.viewsDataGrid.SelectedItem is not None

        try:
            self.instancesDataGrid.UnselectAll()
        except Exception:
            pass
        self._update_category_selection_count()
        self._update_selection_count()

    def _collect_view_types(self):
        for vft in FilteredElementCollector(doc).OfClass(ViewFamilyType).ToElements():
            try:
                item = ViewTypeItem(vft)
                if item.ViewFamily == ViewFamily.Section:
                    self._section_types.append(item)
                elif item.ViewFamily == ViewFamily.FloorPlan:
                    self._plan_types.append(item)
            except Exception as ex:
                logger.debug("View family type: {}".format(ex))
        self._section_types.sort(key=lambda item: item.Name or "")
        self._plan_types.sort(key=lambda item: item.Name or "")

    def _collect_templates(self):
        templates = []
        for view in FilteredElementCollector(doc).OfClass(View).ToElements():
            try:
                if not view.IsTemplate:
                    continue
                if view.ViewType not in (DB.ViewType.Section, DB.ViewType.FloorPlan):
                    continue
                templates.append(TemplateItem(view))
            except Exception:
                pass
        self._templates = sorted(templates, key=lambda item: item.Name or "")

    def _setup_view_option_lists(self):
        for kind in VIEW_KINDS:
            self.viewKindComboBox.Items.Add(kind)
        for scale in ("1:10", "1:20", "1:50", "1:100"):
            self.viewScaleComboBox.Items.Add(scale)
        self.viewOptionsPanel.IsEnabled = False

    def _types_for_kind(self, kind):
        if kind == "Plan":
            return self._plan_types
        return self._section_types

    def _template_view_type(self, kind):
        if kind == "Plan":
            return DB.ViewType.FloorPlan
        return DB.ViewType.Section

    def _make_recipe(self, kind, prefix, padding):
        recipe = ViewRecipe(kind, prefix, padding)
        recipe.Scale = u"1:50"
        types = self._types_for_kind(kind)
        recipe.ViewType = types[0] if types else None
        recipe.Template = self._blank_template
        return recipe

    def _selected_view(self):
        try:
            return self.viewsDataGrid.SelectedItem
        except Exception:
            return None

    def _fill_type_combo(self, recipe):
        self.viewTypeLabel.Text = "Plan type" if recipe.Kind == "Plan" else "Section type"
        self.viewTypeComboBox.Items.Clear()
        for item in self._types_for_kind(recipe.Kind):
            self.viewTypeComboBox.Items.Add(item)
        match = None
        for item in self.viewTypeComboBox.Items:
            if recipe.ViewType is not None and item.Id == recipe.ViewType.Id:
                match = item
                break
        if match is None and self.viewTypeComboBox.Items.Count:
            match = self.viewTypeComboBox.Items[0]
            recipe.ViewType = match
        self.viewTypeComboBox.SelectedItem = match

    def _fill_template_combo(self, recipe):
        wanted = self._template_view_type(recipe.Kind)
        self.viewTemplateComboBox.Items.Clear()
        self.viewTemplateComboBox.Items.Add(self._blank_template)
        for item in self._templates:
            if item.ViewType == wanted:
                self.viewTemplateComboBox.Items.Add(item)
        match = self._blank_template
        for item in self.viewTemplateComboBox.Items:
            if recipe.TemplateId is not None and item.Id == recipe.TemplateId:
                match = item
                break
        if match is self._blank_template and recipe.TemplateId is not None:
            recipe.Template = self._blank_template
        self.viewTemplateComboBox.SelectedItem = match

    def _show_selected_view(self):
        recipe = self._selected_view()
        self._loading_view_options = True
        try:
            if recipe is None:
                self.viewOptionsPanel.IsEnabled = False
                self.viewOptionsTitle.Text = "Select a view"
                return
            self.viewOptionsPanel.IsEnabled = True
            self.viewOptionsTitle.Text = recipe.Kind or u"View"
            self.viewKindComboBox.SelectedItem = recipe.Kind
            self.namePrefixTextBox.Text = recipe.NamePrefix or u""
            self.paddingTextBox.Text = recipe.PaddingText or u""
            if recipe.Scale in [self.viewScaleComboBox.Items[i] for i in range(self.viewScaleComboBox.Items.Count)]:
                self.viewScaleComboBox.SelectedItem = recipe.Scale
            else:
                self.viewScaleComboBox.SelectedItem = u"1:50"
                recipe.Scale = u"1:50"
            self._fill_type_combo(recipe)
            self._fill_template_combo(recipe)
            self.viewIsolateCheckBox.IsChecked = bool(recipe.Isolate)
            is_plan = recipe.Kind == "Plan"
            self.viewRotateCheckBox.Visibility = Visibility.Visible if is_plan else Visibility.Collapsed
            self.viewRotateCheckBox.IsChecked = bool(recipe.RotatePlan)
        finally:
            self._loading_view_options = False

    def _align_recipe_to_kind(self, recipe):
        types = self._types_for_kind(recipe.Kind)
        type_ids = [item.Id for item in types]
        if recipe.ViewType is None or recipe.ViewType.Id not in type_ids:
            recipe.ViewType = types[0] if types else None
        wanted = self._template_view_type(recipe.Kind)
        if recipe.Template is not None and recipe.Template.ViewType not in (None, wanted):
            recipe.Template = self._blank_template

    def _setup_placement(self):
        for name in PLACEMENTS:
            self.placementComboBox.Items.Add(name)
        self.placementComboBox.SelectedIndex = 0

    def _setup_field_combos(self):
        self._refresh_field_combos()

    def _refresh_field_combos(self):
        choices = field_choices(self._discovered)
        self._set_combo_items(self.groupByComboBox, choices, u"Level")
        self._set_combo_items(self.sortByComboBox, choices, u"Mark")

    def _set_combo_items(self, combo, items, preferred):
        current = combo.SelectedItem
        combo.Items.Clear()
        for item in items:
            combo.Items.Add(item)
        if current in items:
            combo.SelectedItem = current
        elif preferred in items:
            combo.SelectedItem = preferred
        elif combo.Items.Count:
            combo.SelectedIndex = 0

    def _setup_view_grid(self):
        columns = (
            ("View", "Kind", 130),
            ("Prefix", "NamePrefix", 110),
            ("Scale", "Scale", 70),
            ("Template", "TemplateName", 140),
        )
        for header, path, width in columns:
            column = DataGridTextColumn()
            column.Header = header
            column.Binding = Binding(path)
            column.Width = DataGridLength(width)
            column.IsReadOnly = True
            self.viewsDataGrid.Columns.Add(column)

    def _setup_instance_columns(self):
        for name in FIXED_FIELDS:
            self._append_column(name, locked=True)

    def _append_column(self, name, locked=False):
        column = DataGridTextColumn()
        column.Header = name
        column.SortMemberPath = name
        column.Width = DataGridLength(_COLUMN_WIDTHS.get(name, 120))
        column.IsReadOnly = True
        binding = Binding(".")
        binding.Converter = self._field_converter
        binding.ConverterParameter = name
        column.Binding = binding
        self.instancesDataGrid.Columns.Add(column)
        self._column_names.append(name)
        if not locked:
            self._extra_columns.append(name)

    def _populate_category_filters(self):
        self._category_items.Clear()
        for name in _discover_family_instance_category_names():
            self._category_items.Add(CategoryFilterItem(name, False))

    def _sync_category_list_display(self):
        self._category_display.Clear()
        search = u""
        if self.categorySearchTextBox:
            search = (self.categorySearchTextBox.Text or u"").strip().lower()
        for item in self._category_items:
            if not search or search in item.CategoryName.lower():
                self._category_display.Add(item)

    def _update_category_selection_count(self):
        selected = sum(1 for item in self._category_items if item.IsSelected)
        total = self._category_items.Count
        self.categorySelectionCountText.Text = "{} of {} categories included".format(selected, total)

    def _selected_category_names(self):
        return [item.CategoryName for item in self._category_items if item.IsSelected]

    def _load_instances(self):
        self.all_instances_data = []
        allowed = set(self._selected_category_names())
        discovered = set()
        seen_symbols = set()

        if allowed:
            for instance in FilteredElementCollector(doc).OfClass(FamilyInstance).ToElements():
                try:
                    category = instance.Category
                    if not category or not category.Name or category.Name not in allowed:
                        continue
                    if _is_annotation_category(category):
                        continue
                    symbol_key = None
                    try:
                        symbol_key = instance.Symbol.UniqueId
                    except Exception:
                        symbol_key = unicode(get_element_id_value(instance.Id))
                    if symbol_key not in seen_symbols:
                        seen_symbols.add(symbol_key)
                        discovered.update(_parameter_names_on(instance))
                    row = FamilyInstanceData(instance)
                    for name in self._extra_columns:
                        row.ensure_field(name)
                    self.all_instances_data.append(row)
                except Exception as ex:
                    logger.debug("Skipping instance: {}".format(ex))

        self.all_instances_data.sort(
            key=lambda row: (
                row.value_of("Category"),
                row.value_of("Family"),
                row.value_of("Mark"),
                row.value_of("Type"),
            )
        )
        self._discovered = discovered
        self._refresh_field_combos()
        self._apply_search_filter()
        self._update_category_selection_count()

    def _apply_search_filter(self):
        search_text = u""
        if self.instanceSearchTextBox:
            search_text = self.instanceSearchTextBox.Text or u""
        self.instances_data.Clear()
        for item in self.all_instances_data:
            if item.matches_search(search_text):
                self.instances_data.Add(item)
        try:
            self.instancesDataGrid.UnselectAll()
        except Exception:
            pass
        self._update_selection_count()

    def _update_selection_count(self):
        selected = 0
        try:
            selected = self.instancesDataGrid.SelectedItems.Count
        except Exception:
            pass
        shown = self.instances_data.Count
        total = len(self.all_instances_data)
        if shown < total:
            self.selectionCountText.Text = "{} selected ({} shown of {})".format(selected, shown, total)
        else:
            self.selectionCountText.Text = "{} of {} instances selected".format(selected, total)

    def _read_recipes(self):
        recipes = []
        for recipe in self.view_recipes:
            kind = recipe.Kind or u""
            if kind not in VIEW_KINDS:
                continue
            recipes.append({
                "kind": kind,
                "prefix": recipe.NamePrefix or u"",
                "padding_mm": _parse_mm(recipe.PaddingText, 300.0),
                "isolate": bool(recipe.Isolate),
                "rotate_plan": bool(recipe.RotatePlan),
                "scale": recipe.scale_number(),
                "view_type_id": recipe.ViewTypeId,
                "template_id": recipe.TemplateId,
            })
        return recipes

    def _get_selected_instances(self):
        selected = []
        try:
            for item in self.instancesDataGrid.SelectedItems:
                selected.append(item)
        except Exception:
            pass
        return selected

    def _commit_grids(self):
        for grid in (self.viewsDataGrid, self.instancesDataGrid):
            try:
                grid.CommitEdit(DataGridEditingUnit.Row, True)
            except Exception:
                pass
            try:
                grid.CommitEdit()
            except Exception:
                pass

    def _move_view(self, delta):
        index = self.viewsDataGrid.SelectedIndex
        target = index + delta
        if index < 0 or target < 0 or target >= self.view_recipes.Count:
            return
        item = self.view_recipes[index]
        self.view_recipes.RemoveAt(index)
        self.view_recipes.Insert(target, item)
        self.viewsDataGrid.SelectedIndex = target

    def viewsDataGrid_SelectionChanged(self, sender, args):
        self._show_selected_view()

    def viewKindComboBox_SelectionChanged(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        kind = self.viewKindComboBox.SelectedItem
        if recipe is None or kind not in VIEW_KINDS or kind == recipe.Kind:
            return
        recipe.Kind = kind
        self._align_recipe_to_kind(recipe)
        self._loading_view_options = True
        try:
            self.viewOptionsTitle.Text = kind
            self.viewRotateCheckBox.Visibility = Visibility.Visible if kind == "Plan" else Visibility.Collapsed
            self._fill_type_combo(recipe)
            self._fill_template_combo(recipe)
        finally:
            self._loading_view_options = False

    def namePrefixTextBox_TextChanged(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        if recipe is None:
            return
        recipe.NamePrefix = self.namePrefixTextBox.Text or u""

    def paddingTextBox_TextChanged(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        if recipe is None:
            return
        recipe.PaddingText = self.paddingTextBox.Text or u""

    def viewScaleComboBox_SelectionChanged(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        scale = self.viewScaleComboBox.SelectedItem
        if recipe is None or not scale:
            return
        recipe.Scale = scale

    def viewTypeComboBox_SelectionChanged(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        picked = self.viewTypeComboBox.SelectedItem
        if recipe is None or picked is None:
            return
        recipe.ViewType = picked

    def viewTemplateComboBox_SelectionChanged(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        picked = self.viewTemplateComboBox.SelectedItem
        if recipe is None or picked is None:
            return
        recipe.Template = picked

    def viewIsolateCheckBox_Changed(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        if recipe is None:
            return
        recipe.Isolate = bool(self.viewIsolateCheckBox.IsChecked)

    def viewRotateCheckBox_Changed(self, sender, args):
        if self._loading_view_options:
            return
        recipe = self._selected_view()
        if recipe is None:
            return
        recipe.RotatePlan = bool(self.viewRotateCheckBox.IsChecked)

    # -------------------------------------------------------------------------
    # Events
    # -------------------------------------------------------------------------

    def categorySearchTextBox_TextChanged(self, sender, args):
        self._sync_category_list_display()

    def categorySelectAllButton_Click(self, sender, args):
        self._set_all_categories(True)

    def categoryDeselectAllButton_Click(self, sender, args):
        self._set_all_categories(False)

    def _set_all_categories(self, selected):
        self._suppress_category_reload = True
        try:
            for item in self._category_items:
                item.IsSelected = selected
        finally:
            self._suppress_category_reload = False
        self._load_instances()

    def categoryFilterCheckBox_Changed(self, sender, args):
        if self._suppress_category_reload:
            return
        self._load_instances()

    def instanceSearchTextBox_TextChanged(self, sender, args):
        self._apply_search_filter()

    def instancesDataGrid_SelectionChanged(self, sender, args):
        self._update_selection_count()

    def instancesDataGrid_Sorting(self, sender, args):
        args.Handled = True
        name = args.Column.SortMemberPath
        if not name:
            return
        reverse = args.Column.SortDirection == ListSortDirection.Ascending
        new_direction = ListSortDirection.Descending if reverse else ListSortDirection.Ascending
        for column in self.instancesDataGrid.Columns:
            column.SortDirection = None
        args.Column.SortDirection = new_direction
        rows = list(self.instances_data)
        rows.sort(key=lambda row: (row.value_of(name) or u"").lower(), reverse=reverse)
        self.instances_data.Clear()
        for row in rows:
            self.instances_data.Add(row)

    def instanceSelectAllFilteredButton_Click(self, sender, args):
        try:
            self.instancesDataGrid.SelectAll()
        except Exception:
            pass
        self._update_selection_count()

    def instanceDeselectAllFilteredButton_Click(self, sender, args):
        try:
            self.instancesDataGrid.UnselectAll()
        except Exception:
            pass
        self._update_selection_count()

    def addViewButton_Click(self, sender, args):
        kinds = [recipe.Kind for recipe in self.view_recipes]
        if "Plan" not in kinds:
            recipe = self._make_recipe("Plan", u"Plan - ", u"2000")
        elif "Elevation" not in kinds:
            recipe = self._make_recipe("Elevation", u"Elev - ", u"300")
        else:
            recipe = self._make_recipe("Elevation (back)", u"Elev back - ", u"300")
        self.view_recipes.Add(recipe)
        self.viewsDataGrid.SelectedItem = recipe

    def removeViewButton_Click(self, sender, args):
        index = self.viewsDataGrid.SelectedIndex
        if index >= 0:
            self.view_recipes.RemoveAt(index)

    def viewUpButton_Click(self, sender, args):
        self._move_view(-1)

    def viewDownButton_Click(self, sender, args):
        self._move_view(1)

    def addParameterButton_Click(self, sender, args):
        shown = set(self._column_names)
        choices = sorted(
            (name for name in self._discovered if name not in shown),
            key=lambda name: name.lower(),
        )
        if not choices:
            forms.alert(
                "No further parameters on the selected categories. Include a category first.",
                title="Add parameter",
            )
            return
        picked = forms.SelectFromList.show(
            choices,
            title="Add parameters",
            button_name="Add columns",
            multiselect=True,
            width=420,
            height=520,
        )
        names = _as_name_list(picked)
        if not names:
            return
        for name in names:
            if name in shown:
                continue
            for row in self.all_instances_data:
                row.ensure_field(name)
            self._append_column(name)
            shown.add(name)
        try:
            self.instancesDataGrid.Items.Refresh()
        except Exception:
            pass

    def removeParameterButton_Click(self, sender, args):
        removable = [name for name in self._column_names if name not in FIXED_FIELDS]
        if not removable:
            forms.alert("Only added parameter columns can be removed.", title="Remove parameter")
            return
        picked = forms.SelectFromList.show(
            removable,
            title="Remove parameters",
            button_name="Remove columns",
            multiselect=True,
            width=420,
            height=420,
        )
        names = set(_as_name_list(picked))
        if not names:
            return
        for column in list(self.instancesDataGrid.Columns):
            if column.SortMemberPath in names:
                self.instancesDataGrid.Columns.Remove(column)
        self._column_names = [name for name in self._column_names if name not in names]
        self._extra_columns = [name for name in self._extra_columns if name not in names]

    def cancelButton_Click(self, sender, args):
        self.Close()

    def createButton_Click(self, sender, args):
        self._commit_grids()
        selected = self._get_selected_instances()
        recipes = self._read_recipes()
        if not selected:
            forms.alert("No instances selected.", title="Family Elevations")
            return
        if not recipes:
            forms.alert("Add at least one view.", title="Family Elevations")
            return
        missing = [recipe["kind"] for recipe in recipes if recipe["view_type_id"] is None]
        if missing:
            forms.alert(
                "Choose a view type for: {}.".format(", ".join(missing)),
                title="Family Elevations",
            )
            return

        placement = self.placementComboBox.SelectedItem or PLACEMENTS[0]
        sheet_prefix = self.sheetPrefixTextBox.Text or u"FE-"
        group_by = self.groupByComboBox.SelectedItem or u"Level"
        sort_by = self.sortByComboBox.SelectedItem or u"Mark"

        self.Close()
        try:
            title = "Creating sheets ({} instances)".format(len(selected))
            with forms.ProgressBar(title=title) as progress:
                self._create_sheets(
                    selected, recipes, placement, sheet_prefix, group_by, sort_by, progress,
                )
            self._report_sheet_results()
            if self.created_sheets:
                try:
                    uidoc.ActiveView = self.created_sheets[0]
                except Exception as ex:
                    logger.warning("Could not open the first sheet: {}".format(ex))
        except Exception as ex:
            logger.error("Error creating sheets: {}".format(ex))
            forms.alert("Error creating sheets: {}".format(ex), title="Family Elevations")

    # -------------------------------------------------------------------------
    # Creation
    # -------------------------------------------------------------------------

    def _create_sheets(self, selected, recipes, placement, sheet_prefix, group_by, sort_by, progress):
        levels = list(FilteredElementCollector(doc).OfClass(DB.Level).ToElements())
        ordered = sorted(
            selected,
            key=lambda row: (
                (row.value_of(group_by) or u"").lower(),
                (row.value_of(sort_by) or u"").lower(),
                (row.value_of("Mark") or u"").lower(),
            ),
        )
        taken = _taken_sheet_numbers()
        self._failures = []
        total = len(ordered)

        self._plan_seeds = {}
        transaction = Transaction(doc, "Create family elevation sheets")
        transaction.Start()
        try:
            for index, row in enumerate(ordered):
                if progress:
                    progress.update_progress(index + 1, total)
                sub = SubTransaction(doc)
                sub.Start()
                try:
                    sheet = self._build_one_sheet(
                        row, recipes, placement, sheet_prefix, taken, levels,
                    )
                    sub.Commit()
                    if sheet:
                        self.created_sheets.append(sheet)
                except Exception as ex:
                    if sub.HasStarted() and not sub.HasEnded():
                        sub.RollBack()
                    mark = row.value_of("Mark") or unicode(get_element_id_value(row.instance_id))
                    logger.warning("Sheet for {} failed: {}".format(mark, ex))
                    self._failures.append(u"{}: {}".format(mark, ex))
            if self.created_sheets:
                transaction.Commit()
            elif transaction.HasStarted() and not transaction.HasEnded():
                transaction.RollBack()
        except Exception:
            if transaction.HasStarted() and not transaction.HasEnded():
                transaction.RollBack()
            raise

    def _report_sheet_results(self):
        failed = self._failures
        if failed and not self.created_sheets:
            forms.alert(
                "No sheets were created.\n\n{}".format(u"\n".join(failed[:8])),
                title="Family Elevations",
            )
        elif failed:
            forms.alert(
                "Created {} sheets. {} failed.\n\n{}".format(
                    len(self.created_sheets), len(failed), u"\n".join(failed[:8])
                ),
                title="Family Elevations",
            )

    def _build_one_sheet(self, row, recipes, placement, sheet_prefix, taken, levels):
        instance = row.instance
        mark = row.value_of("Mark") or unicode(get_element_id_value(instance.Id))
        views = []
        for recipe in recipes:
            view = self._create_one_view(instance, recipe, mark, levels)
            if view:
                views.append(view)
        if not views:
            raise Exception("No views were created")

        sizes = [_paper_size(view) for view in views]
        centers, total_width, total_height = arrange_viewports(sizes, placement)
        points, _sheet_width, _sheet_height = shift_onto_sheet(centers, total_width, total_height)

        sheet = ViewSheet.Create(doc, ElementId.InvalidElementId)
        sheet.SheetNumber = unique_sheet_number(
            sheet_prefix, mark, get_element_id_value(instance.Id), taken,
        )
        try:
            sheet.Name = sheet_name_for(mark, row.value_of("Family"), row.value_of("Type"))
        except Exception:
            sheet.Name = u"Family elevation"
        for view, (x_pos, y_pos) in zip(views, points):
            Viewport.Create(doc, sheet.Id, view.Id, XYZ(x_pos, y_pos, 0))
        return sheet

    def _create_one_view(self, instance, recipe, mark, levels):
        kind = recipe["kind"]
        padding = _mm_to_feet(recipe["padding_mm"])
        view_type_id = recipe.get("view_type_id")
        if view_type_id is None:
            raise Exception("No view type for {}".format(kind))
        if kind == "Plan":
            view = self._create_plan_view(instance, levels, view_type_id)
        elif kind.startswith("Elevation"):
            view = self._create_elevation_view(
                instance, view_type_id, padding, back=(u"back" in kind.lower()),
            )
        else:
            return None
        if view is None:
            return None

        _assign_view_name(view, _view_name(recipe["prefix"], mark))
        self._set_view_phase(view, instance)
        template_id = recipe.get("template_id")
        if template_id:
            try:
                view.ViewTemplateId = template_id
            except Exception:
                pass
        try:
            view.Scale = recipe.get("scale") or 50
        except Exception:
            pass
        if kind == "Plan":
            self._crop_plan(view, instance, padding, recipe.get("rotate_plan", True))
        view.CropBoxActive = True
        view.CropBoxVisible = False
        _enable_annotation_crop(view)
        if recipe.get("isolate"):
            _isolate_instance(view, instance)
        return view

    def _create_elevation_view(self, instance, section_type_id, padding, back):
        facing = _horizontal_facing(instance, back)
        up = XYZ(0, 0, 1)
        right = up.CrossProduct(facing)
        if right.GetLength() < 1e-9:
            right = XYZ(1, 0, 0)
        else:
            right = right.Normalize()
        center, width = _door_width_and_center(instance, right)
        bbox = instance.get_BoundingBox(None)
        height = abs(bbox.Max.Z - bbox.Min.Z) if bbox else 7.0
        if height < 0.01:
            height = 7.0
        origin = XYZ(
            center.X - facing.X * VIEW_OFFSET_FEET,
            center.Y - facing.Y * VIEW_OFFSET_FEET,
            center.Z,
        )
        low, high = section_box_extents(width, height, padding)
        box = BoundingBoxXYZ()
        box.Min = XYZ(low[0], low[1], low[2])
        box.Max = XYZ(high[0], high[1], high[2])
        transform = Transform.Identity
        transform.Origin = origin
        transform.BasisX = right
        transform.BasisY = up
        transform.BasisZ = facing
        box.Transform = transform
        return ViewSection.CreateSection(doc, section_type_id, box)

    def _create_plan_view(self, instance, levels, plan_type_id):
        level_id = _level_id_for(instance, levels)
        if level_id is None or plan_type_id is None:
            raise Exception("No plan level for this instance")
        # The first plan on a level pays to shrink the level-sized crop.
        # Later plans are duplicates of that view, so moving the crop is cheap.
        key = (get_element_id_value(level_id), get_element_id_value(plan_type_id))
        seeds = getattr(self, "_plan_seeds", None)
        if seeds is None:
            seeds = {}
            self._plan_seeds = seeds
        seed = seeds.get(key)
        if seed is None or not seed.IsValidObject:
            view = DB.ViewPlan.Create(doc, plan_type_id, level_id)
            seeds[key] = view
            return view
        return doc.GetElement(seed.Duplicate(ViewDuplicateOption.Duplicate))

    def _crop_plan(self, view, instance, padding, rotate):
        facing = _horizontal_facing(instance, back=False)
        up = XYZ(0, 0, 1)
        right = up.CrossProduct(facing)
        if right.GetLength() < 1e-9:
            right = XYZ(1, 0, 0)
        else:
            right = right.Normalize()
        # Sheet up points toward the front elevation, so the swing hangs below the wall.
        sheet_up = facing.Negate()
        center, width = _door_width_and_center(instance, right)
        half_width = width / 2.0 + padding
        half_depth = padding if padding > 0.5 else 0.5
        leaf = _leaf_width(instance, width)
        if rotate:
            # One crop write. The swing is about one leaf long, on the facing side.
            bounds = (-width / 2.0, -leaf, width / 2.0, half_depth)
            min_x, min_y, max_x, max_y = extend_centered_crop(
                half_width, half_depth, bounds, padding,
            )
            _set_oriented_plan_crop(view, center, right, sheet_up, min_x, min_y, max_x, max_y)
            return
        _set_plan_crop(
            view,
            center.X - half_width,
            center.Y - half_width,
            center.X + half_width,
            center.Y + half_width,
        )

    def _set_view_phase(self, view, element):
        try:
            phase_param = element.get_Parameter(BuiltInParameter.PHASE_CREATED)
            if not phase_param or not phase_param.HasValue:
                return
            view_phase = view.get_Parameter(BuiltInParameter.VIEW_PHASE)
            if view_phase and not view_phase.IsReadOnly:
                view_phase.Set(phase_param.AsElementId())
        except Exception as ex:
            if DEBUG_MODE:
                logger.debug("View phase: {}".format(ex))


if __name__ == "__main__":
    instances = FilteredElementCollector(doc).OfClass(FamilyInstance).ToElements()
    if not instances:
        forms.alert("No family instances found in the project.", title="Family Elevations")
    else:
        section_types = [
            vft for vft in FilteredElementCollector(doc).OfClass(ViewFamilyType).ToElements()
            if vft.ViewFamily == ViewFamily.Section
        ]
        if not section_types:
            forms.alert("No section view types found in the project.", title="Family Elevations")
        else:
            categories = _discover_family_instance_category_names()
            if not categories:
                forms.alert(
                    "No model family categories found. Annotation categories are excluded.",
                    title="Family Elevations",
                )
            else:
                FamilyElevationsWindow().ShowDialog()
