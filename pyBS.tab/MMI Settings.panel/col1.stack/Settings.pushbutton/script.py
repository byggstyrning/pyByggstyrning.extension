# -*- coding: utf-8 -*-
"""MMI Settings.

This tool allows users to set the MMI settings for the current project.

"""

__title__ = "Settings"
__author__ = "Byggstyrning AB"
__doc__ = "MMI Settings"
__highlight__ = 'updated'

# Import standard libraries
import sys
import os.path as op

# Import Revit API
import clr
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
# ObservableCollection: namespace lives in System.ObjectModel on .NET Core / some Revit builds
for _oc_ref in ('System.ObjectModel', 'System', 'System.Collections'):
    try:
        clr.AddReference(_oc_ref)
    except Exception:
        pass
from Autodesk.Revit.DB import *

# Import .NET System
import System
from System import Object
# Visibility is in PresentationCore. Referencing System.ObjectModel first leaves
# System.Windows bound to that assembly (Input only), so this reference is required.
clr.AddReference('PresentationCore')
from System.Windows import Visibility
try:
    from System.Collections.ObjectModel import ObservableCollection
except ImportError:
    import System.Collections.ObjectModel as _obs_mod
    ObservableCollection = _obs_mod.ObservableCollection

# Import pyRevit modules
from pyrevit import script
from pyrevit import forms
from pyrevit import revit

# Add the extension directory to the path
script_path = __file__
pushbutton_dir = op.dirname(script_path)
stack_dir = op.dirname(pushbutton_dir)
panel_dir = op.dirname(stack_dir)
tab_dir = op.dirname(panel_dir)
extension_dir = op.dirname(tab_dir)
lib_path = op.join(extension_dir, 'lib')

if lib_path not in sys.path:
    sys.path.insert(0, lib_path)

# Initialize logger
logger = script.get_logger()

# Import from MMI library modules
from mmi.config import CONFIG_KEYS, STANDARD_MMI_VALUES, MONITOR_LIMIT_DEFAULTS
from mmi.colorizer import get_color_for_mmi
try:
    from mmi.core import (
        get_mmi_parameter_name,
        get_changed_date_parameter_name,
        save_mmi_parameter,
        save_changed_date_parameter,
        save_monitor_config,
        load_monitor_config,
        load_monitor_limits,
        get_default_mmi,
        save_default_mmi,
        save_monitor_limits,
    )
except Exception as _core_import_ex:
    forms.alert(
        "MMI Settings failed to load library code.\n\n{0}\n\nReload the pyByggstyrning extension.".format(
            _core_import_ex
        ),
        title="MMI Settings",
    )
    raise
# Import revit utils
from revit.revit_utils import get_available_parameters, get_available_text_parameters

# Import styles for theme support
from styles import load_styles_to_window

from System.Windows.Media import Brushes, SolidColorBrush, Color as WpfMediaColor


class ParameterItem(Object):
    """One row in a searchable parameter combo."""

    def __init__(self, name):
        self.display_name = name
        self.name = name

    def __str__(self):
        return self.display_name

    def ToString(self):
        return self.display_name


class DefaultMmiComboItem(Object):
    """One row in the default MMI ComboBox (optional swatch + label, WPF-bindable)."""

    def __init__(self, mmi_code, label, swatch_brush, tool_tip):
        self.mmi_code = mmi_code or ""
        self.label = label
        self.swatch_brush = swatch_brush
        self.tool_tip = tool_tip or ""

    def ToString(self):
        return self.label

    def __str__(self):
        return self.label


class MMISettingsWindow(forms.WPFWindow):
    """WPF window for MMI Settings configuration."""
    
    def __init__(self):
        """Initialize the MMI Settings window."""
        try:
            # Load XAML file
            xaml_file = op.join(op.dirname(__file__), 'MMISettingsWindow.xaml')
            forms.WPFWindow.__init__(self, xaml_file)
            
            # Load styles AFTER window initialization (window-scoped, does not affect Revit UI)
            load_styles_to_window(self)

            self.writeChangedDateCheckBox.Checked += self.WriteChangedDate_Checked
            self.writeChangedDateCheckBox.Unchecked += self.WriteChangedDate_Unchecked
            
            # Set up parameter combos. The date combo reuses the same search handlers.
            self._parameter_lists = {}
            self._wired_search_combos = set()
            self._search_combo = self.parameterComboBox
            self.parameterComboBox.DisplayMemberPath = "display_name"
            self.dateParameterComboBox.DisplayMemberPath = "display_name"
            
            self._populate_mmi_combos()
            
            # Last valid limits, used when a box contains a bad value
            self._loaded_limits = {}
            
            # Flag to prevent saving during initialization
            self._is_initializing = True
            
            # Load parameters into ComboBox
            self.load_parameters()
            
            # Load current configuration
            self.load_config()
            
            # Mark initialization as complete
            self._is_initializing = False
            
            # Flag to prevent saving during search/filtering
            self._is_searching = False
            
            # Wire up DropDownOpened and DropDownClosed events for search functionality
            for combo in (self.parameterComboBox, self.dateParameterComboBox):
                combo.DropDownOpened += self.on_parameter_dropdown_opened
                combo.DropDownClosed += self.on_parameter_dropdown_closed
            
        except Exception as e:
            logger.error("Error initializing MMI Settings window: {}".format(str(e)))
            import traceback
            forms.alert(
                "Failed to initialize MMI Settings window.\n\n{0}".format(traceback.format_exc()),
                title="MMI Settings",
            )
            raise
    
    def _combo_key(self, combo):
        name = getattr(combo, "Name", None)
        if name:
            return str(name)
        return id(combo)

    def _bind_parameter_combo(self, combo, names):
        """Fill a searchable combo and keep the full list for its search box."""
        items = ObservableCollection[Object]()
        for param_name in names or []:
            items.Add(ParameterItem(param_name))
        combo.ItemsSource = items
        self._parameter_lists[self._combo_key(combo)] = list(items)

    def _select_parameter(self, combo, name):
        if not name or combo.ItemsSource is None:
            return
        for item in combo.ItemsSource:
            if item.display_name == name:
                combo.SelectedItem = item
                return

    def _selected_parameter_name(self, combo):
        item = combo.SelectedItem
        if item is None:
            return ""
        name = getattr(item, "display_name", None)
        if not name:
            return ""
        return str(name).strip()

    def load_parameters(self):
        """Load available parameters into the MMI and changed-date combos."""
        try:
            available_parameters = get_available_parameters()
            if not available_parameters:
                logger.warning("No parameters found in the project")
            self._bind_parameter_combo(self.parameterComboBox, available_parameters)
            self._bind_parameter_combo(
                self.dateParameterComboBox, get_available_text_parameters())
        except Exception as e:
            logger.error("Error loading parameters: {}".format(str(e)))
    
    def _mmi_step_item(self, code):
        """One MMI step: its color and its number, with no description."""
        try:
            number = int(code)
        except Exception:
            number = 0
        rev_col, _name = get_color_for_mmi(number)
        brush = SolidColorBrush(
            WpfMediaColor.FromRgb(rev_col.Red, rev_col.Green, rev_col.Blue)
        )
        text = str(code)
        return DefaultMmiComboItem(text, text, brush, "")

    def _fill_mmi_combo(self, combo, include_none):
        combo.Items.Clear()
        if include_none:
            combo.Items.Add(DefaultMmiComboItem("", "(None)", Brushes.Transparent, ""))
        for value in STANDARD_MMI_VALUES:
            combo.Items.Add(self._mmi_step_item(value))

    def _populate_mmi_combos(self):
        """Every MMI picker lists one standard step, shown as its color and number."""
        try:
            self._fill_mmi_combo(self.defaultMmiComboBox, True)
            for combo in (
                self.pinLimitComboBox,
                self.moveLimitComboBox,
                self.typeChangeLimitComboBox,
                self.instanceParamLimitComboBox,
            ):
                self._fill_mmi_combo(combo, False)
        except Exception as e:
            logger.error("Error populating MMI step combos: {}".format(str(e)))

    def _select_mmi_step(self, combo, value, fallback):
        """Select that step, or the nearest standard step when the stored value is not one."""
        target = "" if value is None else str(value).strip()
        for index in range(combo.Items.Count):
            code = str(getattr(combo.Items[index], "mmi_code", "") or "").strip()
            if code == target:
                combo.SelectedIndex = index
                return int(code) if code else fallback
        try:
            number = int(target)
        except Exception:
            number = fallback
        best_index = None
        best_distance = None
        for index in range(combo.Items.Count):
            code = str(getattr(combo.Items[index], "mmi_code", "") or "").strip()
            if not code:
                continue
            distance = abs(int(code) - number)
            if best_distance is None or distance < best_distance:
                best_index = index
                best_distance = distance
        if best_index is None:
            combo.SelectedIndex = 0
            return fallback
        combo.SelectedIndex = best_index
        return int(combo.Items[best_index].mmi_code)

    def _selected_mmi_step(self, combo, fallback):
        item = combo.SelectedItem
        code = getattr(item, "mmi_code", None) if item is not None else None
        if not code:
            return fallback
        try:
            return int(str(code).strip())
        except Exception:
            return fallback
    
    def load_config(self):
        """Load current MMI configuration and parameter name."""
        try:
            # Load current MMI parameter name
            current_parameter = get_mmi_parameter_name(revit.doc)
            
            # Set selected parameter in ComboBox
            if self.parameterComboBox.ItemsSource:
                self._select_parameter(self.parameterComboBox, current_parameter)

            self._select_parameter(
                self.dateParameterComboBox, get_changed_date_parameter_name(revit.doc))
            
            # Load current monitor configuration (using schema keys, not display names)
            current_config = load_monitor_config(revit.doc, use_display_names=False)
            
            # Map schema keys to checkboxes
            self.validateMmiCheckBox.IsChecked = current_config.get("validate_mmi", False)
            self.pinElementsCheckBox.IsChecked = current_config.get("pin_elements", False)
            self.warnOnMoveCheckBox.IsChecked = current_config.get("warn_on_move", False)
            self.checkAfterSyncCheckBox.IsChecked = current_config.get("check_mmi_after_sync", False)
            self.defaultOnNewInstancesCheckBox.IsChecked = current_config.get(
                "default_on_new_instances", False)
            self.warnOnTypeChangeCheckBox.IsChecked = current_config.get(
                "warn_on_type_change", False)
            self.warnOnInstanceParamsCheckBox.IsChecked = current_config.get(
                "warn_on_instance_params", False)
            date_enabled = bool(current_config.get("write_changed_date", False))
            self.writeChangedDateCheckBox.IsChecked = date_enabled
            self.dateParameterComboBox.Visibility = (
                Visibility.Visible if date_enabled else Visibility.Collapsed
            )

            limit_boxes = (
                ("pin_mmi_limit", self.pinLimitComboBox),
                ("move_mmi_limit", self.moveLimitComboBox),
                ("type_instance_limit", self.typeChangeLimitComboBox),
                ("instance_param_limit", self.instanceParamLimitComboBox),
            )
            stored_limits = load_monitor_limits(revit.doc)
            self._loaded_limits = {}
            for key, combo in limit_boxes:
                value = stored_limits.get(key, MONITOR_LIMIT_DEFAULTS[key])
                self._loaded_limits[key] = self._select_mmi_step(
                    combo, value, MONITOR_LIMIT_DEFAULTS[key])

            self._select_mmi_step(self.defaultMmiComboBox, get_default_mmi(revit.doc), 0)
            
        except Exception as e:
            logger.error("Error loading MMI configuration: {}".format(str(e)))
    
    def ParameterComboBox_SelectionChanged(self, sender, e):
        """Handle parameter selection change."""
        # Do NOT save automatically - only save when Save button is clicked
        # This prevents saving during search/filtering operations
        # The _is_searching flag is set when dropdown opens and cleared when it closes
        # but we don't save on selection change regardless to ensure user must click Save
        pass
    
    def _limits_from_combos(self):
        """The one MMI step selected on each warning row."""
        fields = (
            ("pin_mmi_limit", self.pinLimitComboBox),
            ("move_mmi_limit", self.moveLimitComboBox),
            ("type_instance_limit", self.typeChangeLimitComboBox),
            ("instance_param_limit", self.instanceParamLimitComboBox),
        )
        limits = {}
        for key, combo in fields:
            fallback = self._loaded_limits.get(key, MONITOR_LIMIT_DEFAULTS[key])
            limits[key] = self._selected_mmi_step(combo, fallback)
        return limits

    def SaveButton_Click(self, sender, e):
        """Handle click on Save button."""
        try:
            limits = self._limits_from_combos()

            # Save the selected MMI parameter first
            selected_item = self.parameterComboBox.SelectedItem
            if selected_item is not None:
                parameter_name = selected_item.display_name
                if save_mmi_parameter(revit.doc, parameter_name):
                    logger.debug("MMI parameter set to: {}".format(parameter_name))
                else:
                    error_msg = "Failed to save MMI parameter setting. See log for details."
                    forms.alert(error_msg, title="MMI Parameter Error")
                    return  # Don't continue if parameter save failed

            date_enabled = bool(self.writeChangedDateCheckBox.IsChecked)
            date_name = self._selected_parameter_name(self.dateParameterComboBox)
            mmi_name = self._selected_parameter_name(self.parameterComboBox) or get_mmi_parameter_name(revit.doc)
            if date_enabled and not date_name and not get_changed_date_parameter_name(revit.doc):
                forms.alert(
                    "Choose a text parameter for the changed date, or turn Set changed date off.",
                    title="MMI Settings",
                )
                return
            if date_enabled and date_name and date_name == mmi_name:
                forms.alert(
                    "Choose a text parameter other than the MMI parameter.",
                    title="MMI Settings",
                )
                return
            
            # Build config dictionary using schema keys
            config = {
                "validate_mmi": self.validateMmiCheckBox.IsChecked or False,
                "pin_elements": self.pinElementsCheckBox.IsChecked or False,
                "warn_on_move": self.warnOnMoveCheckBox.IsChecked or False,
                "check_mmi_after_sync": self.checkAfterSyncCheckBox.IsChecked or False,
                "default_on_new_instances": self.defaultOnNewInstancesCheckBox.IsChecked or False,
                "warn_on_type_change": self.warnOnTypeChangeCheckBox.IsChecked or False,
                "warn_on_instance_params": self.warnOnInstanceParamsCheckBox.IsChecked or False,
                "write_changed_date": date_enabled,
            }
            
            # Save the configuration
            if not save_monitor_config(revit.doc, config):
                error_msg = "Failed to save MMI Monitor configuration. See log for details."
                forms.warning(error_msg, title="MMI Monitor Config Error")
                return
            
            sel = self.defaultMmiComboBox.SelectedItem
            code = getattr(sel, "mmi_code", None) if sel is not None else None
            if not code:
                default_to_save = ""
            else:
                default_to_save = str(code).strip()
            
            if not save_monitor_limits(revit.doc, limits):
                forms.warning(
                    "Failed to save monitor limits. See log for details.",
                    title="MMI Settings",
                )
                return
            self._loaded_limits = dict(limits)
            
            if not save_default_mmi(revit.doc, default_to_save):
                forms.warning(
                    "Failed to save Default on new instances. See log for details.",
                    title="MMI Settings",
                )
                return

            if date_name and not save_changed_date_parameter(revit.doc, date_name):
                forms.warning(
                    "Failed to save the changed date parameter. See log for details.",
                    title="MMI Settings",
                )
                return

            logger.info(
                "MMI Settings saved: write_changed_date={0} changed_date_parameter={1}".format(
                    date_enabled,
                    date_name or get_changed_date_parameter_name(revit.doc) or "",
                )
            )
            
            forms.show_balloon(
                header="MMI Settings Saved",
                text="MMI monitor configuration has been saved.",
                tooltip="MMI monitor configuration has been saved.",
                is_new=True,
            )
            self.Close()
                
        except Exception as e:
            logger.error("Error saving MMI configuration: {}".format(str(e)))
            forms.alert("Error saving configuration. See log for details.", title="Error")
    
    def CancelButton_Click(self, sender, e):
        """Handle click on Cancel button."""
        self.Close()

    def WriteChangedDate_Checked(self, sender, e):
        """Show the text-parameter selector and open it when the user turns the switch on."""
        self.dateParameterComboBox.Visibility = Visibility.Visible
        if getattr(self, "_is_initializing", False):
            return
        from System.Windows.Threading import DispatcherPriority
        self.dateParameterComboBox.Dispatcher.BeginInvoke(
            DispatcherPriority.Loaded,
            System.Action(self._open_date_parameter_selector),
        )

    def _open_date_parameter_selector(self):
        try:
            self.dateParameterComboBox.IsDropDownOpen = True
        except Exception as ex:
            logger.debug("Could not open changed date parameter selector: {}".format(ex))

    def WriteChangedDate_Unchecked(self, sender, e):
        """Hide the text-parameter selector while the switch is off."""
        try:
            self.dateParameterComboBox.IsDropDownOpen = False
        except Exception:
            pass
        self.dateParameterComboBox.Visibility = Visibility.Collapsed
    
    def on_parameter_dropdown_opened(self, sender, args):
        """Handle parameter dropdown opened event - initialize search filter."""
        try:
            # Set flag to indicate we're searching (prevents auto-save)
            self._is_searching = True
            self._search_combo = sender
            
            # Store current selection before filtering
            if sender.SelectedItem:
                self._selected_item_before_search = sender.SelectedItem
                try:
                    self._selected_param_name_before_search = sender.SelectedItem.display_name
                except:
                    self._selected_param_name_before_search = None
            
            # Use Dispatcher to wait for popup to be fully rendered before finding SearchTextBox
            from System.Windows.Threading import DispatcherPriority
            sender.Dispatcher.BeginInvoke(
                DispatcherPriority.Loaded,
                System.Action(self._initialize_search_textbox)
            )
        except Exception as ex:
            logger.error("Error initializing search filter: {}".format(str(ex)))
    
    def on_parameter_dropdown_closed(self, sender, args):
        """Handle parameter dropdown closed event - reset search flag."""
        try:
            # Reset search flag when dropdown closes
            self._is_searching = False
        except Exception as ex:
            logger.debug("Error handling dropdown closed: {}".format(str(ex)))
    
    def _initialize_search_textbox(self):
        """Initialize the search textbox after popup is loaded."""
        try:
            # Check if template exists
            if not self._search_combo.Template:
                logger.warning("ComboBox has no template")
                return
            
            # Try to find Popup first
            popup = self._search_combo.Template.FindName("Popup", self._search_combo)
            
            # Try to find SearchTextBox directly
            search_textbox = self._search_combo.Template.FindName("SearchTextBox", self._search_combo)
            
            # If not found directly, try traversing visual tree from Popup
            if not search_textbox and popup:
                try:
                    # Try to find SearchTextBox in Popup's visual tree
                    from System.Windows.Media import VisualTreeHelper
                    if popup.Child:
                        # Try to find by name in visual tree
                        def find_child_by_name(parent, name):
                            if parent is None:
                                return None
                            if hasattr(parent, 'Name') and parent.Name == name:
                                return parent
                            for i in range(VisualTreeHelper.GetChildrenCount(parent)):
                                child = VisualTreeHelper.GetChild(parent, i)
                                result = find_child_by_name(child, name)
                                if result:
                                    return result
                            return None
                        
                        search_textbox = find_child_by_name(popup.Child, "SearchTextBox")
                except Exception as ex:
                    logger.debug("Error traversing visual tree: {}".format(str(ex)))
            
            if search_textbox:
                logger.debug("Found SearchTextBox successfully")
                # Store reference to search textbox for focus management
                self._search_textbox = search_textbox
                # Clear search text
                search_textbox.Text = ""
                # Wire each combo's search box once. Key by name so a new
                # wrapper for the same combo does not subscribe twice.
                combo_key = self._combo_key(self._search_combo)
                if combo_key not in self._wired_search_combos:
                    search_textbox.TextChanged += self.on_search_text_changed
                    search_textbox.KeyDown += self.on_search_textbox_keydown
                    search_textbox.PreviewKeyDown += self.on_search_textbox_preview_keydown
                    self._wired_search_combos.add(combo_key)
                    logger.debug("Wired up SearchTextBox events")
                # Focus the search textbox
                search_textbox.Focus()
                logger.debug("Focused SearchTextBox")
            else:
                logger.warning("SearchTextBox not found in ComboBox template")
                if not popup:
                    logger.warning("Popup not found in ComboBox template")
        except Exception as ex:
            logger.error("Error finding search textbox: {}".format(str(ex)))
            import traceback
            logger.debug("Traceback: {}".format(traceback.format_exc()))
    
    def on_search_text_changed(self, sender, args):
        """Handle search text changed event - filter parameters."""
        try:
            search_text = sender.Text.lower().strip()
            
            combo = self._search_combo
            # Clear current items - handle ItemsSource
            if combo.ItemsSource is not None:
                combo.ItemsSource = None
            combo.Items.Clear()
            
            all_parameters = self._parameter_lists.get(self._combo_key(combo), [])
            if not all_parameters:
                return
            
            # Use ItemsSource for SearchableComboBox
            filtered_collection = ObservableCollection[Object]()
            
            if not search_text:
                # Show all parameters if search is empty
                for param_item in all_parameters:
                    filtered_collection.Add(param_item)
            else:
                # Filter parameters based on search text
                for param_item in all_parameters:
                    param_name = param_item.display_name.lower()
                    if search_text in param_name:
                        filtered_collection.Add(param_item)
            
            combo.ItemsSource = filtered_collection
            
            # Try to restore selection if it matches the filter
            if hasattr(self, '_selected_item_before_search') and self._selected_item_before_search:
                try:
                    # Use ItemsSource since we just set it
                    for item in filtered_collection:
                        if item == self._selected_item_before_search:
                            combo.SelectedItem = item
                            break
                except Exception as ex:
                    logger.debug("Error restoring selection in filter: {}".format(str(ex)))
            
            # Maintain focus on search textbox after filtering
            if hasattr(self, '_search_textbox') and self._search_textbox:
                from System.Windows.Threading import DispatcherPriority
                combo.Dispatcher.BeginInvoke(
                    DispatcherPriority.Input,
                    System.Action(lambda: self._search_textbox.Focus())
                )
        except Exception as ex:
            logger.error("Error filtering parameters: {}".format(str(ex)))
            import traceback
            logger.debug("Traceback: {}".format(traceback.format_exc()))
    
    def on_search_textbox_preview_keydown(self, sender, args):
        """Handle PreviewKeyDown events - intercept arrow keys before they're handled."""
        try:
            from System.Windows.Input import Key
            
            # Handle Down arrow key - move focus to first item in results
            if args.Key == Key.Down:
                args.Handled = True
                # Use Dispatcher to set focus after current event completes
                from System.Windows.Threading import DispatcherPriority
                self._search_combo.Dispatcher.BeginInvoke(
                    DispatcherPriority.Input,
                    System.Action(lambda: self._focus_first_item())
                )
                return
            
            # Handle Up arrow key
            elif args.Key == Key.Up:
                if self._search_combo.Items.Count > 0:
                    args.Handled = True
                    from System.Windows.Threading import DispatcherPriority
                    self._search_combo.Dispatcher.BeginInvoke(
                        DispatcherPriority.Input,
                        System.Action(lambda: self._focus_last_item())
                    )
                return
            
            # Handle Enter key
            elif args.Key == Key.Enter:
                if self._search_combo.SelectedIndex >= 0:
                    args.Handled = True
                    self._search_combo.IsDropDownOpen = False
                return
            
            # Handle Escape key
            elif args.Key == Key.Escape:
                args.Handled = True
                self._search_combo.IsDropDownOpen = False
                return
                
        except Exception as ex:
            logger.error("Error handling search textbox preview keydown: {}".format(str(ex)))
    
    def _focus_first_item(self):
        """Focus the first ComboBoxItem."""
        try:
            first_item = self._find_first_combobox_item()
            if first_item:
                first_item.Focus()
                if self._search_combo.Items.Count > 0:
                    self._search_combo.SelectedIndex = 0
        except Exception as ex:
            logger.debug("Error focusing first item: {}".format(str(ex)))
    
    def _focus_last_item(self):
        """Focus the last ComboBoxItem."""
        try:
            last_item = self._find_last_combobox_item()
            if last_item:
                last_item.Focus()
                self._search_combo.SelectedIndex = self._search_combo.Items.Count - 1
        except Exception as ex:
            logger.debug("Error focusing last item: {}".format(str(ex)))
    
    def on_search_textbox_keydown(self, sender, args):
        """Handle keyboard events in search textbox - enable arrow key navigation."""
        # Note: PreviewKeyDown handles arrow keys, this handler is kept for compatibility
        # but arrow keys are intercepted in PreviewKeyDown before reaching here
        pass
    
    def _find_first_combobox_item(self):
        """Find the first ComboBoxItem in the dropdown."""
        try:
            from System.Windows.Controls import ComboBoxItem
            from System.Windows.Media import VisualTreeHelper
            
            if not self._search_combo.Template:
                return None
            
            popup = self._search_combo.Template.FindName("Popup", self._search_combo)
            if not popup or not popup.Child:
                return None
            
            # Traverse visual tree to find first ComboBoxItem
            def find_first_combobox_item(parent):
                if parent is None:
                    return None
                if isinstance(parent, ComboBoxItem):
                    return parent
                child_count = VisualTreeHelper.GetChildrenCount(parent)
                for i in range(child_count):
                    child = VisualTreeHelper.GetChild(parent, i)
                    result = find_first_combobox_item(child)
                    if result:
                        return result
                return None
            
            return find_first_combobox_item(popup.Child)
        except Exception as ex:
            logger.debug("Error finding first ComboBoxItem: {}".format(str(ex)))
            return None
    
    def _find_last_combobox_item(self):
        """Find the last ComboBoxItem in the dropdown."""
        try:
            from System.Windows.Controls import ComboBoxItem
            from System.Windows.Media import VisualTreeHelper
            
            if not self._search_combo.Template:
                return None
            
            popup = self._search_combo.Template.FindName("Popup", self._search_combo)
            if not popup or not popup.Child:
                return None
            
            # Traverse visual tree to find all ComboBoxItems and return the last one
            def find_all_combobox_items(parent, items_list):
                if parent is None:
                    return
                if isinstance(parent, ComboBoxItem):
                    items_list.append(parent)
                child_count = VisualTreeHelper.GetChildrenCount(parent)
                for i in range(child_count):
                    child = VisualTreeHelper.GetChild(parent, i)
                    find_all_combobox_items(child, items_list)
            
            items_list = []
            find_all_combobox_items(popup.Child, items_list)
            return items_list[-1] if items_list else None
        except Exception as ex:
            logger.debug("Error finding last ComboBoxItem: {}".format(str(ex)))
            return None


if __name__ == '__main__':
    try:
        logger.info("MMI Settings: opening window")
        window = MMISettingsWindow()
        window.ShowDialog()
    except Exception as e:
        logger.error("Error showing MMI Settings window: {}".format(str(e)))
        import traceback
        forms.alert(
            "Failed to open MMI Settings window.\n\n{0}".format(traceback.format_exc()),
            title="MMI Settings",
        )
