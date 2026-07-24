import pandas as pd
import openpyxl
from flask import Flask, render_template, request, send_file, redirect, url_for
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Font, Border, Side, PatternFill, Color, Font
import os
import sys
import math
from datetime import date as dt
import json

# --- Flask App Configuration ---
app = Flask(__name__)

# Define paths relative to the application's root directory
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE_FILE_PATH = os.path.join(BASE_DIR, 'DATABASE.xlsx')
BASE_IMAGE_PATH = os.path.join(BASE_DIR, 'images')

# Global variable to store the parts database
parts_df = None

# New dictionary to map hardcoded items to specific categories
CATEGORY_MAPPING = {
    'END CAP - SINGLE (SMALL)': 'Panel Accessories',
    'END CAP - DOUBLE (BIG)': 'Panel Accessories',
    'ALUMINIUM PROFILE': 'Panel Accessories',
    'HANDLE-RESIDENTIAL': 'Panel Accessories',
    'HANDLE-INDUSTRIAL SMALL': 'Panel Accessories',
    'HANDLE-INDUSTRIAL BIG': 'Panel Accessories',
    'TOP SEAL': 'Panel Accessories',
    'RUBBER BOTTOM PROFILE': 'Panel Accessories',
    'WINDOW-RECTANGLE': 'Panel Accessories',
    'WINDOW-ROUND': 'Panel Accessories',
    'STRENGTHENING PROFILE': 'Panel Accessories',
    'SELF TAPPING SCREW': 'Hardware',
    'ALUMINIUM REVIT 4MM': 'Hardware',
    "9' DRUM": 'Track and Accessories',
    "12' DRUM": 'Track and Accessories',
    "18' DRUM": 'Track and Accessories',
    "32' DRUM": 'Track and Accessories',
    "11' VL DRUM": 'Track and Accessories',
    "18' VL DRUM": 'Track and Accessories',
    "28' VL DRUM": 'Track and Accessories',
    "5-54 DRUM": 'Track and Accessories',
    "120' DRUM": 'Track and Accessories',
    "164' DRUM": 'Track and Accessories',
    'HORIZONTAL TRACK R12': 'Track and Accessories',
    'CONNECTION PLATE 200MM': 'Track and Accessories',
    'DOUBLE TRACK': 'Track and Accessories',
    'PLATE FOR DOUBLE TRACK': 'Track and Accessories',
    'HORIZONTAL TRACK R15': 'Track and Accessories',
    'INSTALLATION BRACKET': 'Track and Accessories',
    'ADJUSTABLE CONNECTION PLATE': 'Track and Accessories',
    'VERTICAL TRACK': 'Track and Accessories',
    'TRACK SUPPORT': 'Track and Accessories',
    'SEAL FOR TRACK SUPPORT': 'Track and Accessories',
    'CENTER SUPPORT BRACKET (86MM)': 'Shaft & Accessories',
    'CENTER SUPPORT BRACKET 111MM': 'Shaft & Accessories',
    'CENTER SUPPORT BRACKET 127MM': 'Shaft & Accessories',
    'CENTER SUPPORT BRACKET 152MM': 'Shaft & Accessories',
    'C CHANNEL': 'Shaft & Accessories',
    'CENTER HINGE': 'Hardware',
    'SIDE HINGE SMALL': 'Hardware',
    'SIDE HINGE BIG': 'Hardware',
    'NYLON ROLLER-SMALL': 'Hardware',
    'NYLON ROLLER-BIG': 'Hardware',
    'UNADJUSTABLE TOP ROLLER': 'Hardware',
    'ADJUSTABLE TOP ROLLER': 'Hardware',
    'BOTTOM BRACKET': 'Hardware',
    'IRON COUPLER': 'Shaft & Accessories',
    'SHAFT KEY - SMALL': 'Shaft & Accessories',
    'SHAFT KEY - BIG': 'Shaft & Accessories',
    'END SUPPORT BEARING BRACKET 86MM': 'Shaft & Accessories',
    'END SUPPORT BEARING BRACKET 111MM': 'Shaft & Accessories',
    'END SUPPORT BEARING BRACKET 127MM': 'Shaft & Accessories',
    'END SUPPORT BEARING BRACKET 152MM': 'Shaft & Accessories',
    'AZ-SPRING': 'Shaft & Accessories',
    'INDUSTRIAL SPRING BREAK DEVICE': 'Optional Accessories',
    'INDUSTRIAL SPRING BREAK DEVICE': 'Optional Accessories',
    'ADJUSTABLE MOUNTING BRACKET': 'Optional Accessories',
    'SPRING BUMPER - BIG': 'Optional Accessories',
    'FERRULE': 'Accessories',
    'CABLE WIRE 3MM': 'Cable Wire',
    'CABLE WIRE 4MM': 'Cable Wire',
    'CABLE WIRE 5MM': 'Cable Wire',
    'SOLID SHAFT': 'SHAFT & ACCESSORIES',
    'TUBULAR SHAFT': 'SHAFT & ACCESSORIES',
    'CABLE WIRE 6MM': 'Cable Wire',
    'CABLE FOLDER - 3MM - SINGLE': 'Hardware',
    'CABLE FOLDER - 3MM - DOUBLE': 'Hardware',
    'CABLE FOLDER - 4MM - SINGLE': 'Hardware',
    'CABLE FOLDER - 4MM - DOUBLE': 'Hardware',
    'CABLE FOLDER - 5MM - SINGLE': 'Hardware',
    'CABLE FOLDER - 5MM - DOUBLE': 'Hardware',
    'CABLE FOLDER - 6MM - SINGLE': 'Hardware',
    'CABLE FOLDER - 6MM - DOUBLE': 'Hardware',
    'Autozon sticker': 'Branding',
    'Autozon sticker Roll': 'Branding',
    'PUSH BUTTON': 'Optional Accessories',
    'PHOTOCELL': 'Optional Accessories',
    'HEXAGONALHEAD SCREW 10MM': 'Hardware',
    'HEXAGONAL HEAD SCREW 8MM': 'Hardware',
    'WASHER': 'Hardware',
    'SUPPORT FRAME': 'Optional Accessories',
    'AIRBAG SENSOR': 'Optional Accessories',
    'SAFETY EDGE SENSOR': 'Optional Accessories',
    'MANUAL RELEASE': 'Optional Accessories',
    'SLOTTED L ANGLE': 'Track and Accessories',
    'CARRIAGE BOLT 6MM': 'Hardware',
    'CARRIAGE BOLT 8MM': 'Hardware',
    'JAMB BRACKET (L PIECE)': 'Track and Accessories',
    'LAG SCREW': 'Hardware',
    'FASCIA': 'Optional Accessories',
    'FASCIA FITTING SCREW': 'Panel Accessories',
    'POLYCARBONATE SHEET': 'POLYCARBONATE SHEET',
    'TOP PROFILE': 'PROFILE ',
    ' AL BOTTOM PROFILE': 'PROFILE ',
    'END PROFILE': 'PROFILE ',
    'CENTRE PROFILE': 'PROFILE ',
}

# Load the database once when the app starts
def load_database():
    global parts_df
    try:
        parts_df = pd.read_excel(DATABASE_FILE_PATH, sheet_name='parts_db')
        return True, "Database loaded successfully."
    except FileNotFoundError:
        return False, "Database file not found."
    except Exception as e:
        return False, f"Error loading database: {e}"

# Call the function to load the database
db_loaded, db_message = load_database()
if not db_loaded:
    print(db_message)
    sys.exit(db_message)

# ============================================================
# === BOM CALCULATION FUNCTIONS ===
# ============================================================
# The following functions are copied directly from the original script.

def calculate_panel_cuts(clear_height_mm):
    """
    Calculates the number of panels and their cutting remarks based on clear height.
    """
    num_panels = 0
    panel_remarks = ""
    
    # Calculate initial number of full panels and remainder height
    num_full_panels = int(clear_height_mm / 500)
    remainder_height = clear_height_mm % 500

    if remainder_height == 0:
        num_panels = num_full_panels
        panel_remarks = f"Number of Panels: {num_panels}"
        
    elif remainder_height >= 250:
        num_panels = num_full_panels + 1
        top_panel_cut = remainder_height
        if num_full_panels > 0:
            panel_remarks = f"Number of Full Panels: {num_full_panels} | Top Panel Cut for: {top_panel_cut}mm"
        else:
            panel_remarks = f"Number of Panels: 1 | Top Panel Cut for: {top_panel_cut}mm"

    else:  # remainder_height < 250
        num_panels = num_full_panels + 1
        top_panel_cut = 250
        bottom_panel_cut = 500 + remainder_height - 250
        if num_full_panels > 0:
            panel_remarks = f"Number of Full Panels: {num_full_panels - 1} | Top Panel Cut for: {top_panel_cut}mm | Bottom Panel Cut for: {bottom_panel_cut}mm"
        else:
            panel_remarks = f"Number of Panels: 1 | Top Panel Cut for: {top_panel_cut}mm | Bottom Panel Cut for: {bottom_panel_cut}mm"

    return num_panels, panel_remarks


def get_panel_and_accessory_bom(clear_width_mm, clear_height_mm, panel_description, rect_window_qty, round_window_qty, selected_handle_desc):
    """
    Calculates the Bill of Materials for panels and related accessories.
    
    MODIFIED: Skips END CAP and ALUMINIUM PROFILE if 'Full view panel' is selected.
    """
    bom_items = {}
    
    # Check if the panel is the full view type
    is_full_view = (panel_description == 'Full view panel')
    
    # --- Panel Calculation ---
    cutting_width_mm = clear_width_mm + 43
    num_panels, panel_remarks = calculate_panel_cuts(clear_height_mm)

    bom_items[panel_description] = {'qty': num_panels, 'remarks': f'Cutting Width: {cutting_width_mm}mm | {panel_remarks}'}

    # --- End Cap Calculation ---
    if not is_full_view:
        end_cap_qty = num_panels
        end_cap_remarks = f'{num_panels} nos'
        if clear_width_mm < 5000:
            end_cap_desc = 'END CAP - SINGLE (SMALL)'
        else:
            end_cap_desc = 'END CAP - DOUBLE (BIG)'
        bom_items[end_cap_desc] = {'qty': end_cap_qty, 'remarks': end_cap_remarks}
    
    # --- Aluminium Profile Calculation ---
    # This is often used as the structural top/bottom profile for standard panels.
    # We skip it for full view, as the manual profiles handle this.
    if not is_full_view:
        aluminium_profile_length = clear_width_mm + 47
        bom_items['ALUMINIUM PROFILE'] = {'qty': 2, 'remarks': f'1 for Top, 1 for Bottom | Length: {aluminium_profile_length}mm'}
    
    # --- Seals & Rubber Profile ---
    top_seal_length = clear_width_mm + 47
    bom_items['TOP SEAL'] = {'qty': 1, 'remarks': f'Length: {top_seal_length}mm'}
    
    bottom_profile_length = clear_width_mm + 47
    bom_items['RUBBER BOTTOM PROFILE'] = {'qty': 1, 'remarks': f'Length: {bottom_profile_length}mm'}

    # --- Tracks ---
    bom_items['2" Track'] = {'qty': clear_width_mm + 500, 'remarks': 'Cut to length'}

    # --- Windows ---
    if rect_window_qty > 0:
        bom_items['WINDOW-RECTANGLE'] = {'qty': rect_window_qty, 'remarks': 'Windows for panel'}
    if round_window_qty > 0:
        bom_items['WINDOW-ROUND'] = {'qty': round_window_qty, 'remarks': 'Windows for panel'}

    # --- Strengthening Profile ---
    if clear_width_mm > 5000:
        profile_qty = math.ceil(num_panels / 2)
        bom_items['STRENGTHENING PROFILE'] = {'qty': profile_qty, 'remarks': f'Length: {cutting_width_mm}mm | Qty calculated as ceil(No. Panels / 2)'}
    
    # --- Rivet Calculation ---
    rivet_qty = 0
    rivet_remarks = ""
    
    if not is_full_view:
        # Rivet calculations based on traditional panel accessories
        end_cap_pairs = num_panels
        rivet_qty += end_cap_pairs * 4
        rivet_remarks += f"End Caps: {end_cap_pairs} pairs x 4 nos | "
        
        aluminium_profile_length_in_feet = math.ceil(aluminium_profile_length / 304.8) if 'aluminium_profile_length' in locals() else 0
        rivet_qty += aluminium_profile_length_in_feet * 2
        rivet_remarks += f"Aluminium Profile: {aluminium_profile_length_in_feet} feet x 2 nos | "
        
        if clear_width_mm > 5000:
            strengthening_profile_length_in_feet = math.ceil(cutting_width_mm / 304.8)
            rivet_qty += strengthening_profile_length_in_feet * 2
            rivet_remarks += f"Strengthening Profile: {strengthening_profile_length_in_feet} feet x 2 nos"

        if rivet_qty > 0:
            bom_items['ALUMINIUM REVIT 4MM'] = {'qty': rivet_qty, 'remarks': rivet_remarks}
    
    # Add selected handle with Qty = 1
    if selected_handle_desc and selected_handle_desc != "No handle":
        bom_items[selected_handle_desc] = {'qty': 1, 'remarks': 'Handle selected by user'}

    return bom_items, num_panels # Return num_panels here


def get_horizontal_track_bom(lift_type, clear_height_mm, add_spring_bumper, headroom):
    """
    Calculates the BOM for horizontal tracks and double track based on lift type.
    """
    bom_items = {}
    track_length = 0

    if "LOW LIFT" in lift_type.upper():
        track_desc = 'HORIZONTAL TRACK R12'
        if add_spring_bumper:
            track_length = clear_height_mm + 500
        else:
            track_length = clear_height_mm + 300
        bom_items[track_desc] = {'qty': 1, 'remarks': f"Length: {track_length}mm | 1 Pair"}
        
        # Add Double Track for Low Lift onlyvertical_track
        double_track_length = track_length + 40
        bom_items['DOUBLE TRACK'] = {'qty': 1, 'remarks': f"Length: {double_track_length}mm | 1 Pair"}
        
        # Add Plate for Double Track for Low Lift only
        plate_for_double_track_qty = math.ceil((track_length // 1000) * 2)
        bom_items['PLATE FOR DOUBLE TRACK'] = {'qty': plate_for_double_track_qty, 'remarks': f"Qty calculated as (Horizontal Track Length / 1000) * 2 | Length: {track_length}mm"}

    elif "HIGH LIFT" in lift_type.upper():
        track_desc = 'HORIZONTAL TRACK R15'
        track_length = clear_height_mm - headroom + 500 
        bom_items[track_desc] = {'qty': 1, 'remarks': f"Length: {track_length}mm | 1 Pair"}

    elif "VERTICAL LIFT" in lift_type.upper():
        # Vertical Lift does not have horizontal tracks
        bom_items['HORIZONTAL TRACK R15'] = {'qty': 0, 'remarks': 'Not applicable for vertical lift.'}
    
    # Add INSTALLATION BRACKET calculation regardless of lift type if a horizontal track length was calculated
    if track_length > 0:
        # Use integer division as requested
        installation_bracket_qty = (track_length // 1500) * 2
        bom_items['INSTALLATION BRACKET'] = {'qty': installation_bracket_qty, 'remarks': f"Qty calculated as (Horizontal Track Length / 1500) * 2"}
    
    return bom_items

def get_vertical_track_bom(lift_type, clear_height_mm, headroom):
    """
    Calculates the BOM for vertical tracks based on lift type.
    """
    bom_items = {}
    vertical_track_length = 0

    if "LOW LIFT" in lift_type.upper():
        vertical_track_length = clear_height_mm - 295
        bom_items['VERTICAL TRACK'] = {'qty': 1, 'remarks': f"Length: {vertical_track_length}mm | 1 Pair"}

    elif "HIGH LIFT" in lift_type.upper():
        vertical_track_length = clear_height_mm + (headroom - 400)
        bom_items['VERTICAL TRACK'] = {'qty': 1, 'remarks': f"Length: {vertical_track_length}mm | 1 Pair"}
    
    elif "VERTICAL LIFT" in lift_type.upper():
        vertical_track_length = (clear_height_mm * 2) + 400
        bom_items['VERTICAL TRACK'] = {'qty': 1, 'remarks': f"Length: {vertical_track_length}mm | 1 Pair"}
    
    return bom_items, vertical_track_length # Return vertical_track_length

def get_connection_plate_200mm_bom(lift_type, vertical_track_length):
    """
    Calculates the BOM for CONNECTION PLATE 200MM based on lift type.
    """
    bom_items = {}
    qty = 0
    remarks = ""

    if "HIGH LIFT" in lift_type.upper():
        if vertical_track_length > 4000:
            qty = 6
            remarks = 'High Lift > 6100mm Vertical Track'
        else:
            qty = 1
            remarks = 'High Lift < 6100mm Vertical Track'
    elif "VERTICAL LIFT" in lift_type.upper():
        qty = 14
        remarks = 'Vertical Lift'

    if qty > 0:
        bom_items['CONNECTION PLATE 200MM'] = {'qty': qty, 'remarks': remarks}

    return bom_items

def get_track_support_bom(lift_type, clear_height_mm, headroom, vertical_track_length):
    """
    Calculates the BOM for track support based on lift type.
    """
    bom_items = {}
    track_support_length = 0

    if "LOW LIFT" in lift_type.upper():
        track_support_length = clear_height_mm + 115
        bom_items['TRACK SUPPORT'] = {'qty': 1, 'remarks': f"Length: {track_support_length}mm | 1 Pair"}
    elif "HIGH LIFT" in lift_type.upper():
        track_support_length = vertical_track_length + 434
        bom_items['TRACK SUPPORT'] = {'qty': 1, 'remarks': f"Length: {track_support_length}mm | 1 Pair"}
    elif "VERTICAL LIFT" in lift_type.upper():
        track_support_length = vertical_track_length
        bom_items['TRACK SUPPORT'] = {'qty': 1, 'remarks': f"Length: {track_support_length}mm | 1 Pair"}
    
    return bom_items, track_support_length # Return track_support_length

def get_seal_for_track_support_bom(track_support_length):
    """
    Calculates the BOM for seal for track support.
    """
    bom_items = {}
    if track_support_length > 0:
        bom_items['SEAL FOR TRACK SUPPORT'] = {'qty': 1, 'remarks': f"Length: {track_support_length}mm | 1 Nos"}
    return bom_items

def get_center_hinge_bom(num_panels, clear_width_mm):
    """
    Calculates the BOM for CENTER HINGE.
    """
    bom_items = {}
    if num_panels > 0 and clear_width_mm > 0:
        qty = max(0, (num_panels - 1) * max(0, (clear_width_mm // 1000) - 1))
        if qty > 0:
            bom_items['CENTER HINGE'] = {'qty': qty, 'remarks': f"Qty calculated as (No. Panels - 1) * ((Clear Width / 1000)-1)"}
    return bom_items

def get_side_hinge_bom(num_panels, clear_width_mm):
    """
    Calculates the BOM for side hinges (small or big).
    """
    bom_items = {}
    side_hinge_qty = 0
    if num_panels > 0:
        side_hinge_qty = (num_panels - 1) * 2
        if side_hinge_qty > 0:
            if clear_width_mm < 5000:
                bom_items['SIDE HINGE SMALL'] = {'qty': side_hinge_qty, 'remarks': f"Qty calculated as (No. of Panels - 1) * 2"}
            else:
                bom_items['SIDE HINGE BIG'] = {'qty': side_hinge_qty, 'remarks': f"Qty calculated as (No. of Panels - 1) * 2"}
    return bom_items, side_hinge_qty # Return side_hinge_qty


def get_nylon_roller_bom(clear_width_mm, side_hinge_qty):
    """
    Calculates the BOM for nylon rollers (big or small).
    """
    bom_items = {}
    nylon_roller_qty = 0
    if side_hinge_qty > 0:
        nylon_roller_qty = side_hinge_qty + 4
        if nylon_roller_qty > 0:
            if clear_width_mm < 5000:
                bom_items['NYLON ROLLER-SMALL'] = {'qty': nylon_roller_qty, 'remarks': f"Qty calculated as (Side Hinge Qty + 4)"}
            else:
                bom_items['NYLON ROLLER-BIG'] = {'qty': nylon_roller_qty, 'remarks': f"Qty calculated as (Side Hinge Qty + 4)"}
    return bom_items


def get_top_roller_bom(lift_type):
    """
    Calculates the BOM for top rollers (adjustable or unadjustable).
    """
    bom_items = {}
    qty = 2 # Fixed quantity for top rollers

    if "LOW LIFT" in lift_type.upper():
        bom_items['UNADJUSTABLE TOP ROLLER'] = {'qty': qty, 'remarks': '2 Nos for Low Lift'}
    elif "HIGH LIFT" in lift_type.upper() or "VERTICAL LIFT" in lift_type.upper():
        bom_items['ADJUSTABLE TOP ROLLER'] = {'qty': qty, 'remarks': '2 Nos for High/Vertical Lift'}
    
    return bom_items

def get_bottom_bracket_bom(add_cable_break):
    """
    Calculates the BOM for bottom bracket based on the 'Add Cable Brake' checkbox.
    """
    bom_items = {}
    if not add_cable_break:
        bom_items['BOTTOM BRACKET'] = {'qty': 1, 'remarks': '1 Pair'}
    else:
        # If cable break is added, no bottom bracket is used, but we need to pass a quantity for screw calculation
        bom_items['BOTTOM BRACKET'] = {'qty': 0, 'remarks': 'Not applicable with cable break'}
    return bom_items


def get_operator_bom(selected_operator_desc):
    """
    Adds a selected operator to the BOM.
    """
    bom_items = {}
    if selected_operator_desc and "No Operator" not in selected_operator_desc:
        bom_items[selected_operator_desc] = {'qty': 1, 'remarks': '1 Nos'}
    return bom_items

def get_brackets_bom(selected_bracket_size, add_spring_break, spring_qty, clear_width_mm):
    """
    Calculates the BOM for center and end support brackets.
    """
    bom_items = {}
    if selected_bracket_size:
        center_bracket_qty = 0
        
    # New logic: calculate center bracket qty based on spring brake option
    if selected_bracket_size:
        center_bracket_qty = 0
    if add_spring_break:
        center_bracket_qty = 1
    else:
        center_bracket_qty = 1 + spring_qty

    if center_bracket_qty > 0:
        center_bracket_desc = f'CENTER SUPPORT BRACKET ({selected_bracket_size.upper()})'
        bom_items[center_bracket_desc] = {
            'qty': center_bracket_qty,
            'remarks': f"Qty calculated as {center_bracket_qty} based on spring brake option."
        }
    
    # End support bracket logic remains the same
    end_bracket_desc = f'END SUPPORT BEARING BRACKET {selected_bracket_size.upper()}'
    bom_items[end_bracket_desc] = {'qty': 1, 'remarks': '1 Pair'}

    return bom_items

def get_shaft_key_bom(selected_shaft_desc, spring_qty, drum_qty, spring_break_qty, iron_coupler_qty):
    """
    Calculates the quantity and type of shaft keys.
    """
    bom_items = {}
    
    if not selected_shaft_desc:
        return bom_items

    total_keys = spring_qty
    total_keys += drum_qty * 2
    total_keys += spring_break_qty
    total_keys += iron_coupler_qty

    if total_keys > 0:
        if selected_shaft_desc == 'SOLID SHAFT':
            key_desc = 'SHAFT KEY - SMALL'
        else:
            key_desc = 'SHAFT KEY - BIG'
            
        bom_items[key_desc] = {
            'qty': total_keys,
            'remarks': f"Total keys: {spring_qty} for springs, {drum_qty * 2} for drums, {spring_break_qty} for spring breaks, {iron_coupler_qty} for IRON COUPLER"
        }
    
    return bom_items

def get_coupler_bom(add_iron_coupler):
    """
    Adds an iron coupler to the BOM if selected.
    """
    bom_items = {}
    if add_iron_coupler:
        bom_items['IRON COUPLER'] = {'qty': 1, 'remarks': '1 Nos'}
    return bom_items

def get_spring_and_safety_bom(spring_size, spring_qty, add_spring_break, add_cable_break, add_spring_bumper):
    """
    Calculates the BOM for springs and safety accessories.
    """
    bom_items = {}
    
    if spring_qty > 0:
        spring_desc = "AZ-SPRING"
        bom_items[spring_desc] = {'qty': spring_qty, 'remarks': f"{spring_qty} springs | Size: {spring_size}"}

    if add_spring_break and spring_qty > 0:
        spring_break_qty = spring_qty
        spring_break_remarks = f"Qty depends on spring quantity. For {spring_qty} springs"
        if spring_qty % 2 != 0 and spring_qty > 1:
            spring_break_remarks += " (2 Right, 1 Left)"
        bom_items['INDUSTRIAL SPRING BREAK DEVICE'] = {'qty': spring_break_qty, 'remarks': spring_break_remarks}
        
    if add_cable_break:
        bom_items['ADJUSTABLE CABLE BREAK DEVICE'] = {'qty': 1, 'remarks': '1 pair'}
        
    if add_spring_bumper:
        bom_items['SPRING BUMPER - BIG'] = {'qty': 1, 'remarks': '1 pair'}
        
    return bom_items

def get_ferrule_bom(selected_operator_desc, parts_df, cols_map):
    """
    Calculates the BOM for ferrules based on the selected operator.
    """
    bom_items = {}
    if not selected_operator_desc or "No Operator" in selected_operator_desc:
        return bom_items

    ferrule_qty = 0
    
    operator_info = parts_df[parts_df[cols_map['part_desc']].astype(str).str.contains(selected_operator_desc, case=False, na=False)]
    
    if not operator_info.empty:
        part_number = str(operator_info.iloc[0][cols_map['part_number']]).strip().upper()
        
        ferrule_required_operators = ['AZGDO210A', 'AZGDO211A', 'AZGDSM212A']
        if part_number in ferrule_required_operators:
            ferrule_qty = 2
    
    if ferrule_qty > 0:
        bom_items["FERRULE"] = {'qty': ferrule_qty, 'remarks': f"{ferrule_qty} nos. for selected operator"}

    return bom_items

def get_cable_wire_bom(lift_type, selected_cable_wire, clear_height_mm, headroom):
    """
    Calculates the BOM for cable wires based on lift type and selection.
    """
    bom_items = {}
    
    if selected_cable_wire and "No Cable" not in selected_cable_wire:
        length = 0
        if "LOW LIFT" in lift_type.upper():
            length = clear_height_mm + 1000
        elif "HIGH LIFT" in lift_type.upper() or "VERTICAL LIFT" in lift_type.upper():
            length = clear_height_mm + headroom + 1000
        
        bom_items[selected_cable_wire] = {'qty': 1, 'remarks': f'Length: {length}mm | 1 Pair'}
    
    return bom_items

def get_cable_folder_bom(selected_cable_wire):
    """
    Calculates the BOM for both single and double cable folders.
    """
    bom_items = {}
    single_folder_desc = ""
    double_folder_desc = ""
    
    if not selected_cable_wire or "No Cable" in selected_cable_wire:
        return bom_items
    
    if "3MM" in selected_cable_wire:
        single_folder_desc = "CABLE FOLDER - 3MM - SINGLE"
        double_folder_desc = "CABLE FOLDER - 3MM - DOUBLE"
    elif "4MM" in selected_cable_wire:
        single_folder_desc = "CABLE FOLDER - 4MM - SINGLE"
        double_folder_desc = "CABLE FOLDER - 4MM - DOUBLE"
    elif "5MM" in selected_cable_wire:
        single_folder_desc = "CABLE FOLDER - 5MM - SINGLE"
        double_folder_desc = "CABLE FOLDER - 5MM - DOUBLE"
    elif "6MM" in selected_cable_wire:
        single_folder_desc = "CABLE FOLDER - 6MM - SINGLE"
        double_folder_desc = "CABLE FOLDER - 6MM - DOUBLE"
    
    if single_folder_desc:
        bom_items[single_folder_desc] = {'qty': 3, 'remarks': '3 Nos for selected cable wire'}
    if double_folder_desc:
        bom_items[double_folder_desc] = {'qty': 3, 'remarks': '3 Nos for selected cable wire'}
    
    return bom_items

def get_branding_bom(branding_option):
    """
    Calculates the BOM for the branding sticker based on a dropdown selection.
    """
    bom_items = {}
    if branding_option and branding_option.lower() == 'yes':
        bom_items['Autozon sticker'] = {'qty': 1, 'remarks': '1 Nos for branding'}
    return bom_items

def get_autozon_sticker_roll_bom(product, branding_option):
    """
    Calculates the BOM for the Autozon sticker roll based on the selected product and branding option.
    """
    bom_items = {}
    if product == "INDUSTRIAL SECTIONAL DOOR" and branding_option == "Yes":
        bom_items['Autozon sticker Roll'] = {'qty': 1, 'remarks': '1 roll for industrial branding'}
    return bom_items

def get_push_button_bom(push_button_option):
    """
    Calculates the BOM for the push button.
    """
    bom_items = {}
    if push_button_option and push_button_option.lower() == 'yes':
        bom_items['PUSH BUTTON'] = {'qty': 1, 'remarks': '1 Nos for control'}
    return bom_items

def get_photocell_bom(photocell_option):
    """
    Calculates the BOM for the photocell.
    """
    bom_items = {}
    if photocell_option and photocell_option.lower() == 'yes':
        bom_items['PHOTOCELL'] = {'qty': 1, 'remarks': '1 Nos for safety'}
    return bom_items

def get_hex_screw_bom(spring_qty):
    """
    Calculates the quantity of 10mm hexagonal head screws.
    """
    bom_items = {}
    if spring_qty > 0:
        qty = spring_qty * 2
        bom_items['HEXAGONALHEAD SCREW 10MM'] = {'qty': qty, 'remarks': 'Qty calculated as (QTY OF Torsional spring * 2)'}
    return bom_items

def get_hex_screw_8mm_bom(add_spring_bumper):
    """
    Calculates the quantity of 8mm hexagonal head screws if spring bumper is selected.
    """
    bom_items = {}
    if add_spring_bumper:
        bom_items['HEXAGONAL HEAD SCREW 8MM'] = {'qty': 8, 'remarks': 'Qty calculated as 8 for Add Spring Bumper'}
    return bom_items

def get_washer_bom(qty_hex_8mm, qty_hex_10mm):
    """
    Calculates the quantity of washers based on the quantity of both hexagonal head screws.
    """
    bom_items = {}
    total_qty = qty_hex_8mm + qty_hex_10mm
    if total_qty > 0:
        bom_items['WASHER'] = {'qty': total_qty, 'remarks': 'Qty calculated as QTY of 8mm and 10mm screws combined'}
    return bom_items

def get_support_frame_bom(support_frame_option):
    """
    Calculates the BOM for the support frame based on a dropdown selection.
    """
    bom_items = {}
    if support_frame_option and support_frame_option.lower() == 'yes':
        bom_items['SUPPORT FRAME'] = {'qty': 1, 'remarks': 'Support frame selected by user'}
    return bom_items

def get_adjustable_mounting_bracket_bom(selected_bracket_size, add_spring_break, spring_qty):
    """
    Calculates the BOM for ADJUSTABLE MOUNTING BRACKET.
    """
    bom_items = {}
    # Check if the bracket size is above 86mm and spring break is added
    if selected_bracket_size and selected_bracket_size.lower() != '86mm' and add_spring_break:
        # The quantity is the same as the spring quantity
        qty = spring_qty
        if qty > 0:
            bom_items['ADJUSTABLE MOUNTING BRACKET'] = {
                'qty': qty,
                'remarks': f'Qty calculated as number of spring brakes.'
            }
    return bom_items

def get_safety_sensor_bom(safety_sensor_option):
    """
    Calculates the BOM for safety sensors.
    """
    bom_items = {}
    if safety_sensor_option and safety_sensor_option.lower() == 'air bag sensor':
        bom_items['AIRBAG SENSOR'] = {'qty': 1, 'remarks': 'Air bag sensor selected by user'}
    elif safety_sensor_option and safety_sensor_option.lower() == 'safety edge sensor':
        bom_items['SAFETY EDGE SENSOR'] = {'qty': 1, 'remarks': 'Safety edge sensor selected by user'}
    return bom_items


def get_manual_release_bom(manual_release_option):
    """
    Calculates the BOM for a manual release.
    """
    bom_items = {}
    if manual_release_option and manual_release_option.lower() == 'yes':
        bom_items['MANUAL RELEASE'] = {'qty': 1, 'remarks': 'Manual release selected by user'}
    return bom_items

def get_self_tapping_screw_bom(bom_dict):
    """
    Calculates the quantity of self-tapping screws based on other items' quantities.
    """
    qty = 0
    # Determine the side hinge quantity based on which one is in the BOM
    side_hinge_qty = bom_dict.get('SIDE HINGE SMALL', {'qty': 0}).get('qty', 0)
    if side_hinge_qty == 0: # If small is not found, check for big
        side_hinge_qty = bom_dict.get('SIDE HINGE BIG', {'qty': 0}).get('qty', 0)
        
    # Apply the formula
    qty += (side_hinge_qty * 6)
    
    # Add other component quantities multiplied by their respective screw counts
    qty += (bom_dict.get('CENTER HINGE', {'qty': 0}).get('qty', 0) * 4)
    qty += (bom_dict.get('BOTTOM BRACKET', {'qty': 0}).get('qty', 0) * 10)
    qty += (bom_dict.get('ADJUSTABLE CABLE BREAK DEVICE', {'qty': 0}).get('qty', 0) * 10)
    qty += (bom_dict.get('UNADJUSTABLE TOP ROLLER', {'qty': 0}).get('qty', 0) * 6)
    qty += (bom_dict.get('ADJUSTABLE TOP ROLLER', {'qty': 0}).get('qty', 0) * 6)

    # Loop through brackets to handle different sizes
    bracket_sizes = ['86MM', '111MM', '127MM', '152MM']
    for size in bracket_sizes:
        qty += bom_dict.get(f'END SUPPORT BEARING BRACKET {size}', {'qty': 0}).get('qty', 0) * 2
        qty += bom_dict.get(f'CENTER SUPPORT BRACKET ({size})', {'qty': 0}).get('qty', 0) * 2

    # Add other fixed quantities
    qty += 8 + 20
    
    # Check if 'STRENGTHENING PROFILE' exists in the BOM and add screws for it.
    if 'STRENGTHENING PROFILE' in bom_dict:
        try:
            # Extract the length from the remarks string (e.g., 'Length: 1200mm')
            remarks_str = bom_dict['STRENGTHENING PROFILE']['remarks']
            length_str = remarks_str.split('Length:')[1].split('mm')[0].strip()
            length_mm = int(length_str)
            
            # Calculate the number of screws based on your new formula
            screws_per_profile = math.ceil(length_mm / 300) * 2
            
            # Add to the total quantity
            qty += screws_per_profile * bom_dict['STRENGTHENING PROFILE']['qty']
            
        except (IndexError, ValueError) as e:
            print(f"Warning: Could not parse strengthening profile length for screw calculation. Using default of 4 screws per profile. Error: {e}")
            qty += bom_dict['STRENGTHENING PROFILE']['qty'] * 4 # Fallback to the old calculation

    # Get track support length and convert it to int before calculation
    track_support_remarks = bom_dict.get('TRACK SUPPORT', {'remarks': 'Length: 0mm | 1 Pair'}).get('remarks')
    try:
        # Extract the number and convert to float for division, then round up
        track_support_length_str = track_support_remarks.split(':')[1].split('mm')[0].strip()
        if track_support_length_str:
            track_support_length = float(track_support_length_str)
            qty += math.ceil(track_support_length / 1000) * 2
    except (IndexError, ValueError):
        # Handle cases where the remarks string isn't in the expected format
        print("Warning: Could not parse track support length for screw calculation. Using 0.")
        
    return {'SELF TAPPING SCREW': {'qty': int(qty), 'remarks': 'Calculated based on other components.'}}


def get_lag_screw_bom(bom_dict):
    """
    Calculates the quantity of lag screws based on the provided formula.
    """
    qty = 0
    # Retrieve quantities of other components
    spring_qty = bom_dict.get('AZ-SPRING', {'qty': 0}).get('qty', 0)
    
    # Loop through brackets to get total quantities
    center_bracket_qty = 0
    end_bracket_qty = 0
    bracket_sizes = ['86MM', '111MM', '127MM', '152MM']
    for size in bracket_sizes:
        center_bracket_qty += bom_dict.get(f'CENTER SUPPORT BRACKET ({size})', {'qty': 0}).get('qty', 0)
        end_bracket_qty += bom_dict.get(f'END SUPPORT BEARING BRACKET {size}', {'qty': 0}).get('qty', 0)

    # Get track support length from remarks
    track_support_remarks = bom_dict.get('TRACK SUPPORT', {'remarks': 'Length: 0mm | 1 Pair'}).get('remarks')
    track_support_length = 0
    try:
        track_support_length_str = track_support_remarks.split(':')[1].split('mm')[0].strip()
        if track_support_length_str:
            track_support_length = float(track_support_length_str)
    except (IndexError, ValueError):
        print("Warning: Could not parse track support length for Lag Screw calculation. Using 0.")
    
    # Apply the formula
    qty = (track_support_length // 1000) * 2
    qty += (spring_qty * 2)
    qty += (center_bracket_qty * 2)
    qty += (end_bracket_qty * 4)
    
    # Ensure quantity is an integer
    return {'LAG SCREW': {'qty': int(qty), 'remarks': 'Calculated based on track, springs, and brackets.'}}

# --- Main Part Selection Logic (combines all sub-functions) ---
def select_parts(clear_width_mm, clear_height_mm, panel_description, rect_window_qty, round_window_qty, spring_size, spring_qty, add_spring_break, add_cable_break, add_spring_bumper, selected_handle_desc, selected_drum_desc, selected_shaft_desc, add_iron_coupler, selected_bracket_size, selected_operator_desc, headroom, lift_type, selected_cable_wire, branding_option, push_button_option, photocell_option, product, support_frame_option, safety_sensor_option, manual_release_option, fascia_width, fascia_length,
               polycarbonate_sheet=None, side_profile=None, top_profile=None, bottom_profile=None, centre_profile=None):
    """
    Main function to combine all BOM calculations.
    """
    # Create a column mapping for robust lookup
    cols_map = find_columns(parts_df.columns)
    
    bom_items_panels, num_panels = get_panel_and_accessory_bom( # Capture num_panels
        clear_width_mm, clear_height_mm, panel_description, rect_window_qty, round_window_qty, selected_handle_desc
    )
    
    if '2" Track' in bom_items_panels:
        del bom_items_panels['2" Track']
    
    bom_items_horizontal_track = get_horizontal_track_bom(
        lift_type, clear_height_mm, add_spring_bumper, headroom
    )
    
    # Get the quantity of INSTALLATION BRACKET for the new calculation
    installation_bracket_qty = bom_items_horizontal_track.get('INSTALLATION BRACKET', {}).get('qty', 0)

    # Add ADJUSTABLE CONNECTION PLATE with the same quantity as INSTALLATION BRACKET
    bom_items_adjustable_plate = {}
    if installation_bracket_qty > 0:
        bom_items_adjustable_plate = {
            'ADJUSTABLE CONNECTION PLATE': {
                'qty': installation_bracket_qty,
                'remarks': 'Same quantity as Installation Bracket.'
            }
        }

    bom_items_vertical_track, vertical_track_length = get_vertical_track_bom( # Capture vertical_track_length
        lift_type, clear_height_mm, headroom
    )

    bom_items_track_support, track_support_length = get_track_support_bom( # Capture track_support_length
        lift_type, clear_height_mm, headroom, vertical_track_length
    )

    bom_items_seal_track_support = get_seal_for_track_support_bom(track_support_length) # New call for seal for track support

    bom_items_center_hinge = get_center_hinge_bom(num_panels, clear_width_mm) # New call for CENTER HINGE

    bom_items_side_hinge, side_hinge_qty = get_side_hinge_bom(num_panels, clear_width_mm) # New call for side hinge, capture qty

    bom_items_nylon_roller = get_nylon_roller_bom(clear_width_mm, side_hinge_qty) # New call for nylon roller

    bom_items_top_roller = get_top_roller_bom(lift_type) # New call for top roller

    bom_items_bottom_bracket = get_bottom_bracket_bom(add_cable_break) # New call for bottom bracket

    bom_items_springs_and_safety = get_spring_and_safety_bom(
        spring_size, spring_qty, add_spring_break, add_cable_break, add_spring_bumper
    )
    
    spring_break_qty_for_keys = bom_items_springs_and_safety.get('INDUSTRIAL SPRING BREAK DEVICE', {}).get('qty', 0)
    drum_qty_for_keys = 1 if selected_drum_desc else 0

    bom_items_coupler = get_coupler_bom(add_iron_coupler)

    bom_items_shaft_key = get_shaft_key_bom(
        selected_shaft_desc, spring_qty, drum_qty_for_keys, spring_break_qty_for_keys, 2 if add_iron_coupler else 0 
    )
    
    bom_items_brackets = get_brackets_bom(
        selected_bracket_size, add_spring_break, spring_qty, clear_width_mm
    )
    
    bom_items_operator = get_operator_bom(selected_operator_desc)

    bom_items_ferrule = get_ferrule_bom(selected_operator_desc, parts_df, cols_map)

    # New function call for Cable Wire
    bom_items_cable_wire = get_cable_wire_bom(lift_type, selected_cable_wire, clear_height_mm, headroom)

    #New function call for CONNECTION PLATE 200MM, passing the vertical_track_length
    bom_items_connection_plate_200mm = get_connection_plate_200mm_bom(lift_type, vertical_track_length)

    # New function call for Cable Folder, passing the new flag
    bom_items_cable_folder = get_cable_folder_bom(selected_cable_wire)
    
    # New function call for branding sticker
    bom_items_branding = get_branding_bom(branding_option)

    # New function call for Autozon sticker roll
    bom_items_autozon_roll = get_autozon_sticker_roll_bom(product, branding_option)

    # New function call for push button
    bom_items_push_button = get_push_button_bom(push_button_option)
    
    # New functions for Hexagonal Head Screws
    bom_items_hex_screw_10mm = get_hex_screw_bom(spring_qty)
    bom_items_hex_screw_8mm = get_hex_screw_8mm_bom(add_spring_bumper)

    # New function for support frame
    bom_items_support_frame = get_support_frame_bom(support_frame_option)
    
    # New function for adjustable mounting bracket
    bom_items_adjustable_mounting_bracket = get_adjustable_mounting_bracket_bom(selected_bracket_size, add_spring_break, spring_qty)

    # New function for safety sensor
    bom_items_safety_sensor = get_safety_sensor_bom(safety_sensor_option)

    # New function for manual release
    bom_items_manual_release = get_manual_release_bom(manual_release_option)

    # Add the new "SLOTTED L ANGLE" item
    bom_items_slotted_l_angle = {'SLOTTED L ANGLE': {'qty': 1, 'remarks': 'Added as a fixed item.'}}

    # New function carriage bolt 8MM calculation
    low_lift = "LOW LIFT" in lift_type.upper()
    bom_items_carriage_bolt_8mm = {'CARRIAGE BOLT 8MM': {'qty': 10 if low_lift else 50, 'remarks': 'Added with fixed quantity.'}}
    
    # Add JAMB BRACKET (L PIECE) with fixed quantity
    bom_items_jamb_bracket = {'JAMB BRACKET (L PIECE)': {'qty': (2 * 1), 'remarks': 'Added with fixed quantity.'}}

    # Add CARRIAGE BOLT 6MM calculation
    vertical_lift = "VERTICAL LIFT" in lift_type.upper()
    bom_items_carriage_bolt_6mm = {'CARRIAGE BOLT 6MM': {'qty': 100 if vertical_lift else 60, 'remarks': 'Added with fixed quantity.'}}
    
    # Add Fascia logic here
    bom_items_fascia = {}
    bom_items_fascia_screws = {}
    if fascia_width and fascia_length:
        # Check if the panel_description exists in the database
        panel_info_row = parts_df[parts_df[cols_map['part_desc']].astype(str).str.strip().str.lower() == panel_description.lower()]
        fascia_item = {
            'qty': 1,
            'remarks': f'Fascia: Length {fascia_length}mm x Width {fascia_width}mm'
        }
        # Copy the part number, specification, etc. from the selected panel
        if not panel_info_row.empty:
            panel_info_row = panel_info_row.iloc[0]
            fascia_item.update({
                'part_number': str(panel_info_row[cols_map['part_number']]),
                'part_desc': 'FASCIA',  # Use 'FASCIA' as the part description
                'specification': str(panel_info_row[cols_map['specification']]),
                'unit': 'Nos',
                'image_path': str(panel_info_row.get(cols_map.get('image_path', ''), '')),
                'category': 'Optional Accessories'
            })
        bom_items_fascia['FASCIA'] = fascia_item

        # Calculate Fascia Fitting Screws
        fascia_fitting_screw_qty = int(((fascia_width // 1000) * 2) + (4 + 5))
        bom_items_fascia_screws['FASCIA FITTING SCREW'] = {
            'qty': fascia_fitting_screw_qty,
            'remarks': f'Calculated for Fascia with width {fascia_width}mm'
        }
    
    # Combine ALL component-specific dictionaries into a single dictionary FIRST.
    # This creates the full 'bom_items' dictionary with all items.
    # It must happen BEFORE any dependent calculations.
    bom_items = {
        **bom_items_panels, 
        **bom_items_horizontal_track,
        **bom_items_adjustable_plate, 
        **bom_items_vertical_track,
        **bom_items_track_support, 
        **bom_items_seal_track_support, 
        **bom_items_center_hinge, 
        **bom_items_side_hinge, 
        **bom_items_nylon_roller, 
        **bom_items_top_roller, 
        **bom_items_bottom_bracket, 
        **bom_items_springs_and_safety, 
        **bom_items_coupler, 
        **bom_items_shaft_key, 
        **bom_items_brackets, 
        **bom_items_operator, 
        **bom_items_ferrule,
        **bom_items_cable_wire, 
        **bom_items_cable_folder,
        **bom_items_branding,
        **bom_items_autozon_roll,
        **bom_items_push_button,
        **bom_items_hex_screw_10mm,
        **bom_items_hex_screw_8mm,
        **bom_items_support_frame,
        **bom_items_adjustable_mounting_bracket,
        **bom_items_safety_sensor,
        **bom_items_manual_release,
        **bom_items_slotted_l_angle,
        **bom_items_carriage_bolt_6mm,
        **bom_items_carriage_bolt_8mm,
        **bom_items_connection_plate_200mm,
        **bom_items_jamb_bracket,
        **bom_items_fascia, # Add the fascia dictionary here
        **bom_items_fascia_screws # Add the new fascia screws dictionary
    }

    # Add selected drum and shaft descriptions directly to the main dictionary.
    if selected_drum_desc:
        bom_items[selected_drum_desc] = {'qty': 1, 'remarks': '1 Pair'}
    if selected_shaft_desc:
        shaft_length = clear_width_mm + 500
        bom_items[selected_shaft_desc] = {'qty': 1, 'remarks': f'Length: {shaft_length}mm'}
        
    # --- START MODIFICATION: Add Full View Panel custom parts with DB intent ---
    
    # 1. Logic for POLYCARBONATE SHEET
    pc_qty = 0
    pc_remarks = f'Details: {polycarbonate_sheet or "Not specified"}'
    
    if polycarbonate_sheet:
        try:
            # Try to parse the input as an integer quantity
            pc_qty = int(polycarbonate_sheet)
            pc_remarks = 'Quantity specified by user.'
        except (ValueError, TypeError):
            # If not an integer (it's a description/length), default to quantity 1
            pc_qty = 1
            
    if pc_qty > 0:
        # Item added by name. generate_bom_excel will perform the DB lookup for Part No, Spec, etc.
        bom_items['POLYCARBONATE SHEET'] = {
            'qty': pc_qty, 
            'remarks': pc_remarks, 
            'category': 'POLYCARBONATE SHEET' # Hint for categorization/default
        }
    
    # 2. Logic for other Profiles (Added by name for DB lookup)
    # We validate inputs and default to 1 if not a valid digit, as required for the inputs being used as QTY.
    sp_qty = int(side_profile) if side_profile and side_profile.isdigit() else 1
    tp_qty = int(top_profile) if top_profile and top_profile.isdigit() else 1
    bt_qty = int(bottom_profile) if bottom_profile and bottom_profile.isdigit() else 1
    cp_qty = int(centre_profile) if centre_profile and centre_profile.isdigit() else 1
    
    if side_profile:
        bom_items['END PROFILE'] = {'qty': sp_qty, 'remarks': f'Length: {clear_width_mm+50}mm', 'category': 'PROFILE'}
    if top_profile:
        bom_items['TOP PROFILE'] = {'qty': tp_qty, 'remarks': f'Length: {clear_width_mm+50}mm', 'category': 'PROFILE'}
    if bottom_profile:
        # Note: Using ' AL BOTTOM PROFILE' for lookup, based on CATEGORY_MAPPING
        bom_items[' AL BOTTOM PROFILE'] = {'qty': bt_qty, 'remarks': f'Qty specified by user: {bottom_profile}', 'category': 'PROFILE'}
    if centre_profile:
        bom_items['CENTRE PROFILE'] = {'qty': cp_qty, 'remarks': f'Qty specified by user: {centre_profile}', 'category': 'PROFILE'}
        
    # 3. New Requirement: BOTTOM ATTACHMENT PROFILE (if Full View is selected)
    if panel_description == 'Full view panel':
        bom_items['BOTTOM ATTACHMENT PROFILE'] = {
            'qty': 1, 
            'remarks': f'Length: {clear_width_mm+50}mm' ,
            'category': 'Profile Accessories'
        }
        bom_items['L & KEY BOLT'] = {
            'qty': 100, 
            'remarks': 'Added for Full View Panel', 
            'category': 'Profile Accessories'
        }
    # --- END MODIFICATION ---
    
    # === STEP 2: CALCULATE DEPENDENT ITEMS ===
    # Now that 'bom_items' contains all base components, you can calculate items that depend on them.

    # Calculate Lag Screws.
    bom_items_lag_screw = get_lag_screw_bom(bom_items)
    bom_items.update(bom_items_lag_screw)

    # Now that 'LAG SCREW' is in the dictionary, you can safely retrieve its quantity.
    lag_screw_qty = bom_items.get('LAG SCREW', {}).get('qty', 0)

    # Calculate Washers.
    bom_items_washer = {'WASHER': {'qty': lag_screw_qty, 'remarks': 'Qty same as Lag Screws.'}}
    bom_items.update(bom_items_washer)

    # Calculate Self-Tapping Screws.
    bom_items_screws = get_self_tapping_screw_bom(bom_items)
    bom_items.update(bom_items_screws)

    # Calculate C CHANNEL only if a horizontal track is present
    if 'HORIZONTAL TRACK R12' in bom_items or 'HORIZONTAL TRACK R15' in bom_items:
        c_channel_length = 0
        if "LOW LIFT" in lift_type.upper() or "VERTICAL LIFT" in lift_type.upper():
            c_channel_length = clear_width_mm + 500
            remarks = f'Length: {c_channel_length}mm | To fix on the end of horizontal tracks'
            bom_items['C CHANNEL'] = {'qty': 1, 'remarks': remarks}
        elif "HIGH LIFT" in lift_type.upper():
            c_channel_length = clear_width_mm + 500
            remarks = f'1 Length: {c_channel_length}mm | 1 Length 3000mm FOR TRACK FIXING.'
            bom_items['C CHANNEL'] = {'qty': 2, 'remarks': remarks}
    
    return bom_items

def find_columns(columns):
    """
    A more robust way to find column names based on common variations.
    """
    cols_map = {}
    for col in columns:
        stripped_col = str(col).strip().lower()
        if 'part desc' in stripped_col:
            cols_map['part_desc'] = col
        elif 'image' in stripped_col: # We still need to know the 'IMAGE' column for display in Excel, even if we construct the path from PART NUMBER
            cols_map['image_path'] = col
        elif 'part no' in stripped_col or 'part number' in stripped_col:
            cols_map['part_number'] = col
        elif 'specification' in stripped_col:
            cols_map['specification'] = col
        elif 'unit' in stripped_col:
            cols_map['unit'] = col
        elif 'category' in stripped_col:
            cols_map['category'] = col
    return cols_map

# --- Excel Generation Logic (adapted for Flask) ---
def generate_bom_excel(user_data, panel_description, rect_window_qty, round_window_qty, spring_size, spring_qty, add_spring_break, add_cable_break, add_spring_bumper, selected_handle_desc, selected_drum_desc, selected_shaft_desc, add_iron_coupler, selected_bracket_size, selected_operator_desc, headroom, lift_type, selected_cable_wire, branding_option, push_button_option, photocell_option, product, support_frame_option, safety_sensor_option, manual_release_option, fascia_width, fascia_length,
                      polycarbonate_sheet, side_profile, top_profile, bottom_profile, centre_profile):
    try:
        clear_width = int(user_data.get("Clear Width (mm)"))
        clear_height = int(user_data.get("Clear Height (mm)"))
        lift_type = user_data.get("Type of Lift")
        
        # Use the robust column finder
        cols_map = find_columns(parts_df.columns)
        
        selected_items = select_parts(clear_width, clear_height, panel_description, rect_window_qty, round_window_qty, spring_size, spring_qty, add_spring_break, add_cable_break, add_spring_bumper, selected_handle_desc, selected_drum_desc, selected_shaft_desc, add_iron_coupler, selected_bracket_size, selected_operator_desc, headroom, lift_type, selected_cable_wire, branding_option, push_button_option, photocell_option, product, support_frame_option, safety_sensor_option, manual_release_option, fascia_width, fascia_length,
                                    polycarbonate_sheet, side_profile, top_profile, bottom_profile, centre_profile)
        
        bom_data = []
        image_errors = [] # List to store details of missing images
        
        required_cols = ['part_desc', 'part_number', 'specification', 'unit', 'category'] 
        if not all(c in cols_map for c in required_cols):
            missing_cols = [c for c in required_cols if c not in cols_map]
            print(f"DEBUG: Found columns in Excel: {list(parts_df.columns)}")
            raise KeyError(f"Missing one or more required columns in the Excel file: {missing_cols}")

        s_no = 1
        
        # Sanitize the 'Part Description' column from parts_df ONCE for robust matching
        db_part_desc_series = parts_df[cols_map['part_desc']].astype(str).str.strip().str.lower()
        db_sanitized_col = db_part_desc_series.str.replace(' ', '').str.replace('(', '').str.replace(')', '').str.replace('-', '')
        
        for part_desc, item_data in selected_items.items():
            # Skip items with quantity 0
            if item_data['qty'] == 0:
                print(f"Skipping '{part_desc}' as quantity is 0.")
                continue

            print(f"\n--- Processing Part: {part_desc} ---")
            
            # Sanitize the part_desc from selected_items for robust matching
            sanitized_part_desc_for_lookup = part_desc.strip().lower().replace(' ', '').replace('(', '').replace(')', '').replace('-', '')
            print(f"Sanitized lookup desc (from selected_items): '{sanitized_part_desc_for_lookup}'")

            # Initialize variables with default values
            part_number = ""
            specification = ""
            unit = "Nos"
            category = "Miscellaneous"
            current_image_filename = ""
            remarks = item_data['remarks']
            
            # Use a more robust lookup logic
            # Search in CATEGORY_MAPPING first, with partial matching for flexibility
            mapped_category = None
            for key, value in CATEGORY_MAPPING.items():
                sanitized_key = key.lower().replace(' ', '').replace('(', '').replace(')', '').replace('-', '')
                if sanitized_key in sanitized_part_desc_for_lookup:
                    mapped_category = value
                    break
            
            # If a category was found in the mapping, use it
            if mapped_category:
                category = mapped_category
            
            # Priority 1: If category was set directly in select_parts (like for custom profiles), use it
            if item_data.get('category'):
                category = item_data['category']
                
            # Now, attempt to find the part in the main database to get other details
            part_info_row = parts_df[db_sanitized_col.str.contains(sanitized_part_desc_for_lookup, case=False, na=False, regex=True)]
            
            # Handle specific cases for parts not in the database
            if part_desc.upper() == 'FASCIA':
                # Use the panel info to get its part number and spec
                panel_info_row_fascia = parts_df[parts_df[cols_map['part_desc']].astype(str).str.strip().str.lower() == panel_description.lower()]
                if not panel_info_row_fascia.empty:
                    part_info_row = panel_info_row_fascia.iloc[0:1] # Take the first row as a single-row DataFrame
            
            if not part_info_row.empty:
                part_info_row = part_info_row.iloc[0]
                part_number = str(part_info_row[cols_map['part_number']]).strip()
                specification = str(part_info_row[cols_map['specification']])
                unit = str(part_info_row[cols_map['unit']])
                # Only overwrite category if it wasn't manually set above (e.g., for custom profiles)
                if pd.notna(part_info_row[cols_map['category']]) and not item_data.get('category'):
                    category = str(part_info_row[cols_map['category']])
                
                # --- START FIX FOR IMAGE FILENAME ---
                if 'image_path' in cols_map and pd.notna(part_info_row[cols_map['image_path']]):
                    image_path_from_db = str(part_info_row[cols_map['image_path']]).strip()
                    current_image_filename = os.path.basename(image_path_from_db)
                elif part_number:
                    # Fallback to Part Number + .jpg only if Part Number is available
                    part_number_for_filename = part_number.replace(' ', '')
                    current_image_filename = f"{part_number_for_filename}.jpg"
                else:
                    # Set to empty string if no image path or part number is found
                    current_image_filename = "" 
                # --- END FIX FOR IMAGE FILENAME ---

            else:
                if mapped_category:
                    print(f"Info: Part '{part_desc}' is a calculated item. Using category '{mapped_category}'.")
                else:
                    print(f"Warning: Part Description '{part_desc}' not found in database or mapping. Using default category '{category}'.")
                    
            desc_lower = part_desc.strip().lower()
            if ('end support bearing bracket' in desc_lower or 
                'drum' in desc_lower or 
                ('single' in desc_lower and 'cap' in desc_lower) or 
                ('double' in desc_lower and 'cap' in desc_lower) or
                'break' in desc_lower or 
                'bumper' in desc_lower or
                'horizontal track' in desc_lower or
                'vertical track' in desc_lower or  
                'double track' in desc_lower or
                'track support' in desc_lower or
                'bottom bracket' in desc_lower or 
                'pair' in unit.lower()):
                unit = 'Pair'
            elif 'cable wire' in desc_lower:
                unit = 'Pair'
            elif any(s in desc_lower for s in ['installation bracket', 'adjustable connection plate', 'self tapping screw', 'CARRIAGE BOLT 10MM', 'jamb bracket', 'seal for track support', 'plate for double track', 'center hinge', 'side hinge', 'nylon roller', 'top roller']):
                unit = 'Nos'
            elif category.strip().lower() == 'panel':
                unit = 'Nos'
            else:
                unit = 'Nos'

            actual_size = ""
            actual_qty = ""
            remark = "" 
            bom_data.append([
                s_no, current_image_filename, part_number, part_desc, specification, item_data['qty'], unit, remarks, category, actual_size, actual_qty, actual_size, actual_qty, remark
            ])
            s_no += 1
                
        bom_columns = ['S.No', 'IMAGE', 'PART NUMBER', 'PART DESCRIPTION', 'SPECIFICATION', 'QTY', 'UNIT', 'REMARKS', 'CATEGORY', 'ACTUAL SIZE', 'ACTUAL QTY', 'ACTUAL SIZE', 'ACTUAL QTY', 'REMARK']
        bom_df = pd.DataFrame(bom_data, columns=bom_columns)

        if not bom_df['CATEGORY'].empty:
            dynamic_categories = bom_df['CATEGORY'].astype(str).str.strip().str.title().unique().tolist()
            preferred_order = [
                'Panel',
                'Polycarbonate Sheet',
                'Profile',
                'Profile Accessories',
                'Panel Accessories',
                'Shaft & Accessories',
                'Cable Wire',
                'Track And Accessories',
                'Optional Accessories',
                'Hardware',
                'Branding',
                'Operator'
            ]
            for cat in dynamic_categories:
                if cat not in preferred_order:
                    preferred_order.append(cat)
            category_order = preferred_order
        else:
            category_order = []
            
        bom_df['CATEGORY'] = pd.Categorical(bom_df['CATEGORY'].str.title(), categories=category_order, ordered=True)

        bom_df.sort_values(by='CATEGORY', inplace=True)
        bom_df['S.No'] = range(1, len(bom_df) + 1)
        
        bom_start_row = 9
        
        # Use a temporary file path for the generated Excel file
        generated_bom_path = os.path.join(BASE_DIR, 'generated_door_bom.xlsx')
        with pd.ExcelWriter(generated_bom_path, engine='openpyxl') as writer:
            bom_df.to_excel(writer, sheet_name='BOM', index=False, startrow=bom_start_row)

        workbook = openpyxl.load_workbook(generated_bom_path)
        sheet = workbook['BOM']
        
        thin_border = Border(left=Side(style='thin'), 
                             right=Side(style='thin'), 
                             top=Side(style='thin'), 
                             bottom=Side(style='thin'))

        header_data_items = list(user_data.items())
        # --- NEW STYLING START ---
        header_fill = PatternFill(start_color="0F243E", end_color="0F243E", fill_type="solid")
        header_font_white = Font(bold=True, color="FFFFFF", size=16, name='Times New Roman') 
        data_font_large = Font(size=16, name='Times New Roman')
        
        # Set Column B Width to 20
        sheet.column_dimensions['B'].width = 20

        # Format Rows 1 to 6
        for i in range(6): 
            row_num = i + 1
            
            # Set Row Height to 75 (100 pixels)
            sheet.row_dimensions[row_num].height = 60
            # New light blue fill for data columns
            data_fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
            
            # Format Column A-B (Left Side)
            cell_left = sheet.cell(row=row_num, column=1)
            cell_left.value = header_data_items[i][0] + ":"
            cell_left.fill = header_fill
            cell_left.font = header_font_white
            cell_left.alignment = Alignment(horizontal='right', vertical='center')
            
            # Ensure Column B (part of merge) is also colored
            sheet.cell(row=row_num, column=2).fill = header_fill
            
            # Data cell (Column C) - Font Size 16
            cell_c = sheet.cell(row=row_num, column=3, value=header_data_items[i][1])
            cell_c.font = data_font_large
            cell_c.alignment = Alignment(horizontal='left', vertical='center')

            # 2. Format Column C-D (Data Area 1 - Light Blue)
            cell_c = sheet.cell(row=row_num, column=3, value=header_data_items[i][1])
            cell_c.font = data_font_large
            cell_c.fill = data_fill
            cell_c.alignment = Alignment(horizontal='left', vertical='center')
            sheet.cell(row=row_num, column=4).fill = data_fill # Column D
    
            # 4. Format Column G-H-I (Data Area 2 - Light Blue)
            cell_g = sheet.cell(row=row_num, column=7, value=header_data_items[i+6][1])
            cell_g.font = data_font_large
            cell_g.fill = data_fill
            cell_g.alignment = Alignment(horizontal='left', vertical='center')
            sheet.cell(row=row_num, column=8).fill = data_fill
            sheet.cell(row=row_num, column=9).fill = data_fill
            sheet.cell(row=row_num, column=10).fill = data_fill
            sheet.cell(row=row_num, column=11).fill = data_fill
            sheet.cell(row=row_num, column=12).fill = data_fill
            sheet.cell(row=row_num, column=13).fill = data_fill
            sheet.cell(row=row_num, column=14).fill = data_fill
            
            # Format Column E-F (Right Side)
            if (i + 6) < len(header_data_items):
                cell_right = sheet.cell(row=row_num, column=5)
                cell_right.value = header_data_items[i+6][0] + ":"
                cell_right.fill = header_fill
                cell_right.font = header_font_white
                cell_right.alignment = Alignment(horizontal='right', vertical='center')
                
                sheet.cell(row=row_num, column=6).fill = header_fill
                sheet.cell(row=row_num, column=6).font = header_font_white
                # Data cell (Column G) - Font Size 16
                cell_g = sheet.cell(row=row_num, column=7, value=header_data_items[i+6][1])
                cell_g.font = data_font_large
                cell_g.alignment = Alignment(horizontal='left', vertical='center')
        # --- NEW STYLING END ---

        # Format Column A-B (Rows 1 to 6)
        for i in range(6): 
            row_num = i + 1
            # Apply to merged cell A (Left side)
            cell_left = sheet.cell(row=row_num, column=1)
            cell_left.value = header_data_items[i][0] + ":"
            cell_left.fill = header_fill
            cell_left.font = header_font_white
            cell_left.alignment = Alignment(horizontal='right', vertical='center')
            
            # Apply fill to the rest of the merged range (B) so the color is seamless
            sheet.cell(row=row_num, column=2).fill = header_fill
            
            # Data cell (Column C)
            sheet.cell(row=row_num, column=3, value=header_data_items[i][1])
            sheet.cell(row=row_num, column=3).alignment = Alignment(horizontal='left', vertical='center')
            
        # Format Column E-F (Rows 1 to 6)
        for i in range(6):
            row_num = i + 1
            # Apply to merged cell E (Right side)
            cell_right = sheet.cell(row=row_num, column=5)
            # Use i+6 to pull the next set of data from user_data_items
            if (i + 6) < len(header_data_items):
                cell_right.value = header_data_items[i+6][0] + ":"
                cell_right.fill = header_fill
                cell_right.font = header_font_white
                cell_right.alignment = Alignment(horizontal='right', vertical='center')
                
                # Apply fill to the rest of the merged range (F)
                sheet.cell(row=row_num, column=6).fill = header_fill
                
                # Data cell (Column G)
                sheet.cell(row=row_num, column=7, value=header_data_items[i+6][1])
                sheet.cell(row=row_num, column=7).alignment = Alignment(horizontal='left', vertical='center')

        for i in range(5):
            sheet.merge_cells(start_row=i+1, start_column=1, end_row=i+1, end_column=2)
            sheet.cell(row=i+1, column=1, value=header_data_items[i][0] + ":").font = header_font_white
            sheet.cell(row=i+1, column=3, value=header_data_items[i][1])
            sheet.cell(row=i+1, column=1).alignment = Alignment(horizontal='right', vertical='center')
            sheet.cell(row=i+1, column=3).alignment = Alignment(horizontal='left', vertical='center')
            
        for i in range(5):
            sheet.merge_cells(start_row=i+1, start_column=5, end_row=i+1, end_column=6)
            sheet.cell(row=i+1, column=5, value=header_data_items[i+5][0] + ":").font = header_font_white
            sheet.cell(row=i+1, column=7, value=header_data_items[i+5][1])
            sheet.cell(row=i+1, column=5).alignment = Alignment(horizontal='right', vertical='center')
            sheet.cell(row=i+1, column=7).alignment = Alignment(horizontal='left', vertical='center')

        door_dim_row = 6
        sheet.merge_cells(start_row=door_dim_row, start_column=1, end_row=door_dim_row, end_column=2)
        sheet.cell(row=door_dim_row, column=1, value=header_data_items[10][0] + ":").font = header_font_white
        sheet.cell(row=door_dim_row, column=1).alignment = Alignment(horizontal='right', vertical='center')
        sheet.cell(row=door_dim_row, column=3, value=header_data_items[10][1])
        sheet.cell(row=door_dim_row, column=3).alignment = Alignment(horizontal='left', vertical='center')
        
        sheet.merge_cells(start_row=door_dim_row, start_column=5, end_row=door_dim_row, end_column=6)
        sheet.cell(row=door_dim_row, column=5, value=header_data_items[11][0] + ":").font = header_font_white
        sheet.cell(row=door_dim_row, column=5).alignment = Alignment(horizontal='right', vertical='center')
        sheet.cell(row=door_dim_row, column=7, value=header_data_items[11][1])
        sheet.cell(row=door_dim_row, column=7).alignment = Alignment(horizontal='left', vertical='center')  

        sheet.column_dimensions['A'].width = 20
        sheet.column_dimensions['B'].width = 21
        sheet.column_dimensions['C'].width = 25
        sheet.column_dimensions['D'].width = 2
        sheet.column_dimensions['E'].width = 20
        sheet.column_dimensions['F'].width = 2
        sheet.column_dimensions['G'].width = 25

        column_widths = {'A': 5, 'B': 25, 'C': 17, 'D': 30, 'E': 40, 'F': 5, 'G': 10, 'H': 30, 'I': 15, 'J': 17, 'K': 17, 'L': 17, 'M': 17, 'N': 17}
        
        for col_name, width in column_widths.items():
            sheet.column_dimensions[col_name].width = width

        # ========================================================
        # INSERT THE NEW MERGED SECTION SPECIFICATIONS HERE
        # ========================================================
        section_font = Font(name='Times New Roman', bold=True, size=12, color="FFFFFF")
        section_alignment = Alignment(horizontal='center', vertical='center')
        pdi_font = Font(name='Times New Roman', bold=True, size=12, color="000000")

        fill_production = PatternFill(start_color="0F243E", end_color="0F243E", fill_type="solid") 
        fill_process = PatternFill(start_color="0F243E", end_color="0F243E", fill_type="solid")    
        fill_pdi = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")        

        sheet.row_dimensions[9].height = 28

        # Section 1: PRODUCTION BOM (Columns A to I -> 1 to 9)
        sheet.merge_cells(start_row=9, start_column=1, end_row=9, end_column=9)
        cell_prod = sheet.cell(row=9, column=1, value="PRODUCTION BOM")
        cell_prod.font = section_font
        cell_prod.alignment = section_alignment
        for col in range(1, 10):
            c = sheet.cell(row=9, column=col)
            c.fill = fill_production
            c.border = thin_border

        # Section 2: PROCESS CHECKLIST (Columns J to K -> 10 to 11)
        sheet.merge_cells(start_row=9, start_column=10, end_row=9, end_column=11)
        cell_process = sheet.cell(row=9, column=10, value="PROCESS CHECKLIST")
        cell_process.font = section_font
        cell_process.alignment = section_alignment
        for col in range(10, 12):
            c = sheet.cell(row=9, column=col)
            c.fill = fill_process
            c.border = thin_border

        # Section 3: PDI CHECK LIST (Columns L to N -> 12 to 14)
        sheet.merge_cells(start_row=9, start_column=12, end_row=9, end_column=14)
        cell_pdi = sheet.cell(row=9, column=12, value="PDI CHECK LIST")
        cell_pdi.font = pdi_font
        cell_pdi.alignment = section_alignment
        for col in range(12, 15):
            c = sheet.cell(row=9, column=col)
            c.fill = fill_pdi
            c.border = thin_border
        # ========================================================

        header_fill = PatternFill(start_color="0F243E", end_color="0F243E", fill_type="solid")    
        header_font = Font(name='Times New Roman', bold=True, color="FFFFFF")
        header_alignment = Alignment(horizontal='center', vertical='center')
        for cell in sheet[f'{bom_start_row+1}:{bom_start_row+1}']:
            cell.font = header_font
            cell.alignment = header_alignment
            cell.fill = header_fill
            cell.border = thin_border

        for row_idx, row_data in bom_df.iterrows():
            excel_row = bom_start_row + bom_df.index.get_loc(row_idx) + 2
            
            for col_idx, col_name in enumerate(bom_columns):
                cell = sheet.cell(row=excel_row, column=col_idx + 1)
                cell.alignment = Alignment(vertical='top')
                cell.border = thin_border
            
                if col_name in ['PART NUMBER', 'SPECIFICATION', 'REMARKS', 'CATEGORY']:
                    cell.alignment = Alignment(wrapText=True, vertical='top')
        
            image_filename_for_row = row_data['IMAGE'] 
            
            if isinstance(image_filename_for_row, str) and image_filename_for_row.strip() and image_filename_for_row.lower() != 'n/a':
                full_image_path = os.path.join(BASE_IMAGE_PATH, image_filename_for_row)
                
                print(f"Attempting to load image from: {full_image_path}")

                if os.path.exists(full_image_path):
                    try:
                        img = OpenpyxlImage(full_image_path)
                        img.width = 100
                        img.height = 100
                        sheet.add_image(img, f'B{excel_row}') 
                        sheet.row_dimensions[excel_row].height = 75 
                    except Exception as e:
                        print(f"Failed to embed image at path '{full_image_path}': {e}")
                        sheet.cell(row=excel_row, column=2, value="[Image Error]")
                        sheet.cell(row=excel_row, column=2).alignment = Alignment(horizontal='center', vertical='center')
                        image_errors.append(
                            {
                                'Part Number': row_data['PART NUMBER'], 
                                'Part Description': row_data['PART DESCRIPTION'],
                                'Missing File': image_filename_for_row
                            }
                        )
                else:
                    print(f"Warning: Image file not found at '{full_image_path}'. Skipping image insertion.")
                    sheet.cell(row=excel_row, column=2).alignment = Alignment(horizontal='center', vertical='center')
                    image_errors.append(
                        {
                            'Part Number': row_data['PART NUMBER'], 
                            'Part Description': row_data['PART DESCRIPTION'],
                            'Missing File': image_filename_for_row
                        }
                    )
        
        # We don't need a separate sheet for errors in the web app, just a message
        if image_errors:
            error_message = "Some images were not found or could not be embedded."
        else:
            error_message = None


        # --------------------------------------------------------
        # --- NEW DYNAMIC MERGED FOOTER ROWS AFTER BOM DATA ---
        # --------------------------------------------------------
        # sheet.max_row gives the current last row with data
        last_bom_row = sheet.max_row
        target_footer_row = last_bom_row + 3  # Leave 2 rows blank; this is the 3rd row

        footer_font = Font(name='Times New Roman', bold=True, size=11, color="333333")
        footer_alignment = Alignment(horizontal='center', vertical='bottom')
        footer_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid") # Soft grey fill

        # Set height for the footer row
        sheet.row_dimensions[target_footer_row].height = 75

        # Merge Section 1: Columns A to F (1 to 6)
        sheet.merge_cells(start_row=target_footer_row, start_column=1, end_row=target_footer_row, end_column=6)
        cell_left_footer = sheet.cell(row=target_footer_row, column=1, value="PREPARED BY: ____________________")
        cell_left_footer.font = footer_font
        cell_left_footer.alignment = footer_alignment

        for col in range(1, 7):
            c = sheet.cell(row=target_footer_row, column=col)
            c.fill = footer_fill
            c.border = thin_border

        # Merge Section 2: Columns G to N (7 to 14)
        sheet.merge_cells(start_row=target_footer_row, start_column=7, end_row=target_footer_row, end_column=14)
        cell_right_footer = sheet.cell(row=target_footer_row, column=7, value="CHECKED BY: ____________________")
        cell_right_footer.font = footer_font
        cell_right_footer.alignment = footer_alignment

        for col in range(7, 15):
            c = sheet.cell(row=target_footer_row, column=col)
            c.fill = footer_fill
            c.border = thin_border
        # --------------------------------------------------------

        workbook.save(generated_bom_path)
        return generated_bom_path, error_message
    
    except Exception as e:
        return None, str(e)

# --- Flask Routes ---
@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        try:
            user_data = {
                "Customer Name": request.form.get("customer_name"),
                "Work Order No": request.form.get("work_order"),
                "Sales Person": request.form.get("sales_person"),
                "Proposal No": request.form.get("proposal_no"),
                "Type of Lift": request.form.get("lift_type"),
                "Site": request.form.get("site"),
                "Product": request.form.get("product"),
                "Drawing Number": request.form.get("drawing_no"),
                "Date": request.form.get("date"),
                "Fixing Type": request.form.get("fixing_type"),
                "Clear Width (mm)": int(request.form.get("clear_width")),
                "Clear Height (mm)": int(request.form.get("clear_height"))
            }

            panel_description = request.form.get("panel_description")
            
            # --- START MODIFICATION FOR FULL VIEW PANEL ---
            if panel_description == 'Full view panel':
                rect_window_qty = 0 # Force 0 when Full View Panel is selected
                round_window_qty = 0 # Force 0 when Full View Panel is selected
                
                # Capture the new text inputs
                polycarbonate_sheet = request.form.get("polycarbonate_sheet")
                side_profile = request.form.get("side_profile")
                top_profile = request.form.get("top_profile")
                bottom_profile = request.form.get("bottom_profile")
                centre_profile = request.form.get("centre_profile")
            else:
                rect_window_qty = int(request.form.get("rect_window_qty") or 0)
                round_window_qty = int(request.form.get("round_window_qty") or 0)
                
                # Set Full View parts to None/empty if not selected
                polycarbonate_sheet = None
                side_profile = None
                top_profile = None
                bottom_profile = None
                centre_profile = None
            # --- END MODIFICATION FOR FULL VIEW PANEL ---

            spring_size = request.form.get("spring_size")
            spring_qty = int(request.form.get("spring_qty") or 0)
            add_spring_break = bool(request.form.get("add_spring_break"))
            add_cable_break = bool(request.form.get("add_cable_break"))
            add_spring_bumper = bool(request.form.get("add_spring_bumper"))
            branding_option = request.form.get("branding_option")
            push_button_option = request.form.get("push_button_option")
            photocell_option = request.form.get("photocell_option")
            support_frame_option = request.form.get("support_frame_option")
            safety_sensor_option = request.form.get("safety_sensor_option")
            manual_release_option = request.form.get("manual_release_option")
            fascia_width = int(request.form.get("fascia_width") or 0) if request.form.get("fascia_check") else None
            fascia_length = int(request.form.get("fascia_length") or 0) if request.form.get("fascia_check") else None
            selected_handle_desc = request.form.get("handle_desc")
            selected_drum_desc = request.form.get("drum_desc")
            selected_shaft_desc = request.form.get("shaft_desc")
            add_iron_coupler = bool(request.form.get("add_coupler"))
            selected_bracket_size = request.form.get("bracket_size")
            selected_operator_desc = request.form.get("operator_desc")
            selected_cable_wire = request.form.get("cable_wire")
            headroom = int(request.form.get("headroom") or 0)
            
            generated_bom_path, error_message = generate_bom_excel(
                user_data, panel_description, rect_window_qty, round_window_qty, spring_size, spring_qty, 
                add_spring_break, add_cable_break, add_spring_bumper, selected_handle_desc, selected_drum_desc, 
                selected_shaft_desc, add_iron_coupler, selected_bracket_size, selected_operator_desc, 
                headroom, user_data["Type of Lift"], selected_cable_wire, branding_option, push_button_option, 
                photocell_option, user_data["Product"], support_frame_option, safety_sensor_option, 
                manual_release_option, fascia_width, fascia_length,
                polycarbonate_sheet, side_profile, top_profile, bottom_profile, centre_profile # NEW ARGS
            )

            if generated_bom_path:
                return send_file(generated_bom_path, as_attachment=True, download_name='generated_door_bom.xlsx')
            else:
                return f"An error occurred: {error_message}", 500

        except ValueError:
            return "Invalid input. Please ensure all numeric fields are filled correctly.", 400
        except Exception as e:
            return f"An unexpected error occurred: {e}", 500

    # GET request: Render the form
    try:
        cols_map = find_columns(parts_df.columns)
        panel_descriptions = parts_df[parts_df[cols_map['category']].astype(str).str.strip().str.lower() == 'panel'][cols_map['part_desc']].tolist()
        
        # --- START ADDITION: Incorporate 'Full view panel' ---
        if 'Full view panel' not in panel_descriptions:
            panel_descriptions.append('Full view panel')
        # --- END ADDITION ---
            
        handle_descriptions = parts_df[parts_df[cols_map['part_desc']].str.contains('HANDLE', case=False, na=False)][cols_map['part_desc']].tolist()
        operator_descriptions = parts_df[parts_df[cols_map['category']].astype(str).str.strip().str.lower() == 'operator'][cols_map['part_desc']].tolist()
        
        # Add a "No handle" option
        handle_descriptions.insert(0, "No handle")
        operator_descriptions.insert(0, "No Operator")
        
        # Prepare drum options for JavaScript
        drum_options = {
            "LOW LIFT": ["9' DRUM", "12' DRUM", "18' DRUM", "32' DRUM"],
            "HIGH LIFT": ["5-54 DRUM", "120' DRUM", "164' DRUM"],
            "HIGH LIFT SPRING MIDDLE FIXING": ["5-54 DRUM", "120' DRUM", "164' DRUM"],
            "VERTICAL LIFT": ["11' VL DRUM", "18' VL DRUM", "28' VL DRUM"],
            "VERTICAL LIFT SPRING MIDDLE FIXING": ["11' VL DRUM", "18' VL DRUM", "28' VL DRUM"]
        }
        
        return render_template(
            'index.html',
            current_date=dt.today().strftime("%Y-%m-%d"),
            panel_descriptions=panel_descriptions,
            handle_descriptions=handle_descriptions,
            operator_descriptions=operator_descriptions,
            drum_options=json.dumps(drum_options)
        )
    except Exception as e:
        return f"Error loading data for form: {e}", 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', debug=True, port=8080)