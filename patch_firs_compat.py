#!/usr/bin/env python3
"""
GETS-FIRS Compatibility Patch Script
=====================================
Patches the GETS (German Extrazoom Trainset) source files to add proper
cargo sprite support for FIRS (Full Industry Replacement Set) cargoes.

Changes made:
1. Adds missing FIRS cargoes to cargo_allow_refit lists
2. Removes inappropriate cargo_disallow_refit entries for FIRS cargoes
3. Adds missing FIRS labels to cargo_type_in_veh switch blocks
4. Adds missing FIRS labels to recolour switches

Usage: python3 patch_firs_compat.py
  Run from the GETS root directory (where GETS2.pnml is located)
"""

import re
import os
import sys
import shutil
from datetime import datetime

GOODS_DIR = os.path.join("src", "GOODS")
RECOLOUR_FILE = os.path.join("src", "RECOLOUR.pnml")

# ============================================================================
# FIRS Cargo Definitions (from FIRS source / Cargo_Classes.xlsx)
# ============================================================================
# Format: label -> (description, primary_class, visual_type)
# visual_type: 'bulk', 'piece', 'liquid', 'flatbed', 'special'

FIRS_CARGOES = {
    'ACID': ('Acid',           'CC_LIQUID',      'liquid'),
    'ALUM': ('Aluminium',      'CC_PIECE_GOODS', 'flatbed'),
    'BEAN': ('Beans',          'CC_COVERED',     'bulk'),
    'BEER': ('Alcohol',        'CC_PIECE_GOODS', 'piece'),
    'BDMT': ('Building Mat.',  'CC_COVERED',     'piece'),
    'BOOM': ('Explosives',     'CC_PIECE_GOODS', 'piece'),
    'CASS': ('Cassava',        'CC_BULK',        'bulk'),
    'CBLK': ('Carbon Black',   'CC_COVERED',     'bulk'),
    'CHLO': ('Chlorine',       'CC_PIECE_GOODS', 'liquid'),
    'CLAY': ('Clay',           'CC_BULK',        'bulk'),
    'CMNT': ('Cement',         'CC_COVERED',     'bulk'),
    'COAL': ('Coal',           'CC_BULK',        'bulk'),
    'COAT': ('Paints',         'CC_LIQUID',      'liquid'),
    'COKE': ('Coke',           'CC_BULK',        'bulk'),
    'COPR': ('Copper',         'CC_PIECE_GOODS', 'flatbed'),
    'CORE': ('Copper Ore',     'CC_BULK',        'bulk'),
    'CSTI': ('Cast Iron',      'CC_PIECE_GOODS', 'flatbed'),
    'CTAR': ('Coal Tar',       'CC_LIQUID',      'liquid'),
    'ENSP': ('Eng. Supplies',  'CC_PIECE_GOODS', 'piece'),
    'EOIL': ('Edible Oil',     'CC_LIQUID',      'liquid'),
    'FECR': ('Ferrochrome',    'CC_BULK',        'bulk'),
    'FERT': ('Fertiliser',     'CC_COVERED',     'piece'),
    'FICR': ('Fibre Crops',    'CC_COVERED',     'bulk'),
    'FISH': ('Fish',           'CC_REFRIGERATED','piece'),
    'FMSP': ('Farm Supplies',  'CC_PIECE_GOODS', 'piece'),
    'FOOD': ('Food',           'CC_PIECE_GOODS', 'piece'),
    'FRUT': ('Fruit',          'CC_PIECE_GOODS', 'piece'),
    'FRVG': ('Fruit & Veg.',   'CC_PIECE_GOODS', 'bulk'),
    'GLAS': ('Glass',          'CC_PIECE_GOODS', 'flatbed'),
    'GOOD': ('Goods',          'CC_PIECE_GOODS', 'piece'),
    'GRAI': ('Grain',          'CC_COVERED',     'bulk'),
    'GRVL': ('Gravel',         'CC_BULK',        'bulk'),
    'IORE': ('Iron Ore',       'CC_BULK',        'bulk'),
    'IRON': ('Pig Iron',       'CC_PIECE_GOODS', 'flatbed'),
    'JAVA': ('Coffee',         'CC_PIECE_GOODS', 'piece'),
    'KAOL': ('China Clay',     'CC_BULK',        'bulk'),
    'LIME': ('Limestone',      'CC_BULK',        'bulk'),
    'LYE_': ('Lye',            'CC_LIQUID',      'liquid'),
    'METL': ('Metal',          'CC_PIECE_GOODS', 'flatbed'),
    'MILK': ('Milk',           'CC_LIQUID',      'liquid'),
    'MNO2': ('Manganese',      'CC_BULK',        'bulk'),
    'MNSP': ('Mfg. Supplies',  'CC_PIECE_GOODS', 'piece'),
    'NH3_': ('Ammonia',        'CC_PIECE_GOODS', 'liquid'),
    'NICK': ('Nickel',         'CC_BULK',        'bulk'),
    'NITR': ('Nitrates',       'CC_BULK',        'bulk'),
    'NUTS': ('Nuts',           'CC_COVERED',     'piece'),
    'O2__': ('Oxygen',         'CC_PIECE_GOODS', 'liquid'),
    'OLSD': ('Oil Seeds',      'CC_COVERED',     'bulk'),
    'PEAT': ('Peat',           'CC_BULK',        'bulk'),
    'PETR': ('Petrol Fuels',   'CC_LIQUID',      'liquid'),
    'PHOS': ('Phosphate',      'CC_BULK',        'bulk'),
    'PIPE': ('Pipe',           'CC_PIECE_GOODS', 'flatbed'),
    'PLAS': ('Plastics',       'CC_COVERED',     'piece'),
    'PORE': ('Pyrite Ore',     'CC_BULK',        'bulk'),
    'POTA': ('Potash',         'CC_COVERED',     'bulk'),
    'QLME': ('Quicklime',      'CC_BULK',        'bulk'),
    'RCYC': ('Recyclables',    'CC_BULK',        'bulk'),
    'RFPR': ('Chemicals',      'CC_LIQUID',      'liquid'),
    'SALT': ('Salt',           'CC_BULK',        'bulk'),
    'SAND': ('Sand',           'CC_BULK',        'bulk'),
    'SASH': ('Soda Ash',       'CC_BULK',        'bulk'),
    'SCMT': ('Scrap Metal',    'CC_BULK',        'bulk'),
    'SGBT': ('Sugar Beet',     'CC_BULK',        'bulk'),
    'SGCN': ('Sugar Cane',     'CC_BULK',        'bulk'),
    'SLAG': ('Slag',           'CC_BULK',        'bulk'),
    'SOAP': ('Cleaning Agents','CC_LIQUID',      'liquid'),
    'STAL': ('Alloy Steel',    'CC_PIECE_GOODS', 'flatbed'),
    'STCB': ('Carbon Steel',   'CC_PIECE_GOODS', 'flatbed'),
    'STEL': ('Steel',          'CC_PIECE_GOODS', 'flatbed'),
    'STSE': ('Stainless Steel','CC_PIECE_GOODS', 'flatbed'),
    'STSH': ('Steel Sheet',    'CC_PIECE_GOODS', 'flatbed'),
    'STST': ('Steel Strip',    'CC_PIECE_GOODS', 'flatbed'),
    'STWR': ('Steel Wire',     'CC_PIECE_GOODS', 'flatbed'),
    'SUGR': ('Sugar',          'CC_COVERED',     'bulk'),
    'SULP': ('Sulphur',        'CC_BULK',        'bulk'),
    'TYRE': ('Tyres',          'CC_PIECE_GOODS', 'piece'),
    'VBOD': ('Vehicle Bodies', 'CC_PIECE_GOODS', 'flatbed'),
    'VENG': ('Vehicle Engines','CC_PIECE_GOODS', 'piece'),
    'VPTS': ('Vehicle Parts',  'CC_PIECE_GOODS', 'piece'),
    'WDPR': ('Wood Products',  'CC_PIECE_GOODS', 'piece'),
    'WOOD': ('Logs',           'CC_PIECE_GOODS', 'flatbed'),
    'WOOL': ('Wool',           'CC_PIECE_GOODS', 'piece'),
    'ZINC': ('Zinc',           'CC_PIECE_GOODS', 'flatbed'),
}

# ============================================================================
# Wagon Type Definitions - what FIRS cargoes each wagon type should accept
# ============================================================================

# Cargoes for TANK wagons (Kesselwagen, Zacns, Zans, Uerdingen, Topf)
TANK_CARGOES = [
    'ACID', 'BEER', 'CHLO', 'COAT', 'CTAR', 'EOIL', 'LYE_', 'MILK',
    'MOLS', 'NH3_', 'O2__', 'OIL_', 'OILD', 'OILI', 'PETR', 'PLST',
    'RFPR', 'RUBR', 'SOAP', 'SULP', 'WATR', 'DYES', 'FUEL',
]

# Cargoes for COVERED wagons (G-wagons, Hbis, etc.)
COVERED_CARGOES = [
    'ALUM', 'BAKE', 'BATT', 'BDMT', 'BEER', 'BOOM', 'BRCK', 'BUBL',
    'CBLK', 'CERA', 'CERE', 'CIGR', 'CMNT', 'COAT', 'COBL', 'DIAM',
    'DYES', 'ENSP', 'FERT', 'FICR', 'FMSP', 'FOOD', 'FURN', 'FZDR',
    'GLAS', 'GOOD', 'GRAI', 'JAVA', 'MAIL', 'METL', 'MNSP', 'MPTS',
    'NUTS', 'OLSD', 'PAPR', 'PCL_', 'PIPE', 'PLAS', 'POTA', 'SALT',
    'SASH', 'SEED', 'SESP', 'SOAP', 'STAL', 'STCB', 'STSE', 'STSH',
    'STST', 'STWR', 'SUGR', 'TATO', 'TEXT', 'TOYS', 'TYRE', 'VALU',
    'VENG', 'VPTS', 'WDPR', 'WOOL', 'ZINC',
]

# Cargoes for FLAT/STAKE wagons (R-types, Rs, Rns, etc.)
FLAT_CARGOES = [
    'ALUM', 'BDMT', 'BRCK', 'COPR', 'CSTI', 'ENSP', 'FMSP', 'GLAS',
    'GOOD', 'IRON', 'METL', 'MNSP', 'MPTS', 'PAPR', 'PIPE', 'POWR',
    'SESP', 'STAL', 'STCB', 'STEL', 'STSE', 'STSH', 'STST', 'STWR',
    'TYRE', 'VBOD', 'VENG', 'VPTS', 'WDPR', 'WOOD', 'ZINC',
]

# Cargoes for OPEN wagons (Eanos, OM-types, O-types)
# These use cargo class fallback so explicit allow is mainly for overrides
OPEN_EXTRA_ALLOW = [
    'BDMT', 'FRUT', 'FRVG', 'SCMT', 'TWOD', 'WDPR', 'WOOD',
]

# Cargoes for HOPPER wagons (Fals, Fads, Tals, Tads, K-types)
HOPPER_CARGOES = [
    'AORE', 'CASS', 'CBLK', 'CLAY', 'CMNT', 'COAL', 'COKE', 'CORE',
    'FECR', 'GRVL', 'IORE', 'KAOL', 'LIME', 'MNO2', 'NICK', 'NITR',
    'NKOR', 'PEAT', 'PHOS', 'PORE', 'POTA', 'QLME', 'RCYC', 'SALT',
    'SAND', 'SASH', 'SCMT', 'SGBT', 'SLAG', 'SULP', 'TOFF', 'URAN',
]

# Cargoes for COIL wagons (Rmms, Sahimms, Shimmns, Shimmnstu)
COIL_CARGOES = [
    'ALUM', 'COPR', 'CSTI', 'IRON', 'METL', 'STAL', 'STCB', 'STEL',
    'STSE', 'STSH', 'STST', 'STWR', 'ZINC',
]

# Cargoes for CONTAINER wagons (SGGMRS, LGJS, BT)
CONTAINER_CARGOES = [
    'ALUM', 'BDMT', 'BEER', 'BOOM', 'CBLK', 'ENSP', 'EOIL', 'FERT',
    'FICR', 'FISH', 'FMSP', 'FOOD', 'FRUT', 'FRVG', 'GLAS', 'GOOD',
    'JAVA', 'MAIL', 'METL', 'MILK', 'MNSP', 'MPTS', 'NUTS', 'PAPR',
    'PIPE', 'PLAS', 'POWR', 'SESP', 'SOAP', 'STAL', 'STCB', 'STEL',
    'STSE', 'STSH', 'STST', 'STWR', 'TEXT', 'TYRE', 'VBOD', 'VENG',
    'VPTS', 'WDPR', 'WOOD', 'ZINC',
]

# ============================================================================
# Wagon classification by file name pattern
# ============================================================================
def classify_wagon_file(filename):
    """Classify a wagon file into a category based on its name."""
    name = filename.upper()

    # Tank wagons
    if any(x in name for x in ['KESSEL', 'ZACNS', 'ZANS', 'UERDINGEN', 'TOPF']):
        return 'tank'

    # Coal tar wagons (special liquid)
    if 'COALTAR' in name:
        return 'coaltar'

    # Covered wagons
    if any(x in name for x in ['G_02', 'G_10', 'G_20', 'GL_11', 'GBS_', 'GMHS',
                                 'GH_05', 'HBIS', 'HBILL', 'HABBIINS', 'LEIG',
                                 'GGKHS']):
        return 'covered'

    # Refrigerated wagons
    if any(x in name for x in ['KW_BERLIN', 'GKH_BERLIN', 'GHK_BERLIN',
                                 'GKHS_BERLIN', 'THS_42', 'TEHS_50']):
        return 'reefer'

    # Hopper/self-discharge wagons
    if any(x in name for x in ['FAD', 'FALS', 'TAD', 'TALS', 'KKT_', 'K_ELBERFELD',
                                 'K15_', 'K_WUPPERTAL', 'OTW_MAINZ', 'OTM_MAINZ',
                                 'OOT_OLDENBURG', 'ORK_KARL',
                                 'OMMI_51', 'O_SCHWERIN', 'O_NUERNBERG',
                                 'O_LUDWIGSHAFEN_1909']):
        return 'hopper'

    # Open wagons
    if any(x in name for x in ['EANOS', 'EAOS', 'OCW_', 'OC_MUENSTER',
                                 'OM_LUDWIGSHAFEN.', 'OM_BRESLAU', 'OM_KOENIGSBERG',
                                 'OMMRU', 'OMMU', 'OMM_55']):
        return 'open'

    # Flat/stake wagons
    if any(x in name for x in ['RS_680', 'RS_683', 'RS_685', 'RST_683',
                                 'RW_STUTT', 'R_STUTT', 'R10_STUTT', 'R20_STUTT',
                                 'RS_STUTT', 'RMM_ULM', 'RLMMS', 'RNSZ_643',
                                 'RILNS', 'SNPS_719', 'SSK_', 'SSLA_', 'SSML_',
                                 'KIJLS', 'LAAIJRS', 'LAAPS']):
        return 'flat'

    # Coil wagons
    if any(x in name for x in ['RMMS_661', 'SAHIMMS', 'SAHS_711',
                                 'SHIMMNS', 'SHIMMNSTU', 'SLPSU']):
        return 'coil'

    # Timber wagons
    if any(x in name for x in ['H02_REGENSBURG', 'H10_REGENSBURG']):
        return 'timber'

    # Container wagons
    if any(x in name for x in ['SGGMRS', 'LGJS', 'CONT', 'BT_10', 'BTMS', 'BTMMS']):
        return 'container'

    # Pfanne (torpedo) wagons - keep as-is
    if 'PFANNE' in name:
        return 'torpedo'

    # Livestock wagons - keep as-is
    if any(x in name for x in ['VH_ALTONA', 'VH04', 'VH14', 'V23_ALTONA', 'VLMMS']):
        return 'livestock'

    # PWG (baggage) wagons - keep as-is
    if 'PWG' in name:
        return 'baggage'

    # Special
    if 'RMMSO' in name:
        return 'special'
    if 'STAKE_LOAD' in name:
        return 'flat'
    if 'BR_16T' in name:
        return 'hopper'

    return 'unknown'

# ============================================================================
# Cargo mappings for cargo_type_in_veh switches
# Maps FIRS cargo labels to appropriate visual types for each wagon category
# ============================================================================

# For OPEN wagons (Eanos-style with loadstack): cargo -> loadstack type
OPEN_CARGO_LOADSTACK = {
    # Barren (flat metal sheets/plates)
    'STEL': 'Barren', 'STAL': 'Barren', 'STST': 'Barren', 'STSH': 'Barren',
    'STSE': 'Barren', 'ALUM': 'Barren', 'IRON': 'Barren', 'CSTI': 'Barren',

    # Rohr (pipes/tubes/wire)
    'METL': 'Rohr', 'ZINC': 'Rohr', 'STCB': 'Rohr', 'STWR': 'Rohr',
    'CSTI': 'Rohr', 'PIPE': 'Rohr',

    # COPR (copper coils)
    'COPR': 'COPR',

    # Box (boxed/packaged goods)
    'ENSP': 'Box', 'FMSP': 'Box', 'MNSP': 'Box', 'POWR': 'Box',
    'VPTS': 'Box', 'MPTS': 'Box', 'GOOD': 'Box', 'PAPR': 'Box',
    'TYRE': 'Box', 'WOOL': 'Box', 'TEXT': 'Box', 'SEED': 'Box',
    'FERT': 'Box', 'GLAS': 'Box', 'BRCK': 'Box', 'BOOM': 'Box',
    'VENG': 'Box', 'VBOD': 'Box', 'PLAS': 'Box', 'SESP': 'Box',
    'FOOD': 'Box', 'NUTS': 'Box',

    # Bulk (open bulk material)
    'QLME': 'Bulk', 'MNO2': 'Bulk', 'SCMT': 'Bulk', 'RCYC': 'Bulk',
    'SLAG': 'Bulk', 'PEAT': 'Bulk',

    # Bulk_covered (agricultural/organic bulk)
    'FRVG': 'Bulk_covered', 'TATO': 'Bulk_covered', 'FRUT': 'Bulk_covered',
    'CERE': 'Bulk_covered', 'FICR': 'Bulk_covered', 'OLSD': 'Bulk_covered',
    'BEAN': 'Bulk_covered', 'SGBT': 'Bulk_covered', 'CASS': 'Bulk_covered',

    # Timber (planks/processed wood)
    'BDMT': 'Timber', 'WDPR': 'Timber',

    # Wood (logs)
    'WOOD': 'Wood',
}

# For FLAT wagons (Rs-style): cargo -> loadstack type
FLAT_CARGO_LOADSTACK = {
    # Barren (flat metal)
    'STEL': 'Barren', 'STAL': 'Barren', 'STST': 'Barren', 'STSH': 'Barren',
    'STSE': 'Barren', 'ALUM': 'Barren', 'IRON': 'Barren', 'CSTI': 'Barren',

    # Rohr (pipes/tubes)
    'METL': 'Rohr', 'ZINC': 'Rohr', 'PIPE': 'Rohr', 'STCB': 'Rohr',
    'STWR': 'Rohr',

    # COPR (copper coils)
    'COPR': 'COPR',

    # Box (packaged goods)
    'ENSP': 'Box', 'FMSP': 'Box', 'MNSP': 'Box', 'POWR': 'Box',
    'VPTS': 'Box', 'MPTS': 'Box', 'GOOD': 'Box', 'PAPR': 'Box',
    'TYRE': 'Box', 'GLAS': 'Box', 'BRCK': 'Box', 'BOOM': 'Box',
    'VENG': 'Box', 'VBOD': 'Box', 'SESP': 'Box',

    # Timber
    'BDMT': 'Timber', 'WDPR': 'Timber',

    # Wood (logs)
    'WOOD': 'Wood',
}


# ============================================================================
# Patch Functions
# ============================================================================

def patch_cargo_allow_refit(content, filename, wtype):
    """Add missing FIRS cargoes to cargo_allow_refit lists."""

    target_cargoes = {
        'tank': TANK_CARGOES,
        'covered': COVERED_CARGOES,
        'flat': FLAT_CARGOES,
        'open': OPEN_EXTRA_ALLOW,
        'hopper': HOPPER_CARGOES,
        'coil': COIL_CARGOES,
        'container': CONTAINER_CARGOES,
    }.get(wtype)

    if not target_cargoes:
        return content, 0

    changes = 0

    def replace_allow_refit(match):
        nonlocal changes
        original_list = match.group(1)
        existing = set(re.findall(r'[A-Z][A-Z0-9_]{3}', original_list))
        new_cargoes = set(target_cargoes) - existing

        if not new_cargoes:
            return match.group(0)

        all_cargoes = sorted(existing | new_cargoes)
        new_list = ', '.join(all_cargoes)
        changes += 1
        return f'cargo_allow_refit: [{new_list}, ]'

    content = re.sub(
        r'cargo_allow_refit\s*:\s*\[([^\]]+)\]',
        replace_allow_refit,
        content
    )

    return content, changes


def patch_cargo_disallow_refit(content, filename, wtype):
    """Remove FIRS cargoes from cargo_disallow_refit where they should be allowed."""

    # Define which cargoes to remove from disallow lists per wagon type
    remove_from_disallow = {
        'open': ['SCMT', 'IRON', 'BOOM'],  # Scrap, pig iron, explosives should be allowed in open wagons
        'flat': ['IRON', 'CSTI', 'VBOD'],  # Pig iron, cast iron, vehicle bodies on flat wagons
        'hopper': ['PEAT', 'SCMT', 'CBLK', 'BEAN', 'SUGR', 'SGBT', 'SGCN'],  # More bulk cargoes in hoppers
        'coil': [],  # Coil wagons are specialized, don't change disallow
        'covered': ['SUGR'],  # Sugar should be allowed in covered wagons
        'tank': ['CTAR', 'EOIL', 'MILK'],  # Additional liquids for tanks
    }.get(wtype, [])

    if not remove_from_disallow:
        return content, 0

    changes = 0

    def replace_disallow_refit(match):
        nonlocal changes
        original_list = match.group(1)
        existing = re.findall(r'[A-Z][A-Z0-9_]{3}', original_list)
        new_list = [c for c in existing if c not in remove_from_disallow]

        if len(new_list) == len(existing):
            return match.group(0)

        changes += 1
        if new_list:
            return f'cargo_disallow_refit: [{", ".join(new_list)}, ]'
        else:
            return f'cargo_disallow_refit: []'

    content = re.sub(
        r'cargo_disallow_refit\s*:\s*\[([^\]]+)\]',
        replace_disallow_refit,
        content
    )

    return content, changes


def patch_cargo_type_switch(content, filename, wtype):
    """Add missing FIRS cargo labels to cargo_type_in_veh switch blocks."""

    if wtype not in ('open', 'flat'):
        return content, 0

    cargo_loadstack = OPEN_CARGO_LOADSTACK if wtype == 'open' else FLAT_CARGO_LOADSTACK

    changes = 0

    def add_missing_labels(match):
        nonlocal changes
        switch_block = match.group(0)
        switch_name = match.group(1)  # e.g., "Eanos"

        # Extract existing cargo labels and their target switches
        existing_labels = set(re.findall(r'\b([A-Z][A-Z0-9_]{3}):\s*return', switch_block))

        # Find what loadstack switches ACTUALLY EXIST by checking the full file content
        # Look for switch definitions like "switch_loadstack_<name>_<type>"
        available_types = set()
        for ltype in ['Barren', 'Box', 'Bulk', 'Bulk_covered', 'Rohr', 'Timber', 'Wood', 'COPR']:
            switch_ref = f'switch_loadstack_{switch_name}_{ltype}'
            # Check if this switch is actually defined in the file (as a switch definition)
            # OR referenced from existing entries in this switch block
            if switch_ref in content:
                available_types.add(ltype)

        if not available_types:
            return switch_block

        # Build new entries for missing cargoes (only for available loadstack types)
        new_entries = []
        for label, ltype in sorted(cargo_loadstack.items()):
            if label not in existing_labels and ltype in available_types:
                new_entries.append(f'\t\t\t{label}: return switch_loadstack_{switch_name}_{ltype};')

        if not new_entries:
            return switch_block

        # Insert new entries before the default fallback
        lines = switch_block.split('\n')
        insert_pos = len(lines) - 1
        for i in range(len(lines) - 1, -1, -1):
            if re.search(r'[A-Z]{4}:\s*return', lines[i]):
                insert_pos = i + 1
                break

        new_lines = ['\n\t\t\t// FIRS compatibility additions']
        new_lines.extend(new_entries)

        lines = lines[:insert_pos] + new_lines + lines[insert_pos:]
        changes += 1
        return '\n'.join(lines)

    # Match switch blocks that check cargo_type_in_veh
    content = re.sub(
        r'switch\s*\(\s*FEAT_TRAINS\s*,\s*SELF\s*,\s*switch_(\w+?)_cargo_type\s*,\s*cargo_type_in_veh\s*\)\s*\{[^}]+\}',
        add_missing_labels,
        content,
        flags=re.DOTALL
    )

    return content, changes


def patch_recolour_switches(filepath):
    """Add missing FIRS cargo labels to the recolour switch blocks."""

    with open(filepath) as f:
        content = f.read()

    changes = 0

    # === Patch switch_bulk_recolour ===
    # Add missing FIRS bulk cargoes
    bulk_additions = {
        # Cargoes missing from switch_bulk_recolour with their recolour index
        'CBLK': '+13',    # Carbon black → coal colour
        'NKOR': '+6',     # Nickel ore → copper ore colour
        'TATO': '+16',    # Potatoes → sugar beet colour (already there but confirm)
        'IRON': '+2',     # Pig Iron → iron ore colour (as bulk fallback)
    }

    # Find the end of switch_bulk_recolour (before the fallback line)
    bulk_switch_pattern = r'(switch\s*\(\s*FEAT_TRAINS\s*,\s*SELF\s*,\s*switch_bulk_recolour\s*,\s*cargo_type_in_veh\s*\)\s*\{)'
    match = re.search(bulk_switch_pattern, content)
    if match:
        # Find existing labels in the switch
        bulk_block_start = match.start()
        bulk_block_end = content.index('}', content.index('//FALLBACK', bulk_block_start))
        bulk_block = content[bulk_block_start:bulk_block_end]

        existing_bulk = set(re.findall(r'\b([A-Z][A-Z0-9_]{3}):', bulk_block))

        new_bulk_entries = []
        for label, idx in sorted(bulk_additions.items()):
            if label not in existing_bulk:
                new_bulk_entries.append(f'\t{label}: return recolour_bulk {idx};')
                changes += 1

        if new_bulk_entries:
            insert_marker = '//FALLBACK BLUE'
            insert_text = '\n//FIRS additions\n' + '\n'.join(new_bulk_entries) + '\n\n'
            content = content.replace(insert_marker, insert_text + insert_marker, 1)

    # === Patch switch_piece_recolour ===
    piece_additions = {
        'ALUM': '+3',     # Aluminium → bluish grey (similar to steel)
        'CSTI': '+7',     # Cast iron → reddish brown
        'VBOD': '+2',     # Vehicle bodies → dark grey
        'VENG': '',        # Vehicle engines → mid grey (default)
        'PLAS': '+5',     # Plastics → light blue
        'BOOM': '+6',     # Explosives → light green
        'FOOD': '+9',     # Food → cream
        'NUTS': '+9',     # Nuts → cream
        'JAVA': '+8',     # Coffee → wood brown
        'SUGR': '+1',     # Sugar → light grey
    }

    piece_switch_pattern = r'(switch\s*\(\s*FEAT_TRAINS\s*,\s*SELF\s*,\s*switch_piece_recolour\s*,\s*cargo_type_in_veh\s*\)\s*\{)'
    match = re.search(piece_switch_pattern, content)
    if match:
        piece_block_start = match.start()
        # Find the closing brace after FAKE BULK section
        piece_end_search = content.find('KAOL:', piece_block_start)
        if piece_end_search > 0:
            piece_block_end = content.index('}', piece_end_search)
            piece_block = content[piece_block_start:piece_block_end]

            existing_piece = set(re.findall(r'\b([A-Z][A-Z0-9_]{3}):', piece_block))

            new_piece_entries = []
            for label, idx in sorted(piece_additions.items()):
                if label not in existing_piece:
                    if idx:
                        new_piece_entries.append(f'\t{label}: return recolour_piece {idx};')
                    else:
                        new_piece_entries.append(f'\t{label}: return recolour_piece ;')
                    changes += 1

            if new_piece_entries:
                # Insert before the FAKE BULK section
                insert_marker = '//FAKE BULK'
                insert_text = '\n//FIRS additions\n' + '\n'.join(new_piece_entries) + '\n\n'
                content = content.replace(insert_marker, insert_text + insert_marker, 1)

    with open(filepath, 'w') as f:
        f.write(content)

    return changes


# ============================================================================
# Main Patching Logic
# ============================================================================

def main():
    if not os.path.exists(GOODS_DIR):
        print("ERROR: Must be run from the GETS root directory (where src/GOODS exists)")
        sys.exit(1)

    # Create backup
    backup_dir = f"backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    print(f"Creating backup in {backup_dir}/...")
    shutil.copytree("src", os.path.join(backup_dir, "src"))

    total_changes = 0
    files_changed = 0

    # Patch wagon files
    print("\n=== Patching wagon files ===")
    for fname in sorted(os.listdir(GOODS_DIR)):
        if not fname.endswith('.pnml'):
            continue

        filepath = os.path.join(GOODS_DIR, fname)
        wtype = classify_wagon_file(fname)

        with open(filepath) as f:
            original = f.read()

        content = original
        file_changes = 0

        # Skip special wagon types that shouldn't be modified
        if wtype in ('torpedo', 'livestock', 'baggage', 'coaltar', 'special', 'unknown', 'timber'):
            continue

        # Patch cargo_allow_refit
        content, c = patch_cargo_allow_refit(content, fname, wtype)
        file_changes += c

        # Patch cargo_disallow_refit
        content, c = patch_cargo_disallow_refit(content, fname, wtype)
        file_changes += c

        # Patch cargo_type_in_veh switches
        content, c = patch_cargo_type_switch(content, fname, wtype)
        file_changes += c

        if content != original:
            with open(filepath, 'w') as f:
                f.write(content)
            print(f"  [{wtype:10s}] {fname}: {file_changes} changes")
            files_changed += 1
            total_changes += file_changes

    # Patch recolour switches
    print("\n=== Patching recolour switches ===")
    c = patch_recolour_switches(RECOLOUR_FILE)
    if c > 0:
        print(f"  RECOLOUR.pnml: {c} changes")
        total_changes += c
        files_changed += 1

    print(f"\n=== Summary ===")
    print(f"Files changed: {files_changed}")
    print(f"Total changes: {total_changes}")
    print(f"Backup saved to: {backup_dir}/")
    print(f"\nTo build, run:")
    print(f"  python nml_patcher.py -f \"GETS2.pnml\" -o \"GETS2.nml\"")
    print(f"  nmlc GETS2.nml -o gets_firs_compat.grf")


if __name__ == '__main__':
    main()
