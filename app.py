import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests
import datetime
import time      
import re
import base64
import json
import zlib
import uuid
import zipfile
import threading
import concurrent.futures
import html as html_lib
from io import StringIO, BytesIO

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_MARKER_STYLE
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.oxml.ns import qn
    HAS_PPTX_GEN = True
except ImportError:
    HAS_PPTX_GEN = False

try:
    import openpyxl
    from openpyxl.styles import Font as XlFont, PatternFill as XlPatternFill, Alignment as XlAlignment, Border as XlBorder, Side as XlSide
    from openpyxl.utils import get_column_letter as xl_get_col_letter
    from openpyxl.worksheet.datavalidation import DataValidation as XlDataValidation
    from openpyxl.formatting.rule import CellIsRule as XlCellIsRule
    from openpyxl.chart import BarChart as XlBarChart, Reference as XlReference
    HAS_OPENPYXL_GEN = True
except ImportError:
    HAS_OPENPYXL_GEN = False

# =========================================================================
# 0. 內建雙範本資料庫 (純文字結構，無須 zlib/base64，穩定不損毀)
# =========================================================================
BASE_TSV15_STEPS = [
    ('1', 'ME', 'Wafer Check (TSMC 8")', 'OM', '', 'Chipping', '育德', '', '', '', ''),
    ('2', 'LIT', 'Wafer Surface Clean', 'SE-009-02', 'No.1(30s)', '', '博任/冠臻', '', '', '', ''),
    ('3', 'ME', 'Wafer Check', 'OM', '', 'Surface PA', '博任/冠臻', '', '', '', ''),
    ('4', 'PVD', 'Ti/Cu seedlayer 100/500nm', 'SE-003', '153.Ti_1000_Cu_5000', '', '博任/冠臻', 'Q-Time', '', '', ''),
    ('5', 'LIT', 'Litho. AZ4620 10μm (EBR)', 'SE-009-01', '', '', '博任/冠臻', 'Q-Time', '', '', ''),
    ('6', 'LIT', 'Litho. Dose:', 'SE-035', '450 mJ/cm2', '', '博任/冠臻', 'Q-Time', '', '', ''),
    ('7', 'LIT', 'Litho. Develop ', 'SE-009-02', 'No.19', '', '博任/冠臻', 'Q-Time', '', '', ''),
    ('8', 'ME', 'Wafer Check', 'OM', '', 'Defect', '博任/冠臻', 'Q-Time', '', '', ''),
    ('9', 'ME', 'PR Thickness Measurement', 'SE-023', '', 'PR height: >10um', '博任/冠臻', 'Q-Time', '', '', ''),
    ('10', 'ECP', 'SnAg ECP 7μm', 'SE-047', 'Ref.:0.05A_380s_5.2um', '', '淵富', 'Q-Time', '', '', ''),
    ('11', 'ME', 'Depth by 3DOM ', 'SE-023', '', '', '淵富', '', '', '', ''),
    ('12', 'LIT', 'PR strip', 'SE-023', 'Acetone with ultrasonic 30s', '', '博任/冠臻', '', '', '', ''),
    ('13', 'ETC', 'O2 Descum', 'SE-037', 'O2 Descum-20C', 'Descum Time Record', '東璟', '', '', '', ''),
    ('14', 'ME', 'Wafer Check', 'OM', '', 'Residue Check', '東璟', '', '', '', ''),
    ('15', 'WET', 'Seedlayer Etch', 'SE-034', '', '', '育德', '', '', '', ''),
    ('16', 'ME', 'Surface R by Multimeter', 'Muti-meter', '', 'Open', '育德', '', '', '', ''),
    ('17', 'ME', 'Depth Measurement', 'SE-023', '', 'Sn bump height\n(Criteria: 7±2μm)', '育德', '', '', '', ''),
    ('18', 'ME', 'Wafer Check', 'OM', '', '', '育德', '', '', '', ''),
    ('19', 'LIT', 'Adhesive coating on Wafer (305)', 'SE-009-01', 'Temporary Bond coating_8inch', '', '博任/冠臻', '', '', '', ''),
    ('20', 'ME', 'Thickness Measurement', 'TSV OM', 'Thick_TB', '5pts Record\n(Criteria: 26±4μm)', '博任/冠臻', '', '26', '30', '22'),
    ('21', 'LIT', 'Glass wafer with Blue Tape', 'Film Laminator', '', '', '博任/冠臻', '', '', '', ''),
    ('22', 'LIT', 'Debond layer on Glass (701)', 'SE-009-01', 'Temporary Bond coating for laser debond_8inch', '', '博任/冠臻', '', '', '', ''),
    ('23', 'ME', 'Glass Wafer Check', 'OM', '', 'Defect', '博任/冠臻', '', '', '', ''),
    ('24', 'LIT', 'Glass Wafer De-tape', 'Film Laminator', '', '', '博任/冠臻', '', '', '', ''),
    ('25', 'LIT', '701 Baking 220C (15min)', 'SE-009-01', 'HP3_8inch_220C_15min', '', '博任/冠臻', '', '', '', ''),
    ('26', 'ME', 'Wafer Check', 'OM', '', 'Surface PA', '博任/冠臻', '', '', '', ''),
    ('27', 'Package', 'W2W Temporary Bond', 'SE-025', '305-30(6inch)(8000N)(No flag)', '', '淵富', '', '', '', ''),
    ('28', 'ME', 'Wafer Check', 'OM', '', 'W2W Alignment', '淵富', '', '', '', ''),
    ('29', 'Package', 'Grinding to 1000μm', 'SE-041', '', '', '育德', '', '', '', ''),
    ('30', 'Package', 'Edge Trim (X:500μm/Y:50μm)', 'SE-038', '', '', '來福', '', '', '', ''),
    ('31', 'ME', 'Wafer Check', 'OM', '', 'Chipping', '來福', '', '', '', ''),
    ('32', 'ME', 'Height Difference Measurement', 'SE-044', '', 'Edge X:500/Y:50μm', '來福', '', '50', '60', '40'),
    ('33', 'Package', 'Grinding to 50um', 'SE-041', '', 'TTV', '育德', '', '', '', ''),
    ('34', 'ME', 'Wafer Check', 'SE-023', '', 'Chipping', '育德', '', '', '', ''),
    ('35', 'CMP', 'Si CMP', 'SE-039', '', '', '育德', '', '', '', ''),
    ('36', 'ME', 'Wafer Check', 'OM', '', 'Chipping', '育德', '', '', '', ''),
    ('37', 'CVD', 'Surface Oxide CVD', 'SE-042', 'SiO2 1.2um Without Clamp', '', '彥希/盛元', '', '', '', ''),
    ('38', 'ME', 'Oxide Thickness Measurement', 'TSV OM', 'Thick_SiO2 on Si', '5pts Record\n(Criteria: 1.2±0.4μm)', '彥希/盛元', '', '12000', '16000', '8000'),
    ('39', 'ME', 'Stress Record', 'FSM', '', 'Record Only', '東璟', '', '', '', ''),
    ('40', 'LIT', 'Litho.  AZ4620 6um (no EBR)', 'SE-009-01', 'AZ4620 6um no EBR', '', '博任/冠臻', '', '', '', ''),
    ('41', 'LIT', 'Litho. Dose:  350  mJ/cm2', 'SE-035\nLot4 Mask', 'Lot4-PR 6um for BacksideTSV', '', '博任/冠臻', '', '', '', ''),
    ('42', 'LIT', 'Litho. Develop ', 'SE-009-02', 'No.12', '', '博任/冠臻', '', '', '', ''),
    ('43', 'ME', 'Wafer Check', 'OM', '', 'Surface Defect Record', '博任/冠臻', '', '', '', ''),
    ('44', 'LIT', 'Hardbake', 'SE-009-01', 'HP2_8 inch_110C-2min', '', '博任/冠臻', '', '', '', ''),
    ('45', 'ME', 'CD Width Measurement', 'TSV OM', 'CD_50X', 'CD Width\n(Criteria: 40±4μm)', '博任/冠臻', '', '40', '44', '36'),
    ('46', 'ME', 'PR Thickness Measurement', 'TSV OM', 'Thick_PR on SiO2', 'Thickness\n(Criteria: 6.0±0.5μm)', '東璟', '', '6', '6.5', '5.5'),
    ('47', 'ETC', 'Surface Oxide Dry Etch', 'SE-037', 'SiO2 Etch-TSVET1-SoG', 'Etch Time Record', '東璟', '', '', '', ''),
    ('48', 'ME', 'Surface Oxide AEI', 'TSV OM', 'Check_Surface Oxide_TSVET1', 'Oxide Remain\n(Criteria: < 10nm)', '東璟', '', '0', '10', '-1'),
    ('49', 'ME', 'Wafer Check', 'OM', '', 'Surface Defect Record', '東璟', '', '', '', ''),
    ('50', 'ETC', 'Bosch Si etch ', 'SE-036', 'SOG_EPD LOW', 'Loop Record', '祐名', '', '120', '135', '105'),
    ('51', 'ME', 'Si Etch check', 'OM', '', 'Clear/See through', '祐名', '', '', '', ''),
    ('52', 'ETC', 'tsmc Bottom Oxide Etch', 'SE-037', 'SiO2 Etch-TSVET2-SoG', '', '東璟', '', '', '', ''),
    ('53', 'ME', 'Bottom Oxide AEI', 'TSV OM', 'Check_Bottom Oxide_TSVET2', 'Bottom Oxide Remain\n(Criteria: < 10nm)', '東璟', '', '0', '10', '-1'),
    ('54', 'LIT', 'PR strip', 'SE-014', 'Acetone/Remover', '', '博任/冠臻', '', '', '', ''),
    ('55', 'ME', 'Wafer Check', 'OM', '', 'Chipping', '博任/冠臻', '', '', '', ''),
    ('56', 'ETC', 'O2 Descum', 'SE-037', 'O2 Descum-20C-SoG', 'Descum Time Record', '東璟', '', '', '', ''),
    ('57', 'ME', 'Oxide Thickness Measurement', 'TSV OM', 'Thick_SiO2 on Si', '5pts Record', '東璟', '', '12000', '16000', '8000'),
    ('58', 'CVD', 'Liner Oxide CVD', 'SE-042', 'SiO2 1.2um Without Clamp', '', '彥希/盛元', '', '', '', ''),
    ('59', 'ME', 'Oxide Thickness Measurement', 'TSV OM', 'Thick_SiO2 on Si', '5pts Record', '東璟', '', '22000', '26000', '18000'),
    ('60', 'ME', 'Wafer Check', 'OM', '', 'TSV cracking/Chipping', '東璟', '', '', '', ''),
    ('61', 'ETC', 'TSRI Bottom Oxide Etch', 'SE-037', 'SiO2 Etch-TSVET3-SoG\n(In-situ Argon Treatment)', 'Etch Time Record', '東璟', 'Q-Time', '', '', ''),
    ('62', 'ME', 'Bottom Oxide Check', 'TSV OM', '', 'Bottom Bright', '東璟', 'Q-Time', '', '', ''),
    ('63', 'ME', 'Oxide Thickness Measurement', 'TSV OM', 'Thick_SiO2 on Si', '5pts Record', '東璟', 'Q-Time', '13000', '16000', '10000'),
    ('64', 'PVD', 'Ti/Cu Seedlayer 100/1000nm', 'SE-003', '153.Ti_1000_Cu_5000 + 15.Cu_5000', '', '淵富', 'Q-Time', '', '', ''),
    ('65', 'ETC', 'O2 Descum', 'SE-037', 'O2 Descum-20C-SoG', 'Descum Time Record', '東璟', 'Q-Time', '', '', ''),
    ('66', 'ECP', 'TSV Cu Plating (50μm)', 'SE-048', '', 'Plating Time Record', '淵富', 'Q-Time', '', '', ''),
    ('67', 'CMP', 'Cu CMP', 'SE-039', 'Cu hdf 570s ep (M/P)\nCu hdf+120s+120s (O/P)', '', '育德', '', '', '', ''),
    ('68', 'ME', '4pp measurement (Sheet R)', 'SE-005', '8" ECD Ti/Cu', 'Sheet R\n(Cu>2um)', '育德', '', '', '', ''),
    ('69', 'LIT', 'Litho. RDL AZ1520 2μm (no EBR)', 'SE-009-01', 'No.5', '', '博任/冠臻', '', '', '', ''),
    ('70', 'LIT', 'Litho. Dose: mJ/cm2', 'SE-035\nC4 Mask', '', '', '博任/冠臻', '', '', '', ''),
    ('71', 'LIT', 'Litho. Develop', 'SE-009-02', '', '', '博任/冠臻', '', '', '', ''),
    ('72', 'ME', 'Wafer Check', 'SE-023', '', 'PR height', '博任/冠臻', '', '', '', ''),
    ('73', 'WET', 'Ti/Cu Etch', 'SE-034', '', '', '育德', '', '', '', ''),
    ('74', 'ME', 'Ti/Cu Etch check', 'Muti-meter', '', 'Open/Short', '育德', '', '', '', ''),
    ('75', 'LIT', 'PR strip', 'SE-014', 'Acetone/Remover', '', '博任/冠臻', '', '', '', ''),
    ('76', 'ETC', 'O2 Descum', 'SE-037', 'O2 Descum-20C-SoG', 'Descum Time Record', '東璟', '', '', '', ''),
    ('77', 'ME', 'Wafer Check', 'OM', '', 'Residue Check', '東璟', '', '', '', ''),
    ('78', 'CVD', 'Cu Pad Cover Oxide CVD (4μm)', 'SE-042', 'Job-SiO2_4um', '', '彥希/盛元', '', '', '', ''),
    ('79', 'ME', 'Oxide Thickness Measurement', 'TSV OM', 'Thick_SiO2 on TICU', '5pts Record', '東璟', '', '', '', ''),
    ('80', 'CMP', 'SiO2 CMP (1μm)', 'SE-039', '', '', '育德', '', '', '', ''),
    ('81', 'ME', 'Oxide Thickness Measurement', 'TSV OM', 'Thick_SiO2 on TICU', '5pts Record', '東璟', '', '', '', ''),
    ('82', 'ME', 'Wafer Check', 'SE-023', '', 'Surface Defect Record', '育德', '', '', '', ''),
    ('83', 'LIT', 'Litho. RDL AZ4620 6μm (no EBR)', 'SE-009-01', '', '', '博任/冠臻', '', '', '', ''),
    ('84', 'LIT', 'Litho. Dose: mJ/cm2', 'SE-035\nLot4 Mask', '', '', '博任/冠臻', '', '', '', ''),
    ('85', 'LIT', 'Litho. Develop', 'SE-009-02', 'No.12', '', '博任/冠臻', '', '', '', ''),
    ('86', 'ME', 'Wafer Check', 'SE-023', '', 'Surface Defect Record\nPR height', '博任/冠臻', '', '', '', ''),
    ('87', 'ETC', 'Oxide Etch', 'SE-037', 'SiO2 Etch-TSVRDL-SoG', 'Etch Time Record', '東璟', '', '', '', ''),
    ('88', 'ME', 'Oxide Thickness Check', 'TSV OM', '', 'Bottom Bright', '東璟', '', '', '', ''),
    ('89', 'LIT', 'PR strip', 'SE-014', 'Acetone/Remover', '', '博任/冠臻', '', '', '', ''),
    ('90', 'ETC', 'O2 Descum', 'SE-037', 'O2 Descum-20C-SoG', 'Descum Time', '東璟', '', '', '', ''),
    ('91', 'ME', 'Wafer Check', 'TSV OM', 'Thick_SiO2 on TICU', 'Residue Check\n5pts Record', '東璟', '', '', '', ''),
    ('92', 'ME', 'Cu TSV open/short testing', 'Muti-meter', '', 'Open/Short', '育德', '', '', '', ''),
    ('93', 'WET', 'Dilute Cu etchant dip', 'SE-034', '', '', '育德', 'Q-Time', '', '', ''),
    ('94', 'PVD', 'Ti/Cu seedlayer 100/500nm', 'SE-003', '153.Ti_1000_Cu_5000', '', '淵富', 'Q-Time', '', '', ''),
    ('95', 'LIT', 'Litho. JSR thickness75μm+/-5μm', 'SE-009-01', 'JSR_80um_8inch_126N_No EBR', 'CD Width\n(Criteria: 75±5μm)', '博任/冠臻', 'Q-Time', '', '', ''),
    ('96', 'LIT', 'Litho. Dose:', 'SE-035\nC4 Mask', 'Lot 7-C4 bump-proximity B.B 126N', '', '博任/冠臻', 'Q-Time', '', '', ''),
    ('97', 'LIT', 'Litho. JSR Develop', 'SE-009-02', 'No.29', '', '博任/冠臻', 'Q-Time', '', '', ''),
    ('98', 'ME', 'Depth Measurement', 'SE-023', '', 'JSR thickness\n75um+/-5um', '博任/冠臻', 'Q-Time', '75', '80', '70'),
    ('99', 'ETC', 'O2 Descum 2min', 'SE-037', 'O2 Descum-20C-SoG', '', '東璟', 'Q-Time', '', '', ''),
    ('100', 'ECP', 'Cu Stud ECP (Height: 7+/-2μm)', 'SE-047', 'Cu Stud 0.45A 10min', 'Plating Time Record', '淵富', 'Q-Time', '', '', ''),
    ('101', 'ME', 'Height Measurement', 'SE-023', '', 'Height Record', '淵富', 'Q-Time', '7', '9', '5'),
    ('102', 'ECP', 'Sn ECP (bump height 75+/-5μm)', 'SE-047', 'SnAg 0.15A/130min', 'Plating time record', '淵富', 'Q-Time', '', '', ''),
    ('103', 'ME', 'Height Measurement', 'SE-023', '', 'Height Record', '淵富', '', '75', '80', '70'),
    ('104', 'LIT', 'JSR remove', 'SE-014', 'JSR Remover (30min)', '', '博任/冠臻', '', '', '', ''),
    ('105', 'ME', 'Wafer Check', 'OM', '', 'Residue Check', '博任/冠臻', '', '', '', ''),
    ('106', 'ETC', 'O2 Descum', 'SE-037', 'O2 Descum-20C-SoG', 'Descum Time', '東璟', '', '', '', ''),
    ('107', 'WET', 'Seedlayer Etch', 'SE-034', '', '', '育德', '', '', '', ''),
    ('108', 'ME', 'surface R by multimeter', 'Muti-meter', '', 'Open', '育德', '', '', '', ''),
    ('109', 'ME', 'Wafer Check', 'OM', '', 'Defect check\n(Bump Peeling)', '育德', '', '', '', ''),
    ('110', 'LIT', 'AZ4620 Bump Cover ', 'SE-009-01', 'AZ4620_6 inch_13um_bumpcover', 'Height difference < 2um', '博任/冠臻', '', '', '', ''),
    ('111', 'Package', 'Dicing Tape Lamination ', 'Film Laminator', '', '', '來福', '', '', '', ''),
    ('112', 'Package', 'Frontside glass laser debond', 'SE-026-01', 'NDL 8 inch 50um 2.5W', '', '來福', '', '', '', ''),
    ('113', 'ME', 'Wafer Check', 'OM', '', 'Defect check(laser spot)', '來福', '', '', '', ''),
    ('114', 'Package', 'Frontside Laser Cleaner', 'SE-026-02', '8F"-SPIN', '', '來福', '', '', '', ''),
    ('115', 'Package', 'Wafer Drying ', 'SE-026-02', '', '', '來福', '', '', '', ''),
    ('116', 'Package', 'Dicing ', 'SE-038', '', '', '來福', '', '', '', ''),
]

BUILTIN_STEP_SPC_SPECS = {
    "38": ("BSTSV_CVD1", "12000", "16000", "8000"),
    "45": ("BSTSV_TSVCD", "40", "44", "36"),
    "46": ("BSTSV_TSVTHK", "6", "6.5", "5.5"),
    "50": ("BSTSV_DRIE", "120", "135", "105"),
    "59": ("BSTSV_CVD2", "22000", "26000", "18000"),
    "63": ("BSTSV_ET3AEI", "13000", "16000", "10000"),
    "98": ("BSTSV_JSRTHK", "75", "80", "70"),
    "101": ("BSTSV_CUSTUD", "7", "9", "5"),
    "103": ("BSTSV_SNBUMP", "75", "80", "70"),
}

def load_builtin_template_df(tpl_key):
    skip_steps = set() if tpl_key == "with_fs" else {str(i) for i in range(4, 19)}
    rows = []
    for stp, mod, desc, tool, rec, cp, owner, qt, tgt, ucl, lcl in BASE_TSV15_STEPS:
        if stp in skip_steps:
            continue
        st_owner = "東璟" if (tpl_key != "with_fs" and stp == "1") else owner
        spc_grp = ""
        if stp in BUILTIN_STEP_SPC_SPECS:
            spc_grp, tgt, ucl, lcl = BUILTIN_STEP_SPC_SPECS[stp]
        rows.append({
            "Wafer ID": "",
            "Step": stp,
            "Module": mod,
            "Step description": desc,
            "Process Tool": tool,
            "Recipe": rec,
            "Check point": cp,
            "Stage Owner": st_owner,
            "Customer": "",
            "Product Type": "",
            "Q Time": qt,
            "Check out Time": "",
            "Shuttle Name": "",
            "Hold Note": "",
            "SPC data": "",
            "Result": "",
            "SPC Group": spc_grp,
            "Target": tgt,
            "UCL": ucl,
            "LCL": lcl,
            "SPC Result": "",
            "Defect Description": "",
            "Rework次數": "",
            "Tech.": "TSV1.5"
        })
    return pd.DataFrame(rows)

# =========================================================================
# 0.5 Case Center 9 大 Module 與 26 台標準機台清單 (精準對齊製程設備配置)
# =========================================================================
CASE_CENTER_MODULES = ["LIT", "ETC", "WET", "CVD", "PVD", "ECP", "CMP", "Package", "ME"]

CASE_CENTER_TOOLS = [
    ("LIT", "SE-009-01", "Track"),
    ("LIT", "SE-009-02", "Developer"),
    ("LIT", "SE-014", "Hood"),
    ("LIT", "SE-035", "Exposure"),
    ("ETC", "SE-036", "Bosch DRIE"),
    ("ETC", "SE-037", "Dielectric"),
    ("WET", "SE-034", "Wet Bench"),
    ("WET", "SE-040", "Ti/Cu Etcher"),
    ("CVD", "SE-001", "PE-CVD"),
    ("CVD", "SE-042", "ICP-CVD"),
    ("PVD", "SE-003", "Sputter-Ti/Al"),
    ("PVD", "SE-003", "Sputter-Cu"),
    ("ECP", "SE-047", "Old ECP"),
    ("ECP", "SE-048", "New ECP"),
    ("CMP", "SE-039", "Mirra"),
    ("Package", "SE-025", "W2W Bonder"),
    ("Package", "SE-026-01", "Laser Debond"),
    ("Package", "SE-026-02", "Debond Cleaner"),
    ("Package", "SE-038", "Die Saw"),
    ("Package", "SE-041", "Grinder"),
    ("Package", "Film Laminator", "Film Laminator"),
    ("ME", "SE-005", "Four Point Probe"),
    ("ME", "SE-023", "3D OM"),
    ("ME", "OM", "OM"),
    ("ME", "TSV OM", "TSV OM"),
    ("ME", "FSM", "Stress Measurement"),
    ("ME", "Multi-meter", "Multi-meter"),
]

ME_TOOLS_UPPER_SET = {tid.upper() for mod_k, tid, _ in CASE_CENTER_TOOLS if mod_k.upper() == "ME"} | {
    "SE-044", "MUTI-METER", "MULTIMETER"
}

def is_me_measurement_step(mod_val, canon_tool_val):
    """判定是否為量測站點 (Module 為 ME 或機台屬於量測設備)"""
    if str(mod_val or "").strip().upper() == "ME":
        return True
    return str(canon_tool_val or "").strip().upper() in ME_TOOLS_UPPER_SET

def map_module_to_issue_code(mod_val):
    """將製程 Module 對應至四大製程模組縮寫：LIT->LI, ETC/WET->ET, CVD/PVD->TF, Package/ECP/CMP->PK"""
    m_u = str(mod_val or "").strip().upper()
    if m_u in ("LIT", "LITHO", "LI"):
        return "LI"
    if m_u in ("ETC", "ETCH", "WET", "ET"):
        return "ET"
    if m_u in ("CVD", "PVD", "TF"):
        return "TF"
    if m_u in ("PACKAGE", "PKG", "ECP", "CMP", "PK"):
        return "PK"
    return m_u or "ME"

def derive_evd_id_from_issue_id(issue_id, mod_val=""):
    """由 Issue ID (如 ISS-ET-01) 對應產生結案報告證據編號 EVD-(模組代號)-(issue編號號碼) (如 EVD-ET-01)"""
    s = str(issue_id or "").strip().upper()
    m = re.match(r"^ISS-([A-Z0-9]+)-(\d+)$", s)
    if m:
        return f"EVD-{m.group(1)}-{m.group(2)}"
    if s.startswith("ISS-"):
        return "EVD-" + s[4:]
    mod_abbr = map_module_to_issue_code(mod_val)
    nums = re.findall(r"\d+", s)
    seq_s = nums[-1].zfill(2) if nums else "01"
    return f"EVD-{mod_abbr}-{seq_s}"

def has_valid_closure_report(cr_meta):
    """判斷案件是否已綁定或上傳有效結案報告"""
    if not isinstance(cr_meta, dict):
        return False
    m = str(cr_meta.get("mode", "")).strip().lower()
    if m == "url":
        return bool(str(cr_meta.get("url", "")).strip())
    if m == "chunks":
        return True
    return False

CLOSURE_REPORT_CHUNK_SIZE = 36000

def is_abnormal_case_db_key(raw_tid):
    """判斷 case_center 儲存鍵值是否為 SPC OOC Case / Defect Case 或其結案報告分段儲存列"""
    s = str(raw_tid or "").strip().upper()
    return s.startswith("CASE_OOC::") or s.startswith("CASE_DEF::")

def is_closure_report_chunk_db_key(raw_tid):
    """判斷是否為結案報告壓縮分段儲存鍵值 (例如 CASE_DEF::LOT9-06H1::74::CRPT::0)"""
    s = str(raw_tid or "").strip().upper()
    return is_abnormal_case_db_key(s) and "::CRPT::" in s

def parse_closure_report_chunk_key(raw_tid):
    """回傳 (parent_db_key, chunk_idx)；若非分段鍵值則回傳 (None, None)"""
    s = str(raw_tid or "").strip().upper()
    if not is_closure_report_chunk_db_key(s):
        return None, None
    base_k, idx_s = s.rsplit("::CRPT::", 1)
    try:
        return base_k, int(idx_s)
    except Exception:
        return None, None

def encode_file_bytes_to_crpt_chunks(file_bytes):
    """將上傳之結案報告二進位檔以 zlib 壓縮並轉為安全長度 Base64 分段清單，突破單一儲存格 5 萬字元限制"""
    if not file_bytes:
        return []
    comp = zlib.compress(file_bytes, level=6)
    b64_all = base64.b64encode(comp).decode("ascii")
    return [
        b64_all[i : i + CLOSURE_REPORT_CHUNK_SIZE]
        for i in range(0, len(b64_all), CLOSURE_REPORT_CHUNK_SIZE)
    ]

def decode_crpt_chunks_to_file_bytes(chunks_list):
    """將雲端分段 Base64 字串組回並解壓縮還原原始結案報告二進位檔"""
    if not chunks_list:
        return b""
    b64_joined = "".join(str(x or "").strip() for x in chunks_list)
    if not b64_joined:
        return b""
    raw_comp = base64.b64decode(b64_joined)
    return zlib.decompress(raw_comp)

def guess_closure_report_mime(filename):
    fn = str(filename or "").strip().lower()
    if fn.endswith(".pptx"):
        return "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    if fn.endswith(".ppt"):
        return "application/vnd.ms-powerpoint"
    if fn.endswith(".pdf"):
        return "application/pdf"
    if fn.endswith(".docx"):
        return "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    if fn.endswith(".xlsx"):
        return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    if fn.endswith(".png"):
        return "image/png"
    if fn.endswith((".jpg", ".jpeg")):
        return "image/jpeg"
    if fn.endswith(".zip"):
        return "application/zip"
    return "application/octet-stream"

def upload_closure_report_to_gas_drive(orig_fname, mime_type, file_bytes, wafer_id="", issue_id="", cleanup_case_key=""):
    """
    透過 Google Apps Script 將結案報告檔案直接存入 Google Drive 資料夾（自動建立 TSRI_Case_Closure_Reports），
    回傳乾淨的 Google Drive 檢視網址，完全不再於 Google 試算表寫入任何 ::CRPT:: 分段亂碼列。
    """
    if not file_bytes:
        return {"ok": False, "error": "上傳檔案內容為空"}
    clean_orig = re.sub(r"[\\/:*?\"<>|\r\n]+", "_", str(orig_fname or "Closure_Report.pptx").strip()).strip("_") or "Closure_Report.pptx"
    prefix_parts = [
        re.sub(r"[^A-Za-z0-9_-]", "", str(issue_id or "").strip()),
        re.sub(r"[^A-Za-z0-9_-]", "", str(wafer_id or "").strip()),
    ]
    prefix_str = "_".join([p for p in prefix_parts if p])
    drive_store_name = f"[{prefix_str}]_{clean_orig}" if prefix_str else clean_orig

    payload = {
        "action": "upload_closure_report",
        "file_name": drive_store_name,
        "orig_name": clean_orig,
        "mime_type": str(mime_type or "").strip() or guess_closure_report_mime(clean_orig),
        "file_b64": base64.b64encode(file_bytes).decode("ascii"),
        "case_key": str(cleanup_case_key or "").strip().upper(),
    }
    try:
        resp = requests.post(MY_ORGANIZATION_GAS_URL, json=payload, timeout=120)
    except Exception as exc:
        return {"ok": False, "error": f"連線至 Google Apps Script 失敗：{exc}"}

    if resp.status_code != 200:
        return {"ok": False, "error": f"GAS 伺服器回傳 HTTP {resp.status_code}：{resp.text[:180]}"}

    txt_r = (resp.text or "").strip()
    try:
        j = resp.json()
        if isinstance(j, dict) and j.get("status") == "Success" and j.get("url"):
            return {
                "ok": True,
                "url": str(j["url"]).strip(),
                "file_id": str(j.get("file_id", "")).strip(),
                "deleted_crpt_rows": int(j.get("deleted_crpt_rows", 0) or 0),
            }
        if isinstance(j, dict) and j.get("error"):
            return {"ok": False, "error": f"GAS 回報錯誤：{j['error']}"}
    except Exception:
        pass

    return {
        "ok": False,
        "error": (
            "尚未偵測到 GAS 的 Google Drive 檔案上傳介面（或尚未授權/重新部署新版本）。"
            f" 請確認已於 Apps Script 貼上 `handleClosureReportAction_` 程式碼、執行一次 `authorizeDrivePermission` 並以「管理部署作業 ➔ 編輯 ➔ 新版本」部署。（原始回應：{txt_r[:140]}）"
        ),
    }

def cleanup_gas_crpt_rows(case_key="", all_crpt=False):
    """呼叫 GAS 後端將試算表 case_center 內的舊版 ::CRPT:: 分段列由下往上刪除"""
    payload = {
        "action": "cleanup_crpt_rows",
        "case_key": str(case_key or "").strip().upper(),
        "all_crpt": bool(all_crpt),
    }
    try:
        resp = requests.post(MY_ORGANIZATION_GAS_URL, json=payload, timeout=90)
        if resp.status_code == 200:
            j = resp.json()
            if isinstance(j, dict) and j.get("status") == "Success":
                return {"ok": True, "deleted_crpt_rows": int(j.get("deleted_crpt_rows", 0) or 0)}
            if isinstance(j, dict) and j.get("error"):
                return {"ok": False, "error": str(j["error"])}
        return {"ok": False, "error": f"GAS 回應未支援清理動作 ({resp.status_code})：{resp.text[:140]}"}
    except Exception as exc:
        return {"ok": False, "error": f"清理請求連線失敗：{exc}"}

TOOL_LOG_DRIVE_FOLDER_ID = "1xNOwE47tfvmHS3yqzSqPlMhbZsJD1v_A"
TOOL_LOG_DRIVE_ROOT_URL = "https://drive.google.com/drive/folders/1xNOwE47tfvmHS3yqzSqPlMhbZsJD1v_A?usp=drive_link"

def is_tool_history_db_key(raw_tid):
    """判斷 case_center 儲存鍵值是否為機台紀錄 NotePad 的歷史編輯快照列 (如 TOOL_HIST::SE-037::20261220183000_A1B2)"""
    return str(raw_tid or "").strip().upper().startswith("TOOL_HIST::")

def make_tool_history_db_key(db_key, ts_str=""):
    """產生機台紀錄歷史編輯快照在 case_center 表中的唯一儲存鍵值"""
    clean_k = str(db_key or "").strip().upper()
    digits_ts = re.sub(r"[^0-9]", "", str(ts_str or "")) or datetime.datetime.now().strftime("%Y%m%d%H%M%S")
    rand_s = uuid.uuid4().hex[:4].upper()
    return f"TOOL_HIST::{clean_k}::{digits_ts}_{rand_s}"

def parse_tool_history_parent_key(raw_tid):
    """由 TOOL_HIST::<DB_KEY>::<STAMP> 解析回傳歸屬之機台 db_key (大寫)；若非歷史快照列則回傳空字串"""
    s = str(raw_tid or "").strip().upper()
    if not s.startswith("TOOL_HIST::"):
        return ""
    parts = s.split("::")
    return parts[1].strip() if len(parts) >= 3 else ""

def _sanitize_drive_folder_segment(raw_seg, fallback="Unspecified"):
    s = re.sub(r'[\\/:*?"<>|\r\n]+', "_", str(raw_seg or "").strip()).strip(" _")
    return s if s else fallback

def resolve_tool_log_folder_path(raw_tool_str, step_no, wafer_id):
    """
    依指定五層順序解析機台 Log 檔於 Google Drive 自動建立之子資料夾名稱：
    最外層 (Lot Action - Tool Log) --> Tool --> Step(number) --> Lot ID --> Wafer ID
    回傳 (tool_folder, step_folder, lot_folder, wafer_folder)
    """
    t_raw = str(raw_tool_str or "").strip()
    first_line_tool = t_raw.splitlines()[0].strip() if t_raw else ""
    canon_t = _match_route_tool_to_canonical(t_raw) if t_raw else ""
    chosen_tool = canon_t if (canon_t and "\n" not in canon_t) else first_line_tool
    tool_folder = _sanitize_drive_folder_segment(chosen_tool, fallback="Unspecified_Tool")
    step_folder = _sanitize_drive_folder_segment(clean_step(step_no) or "0", fallback="0")
    lot_tag = extract_lot_id_tag(wafer_id) or "Unknown_Lot"
    lot_folder = _sanitize_drive_folder_segment(lot_tag, fallback="Unknown_Lot")
    wafer_folder = _sanitize_drive_folder_segment(wafer_id, fallback="Unknown_Wafer")
    return tool_folder, step_folder, lot_folder, wafer_folder

def upload_tool_log_files_to_gas_drive(tool_log_payloads, raw_tool_str, step_no, wafer_id):
    """
    將 1~N 個機台 Log 檔 ([(orig_fname, mime_type, file_bytes), ...]) 透過 GAS 上傳至指定 Google Drive：
    最外層(Lot Action - Tool Log, ID: 1xNOwE47tfvmHS3yqzSqPlMhbZsJD1v_A) --> Tool --> Step(number) --> Lot ID --> Wafer ID
    """
    tool_f, step_f, lot_f, wafer_f = resolve_tool_log_folder_path(raw_tool_str, step_no, wafer_id)
    uploaded_items = []
    errors = []
    folder_url_got = ""
    folder_path_got = f"Lot Action - Tool Log / {tool_f} / {step_f} / {lot_f} / {wafer_f}"

    for orig_name, mime_t, f_bytes in (tool_log_payloads or []):
        if not f_bytes:
            continue
        clean_fn = _sanitize_drive_folder_segment(orig_name, fallback="tool_log.dat")
        pl = {
            "action": "upload_tool_log_file",
            "tool_folder": tool_f,
            "step_folder": step_f,
            "lot_folder": lot_f,
            "wafer_folder": wafer_f,
            "file_name": clean_fn,
            "mime_type": str(mime_t or "").strip() or guess_closure_report_mime(clean_fn),
            "file_b64": base64.b64encode(f_bytes).decode("ascii"),
        }
        try:
            resp = requests.post(MY_ORGANIZATION_GAS_URL, json=pl, timeout=120)
        except Exception as exc:
            errors.append(f"{clean_fn} 連線 GAS 失敗: {exc}")
            continue

        if resp.status_code != 200:
            errors.append(f"{clean_fn} GAS HTTP {resp.status_code}: {resp.text[:140]}")
            continue

        txt_r = (resp.text or "").strip()
        try:
            j = resp.json()
            if isinstance(j, dict) and j.get("status") == "Success" and j.get("url"):
                folder_url_got = str(j.get("folder_url") or folder_url_got).strip()
                folder_path_got = str(j.get("folder_path") or folder_path_got).strip()
                uploaded_items.append({
                    "file_name": str(j.get("file_name") or clean_fn).strip(),
                    "url": str(j["url"]).strip(),
                    "file_id": str(j.get("file_id", "")).strip(),
                })
                continue
            if isinstance(j, dict) and j.get("error"):
                errors.append(f"{clean_fn} GAS 錯誤: {j['error']}")
                continue
        except Exception:
            pass

        errors.append(
            f"{clean_fn} 尚未偵測到 GAS `upload_tool_log_file` 介面（請更新完整 Code.gs、執行一次 `authorizeDrivePermission` 並以『新版本』重新部署；回應：{txt_r[:120]}）"
        )

    return {
        "ok": (len(errors) == 0 and len(uploaded_items) > 0),
        "uploaded": uploaded_items,
        "folder_url": folder_url_got,
        "folder_path": folder_path_got,
        "errors": errors,
    }

def pack_tool_log_action_record(folder_path, uploaded_items, folder_url=""):
    """將已歸檔至 Google Drive 之機台 Log 檔清單封裝為 wafer_status 的 Action Record 字串"""
    file_tags = " ".join(
        f"[TLOG:{str(it.get('file_name', 'Log')).replace(']', '_')}]({str(it.get('url', '')).strip()})"
        for it in (uploaded_items or [])
        if str(it.get("url", "")).strip()
    )
    dir_tag = f" [TLOG_DIR]({folder_url.strip()})" if str(folder_url or "").strip() else ""
    return f"[Tool Log] 歸檔路徑: {folder_path} ｜ {file_tags}{dir_tag}".strip()

def strip_tool_log_tags_for_plain_table(raw_text):
    """供 st.dataframe 純文字欄位顯示：將 [TLOG:檔名](網址) 轉為乾淨的 📄 檔名"""
    s = str(raw_text or "")
    s = re.sub(r"\[TLOG:([^\]]+)\]\((https?://[^\)\s]+)\)", r"📄 \1", s)
    s = re.sub(r"\s*\[TLOG_DIR\]\((https?://[^\)\s]+)\)", "", s)
    return s.strip()

def format_action_record_html(raw_text):
    """將 Action Record 安全轉為 HTML，並把 [TLOG:檔名](網址) 與 [TLOG_DIR](網址) 渲染為可點擊開啟 Google Drive 的按鈕徽章"""
    raw_s = str(raw_text or "").strip()
    if not raw_s:
        return ""
    token_pat = re.compile(r"\[TLOG:([^\]]+)\]\((https?://[^\)\s]+)\)|\[TLOG_DIR\]\((https?://[^\)\s]+)\)")
    out_parts = []
    last_pos = 0
    for m in token_pat.finditer(raw_s):
        if m.start() > last_pos:
            out_parts.append(html_lib.escape(raw_s[last_pos : m.start()]))
        if m.group(1) is not None and m.group(2) is not None:
            fn_esc = html_lib.escape(m.group(1).strip())
            url_esc = html_lib.escape(m.group(2).strip())
            out_parts.append(
                f"<a href='{url_esc}' target='_blank' style='display:inline-block; margin:2px 4px; padding:2px 8px; "
                f"background:#e7f5ff; color:#0b7285; border:1px solid #74c0fc; border-radius:12px; font-size:12.5px; "
                f"font-weight:700; text-decoration:none;' title='點擊於新分頁開啟機台 Log 檔'>📄 {fn_esc} ↗</a>"
            )
        elif m.group(3) is not None:
            durl_esc = html_lib.escape(m.group(3).strip())
            out_parts.append(
                f"<a href='{durl_esc}' target='_blank' style='display:inline-block; margin:2px 4px; padding:2px 8px; "
                f"background:#f1f3f5; color:#495057; border:1px solid #ced4da; border-radius:12px; font-size:12px; "
                f"font-weight:700; text-decoration:none;' title='開啟此 Wafer 於 Google Drive 的 Log 資料夾'>📁 開啟資料夾 ↗</a>"
            )
        last_pos = m.end()
    if last_pos < len(raw_s):
        out_parts.append(html_lib.escape(raw_s[last_pos:]))
    return "".join(out_parts)

def extract_existing_step_tool_logs_html(df_logs, wafer_id, step_no):
    """掃描 wafer_status 中該 Wafer / Step 已上傳過的機台 Log 檔並回傳可點擊徽章列 HTML（無則回傳空字串）"""
    if df_logs is None or df_logs.empty or not str(wafer_id or "").strip():
        return ""
    lw_cols = [c for c in df_logs.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
    ls_col = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
    la_col = next((c for c in df_logs.columns if str(c).strip().lower() == "action"), "Action")
    lt_col = next((c for c in df_logs.columns if "check out" in str(c).lower()), "Check out Time")
    lr_col = find_log_record_col(df_logs.columns)
    if not lw_cols or ls_col not in df_logs.columns or lr_col not in df_logs.columns:
        return ""
    wid_u = str(wafer_id).strip().upper()
    st_c = clean_step(step_no)
    sub = df_logs[
        (df_logs[lw_cols[0]].astype(str).str.strip().str.upper() == wid_u)
        & (df_logs[ls_col].apply(clean_step) == st_c)
    ]
    if sub.empty:
        return ""
    items_html = []
    for _, r in sub.iterrows():
        act_s = str(r.get(la_col, "")).strip().upper() if la_col in sub.columns else ""
        rec_s = str(r.get(lr_col, "")).strip()
        if act_s == "TOOL LOG" or "[TLOG:" in rec_s:
            tm_s = html_lib.escape(str(r.get(lt_col, "")).strip())
            items_html.append(
                f"<div style='margin:3px 0; font-size:12.5px; color:#495057;'>"
                f"🕒 <span style='color:#868e96;'>{tm_s}</span> ｜ {format_action_record_html(rec_s)}</div>"
            )
    return "".join(items_html)

def _replace_optimistic_tool_log_entry(wafer_id, step_no, time_str, final_comment_str):
    """背景上傳 Google Drive 完成後，即時將本地快取 wafer_status 內的暫存上傳中訊息替換為真實可點擊連結"""
    df_l_cur, _ = fetch_route_data_via_csv("wafer_status")
    if df_l_cur is None or df_l_cur.empty:
        return
    df_l = df_l_cur.copy()
    lw_cols = [c for c in df_l.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
    ls_col = next((c for c in df_l.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
    la_col = next((c for c in df_l.columns if str(c).strip().lower() == "action"), "Action")
    lt_col = next((c for c in df_l.columns if "check out" in str(c).lower()), "Check out Time")
    lh_col = find_log_record_col(df_l.columns)
    if not (lw_cols and ls_col in df_l.columns and la_col in df_l.columns and lh_col in df_l.columns):
        return
    mask = (
        (df_l[lw_cols[0]].astype(str).str.strip().str.upper() == str(wafer_id).strip().upper())
        & (df_l[ls_col].apply(clean_step) == clean_step(step_no))
        & (df_l[la_col].astype(str).str.strip().str.upper() == "TOOL LOG")
    )
    if lt_col in df_l.columns:
        exact_t = mask & (df_l[lt_col].astype(str).str.strip() == str(time_str).strip())
        if exact_t.any():
            mask = exact_t
    if mask.any():
        last_idx = df_l.index[mask][-1]
        df_l.at[last_idx, lh_col] = final_comment_str
        set_optimistic_sheet_df("wafer_status", df_l)

def make_abnormal_case_db_key(case_kind, wafer_id, step_no, sub_idx=1):
    """產生 SPC OOC Case / Defect Case 在雲端 case_center 表中的唯一儲存鍵值（同站多筆 Defect 第 2 筆起自動附加 ::D2, ::D3）"""
    kind_u = str(case_kind).strip().upper()
    prefix = "CASE_OOC" if kind_u == "OOC" else "CASE_DEF"
    base_key = f"{prefix}::{str(wafer_id).strip().upper()}::{clean_step(step_no)}"
    try:
        s_i = int(sub_idx or 1)
    except Exception:
        s_i = 1
    if kind_u != "OOC" and s_i >= 2:
        return f"{base_key}::D{s_i}"
    return base_key

def normalize_case_track_status(raw_status):
    s_u = str(raw_status or "").strip().upper()
    if s_u in ("CLOSE", "CLOSED"):
        return "Close"
    return "Open"

def pack_abnormal_case_record(case_status, feedback_text, defect_type="", closure_meta=None, filed_time=""):
    """將 Case Status、Defect Type、立案時間、結案報告 Metadata 與 Feedback 圖文封裝入紀錄欄位，免改 GAS 即可永久保存"""
    st_clean = normalize_case_track_status(case_status)
    dt_clean = re.sub(r"[\[\]\r\n]", " ", str(defect_type or "").strip()).strip()
    ft_clean = re.sub(r"[\[\]\r\n]", " ", str(filed_time or "").strip()).strip()
    fb_clean = str(feedback_text or "")
    while True:
        m1 = re.match(r"^\s*\[CSTATE:[^\]]*\]\s*", fb_clean, flags=re.IGNORECASE)
        if m1:
            fb_clean = fb_clean[m1.end():]
            continue
        m2 = re.match(r"^\s*\[DTYPE:[^\]]*\]\s*", fb_clean, flags=re.IGNORECASE)
        if m2:
            fb_clean = fb_clean[m2.end():]
            continue
        m_ft = re.match(r"^\s*\[FTIME:[^\]]*\]\s*", fb_clean, flags=re.IGNORECASE)
        if m_ft:
            fb_clean = fb_clean[m_ft.end():]
            continue
        m3 = re.match(r"^\s*\[CRMETA:[^\]]*\]\s*", fb_clean, flags=re.IGNORECASE)
        if m3:
            fb_clean = fb_clean[m3.end():]
            continue
        break
    fb_clean = fb_clean.strip()
    cr_tag = ""
    if isinstance(closure_meta, dict) and closure_meta.get("mode"):
        meta_b64 = base64.b64encode(
            json.dumps(closure_meta, ensure_ascii=False).encode("utf-8")
        ).decode("ascii")
        cr_tag = f"[CRMETA:{meta_b64}]"
    hdr = (
        f"[CSTATE:{st_clean}]"
        + (f"[DTYPE:{dt_clean}]" if dt_clean else "")
        + (f"[FTIME:{ft_clean}]" if ft_clean else "")
        + cr_tag
    )
    return f"{hdr}\n{fb_clean}" if fb_clean else hdr

def unpack_abnormal_case_record_full(raw_record, explicit_status="", explicit_others=""):
    """從雲端紀錄解析 (Case Status, Defect Type, Feedback 文字, 結案報告 Metadata dict, 立案時間字串)"""
    rec = str(raw_record or "")
    c_status = ""
    exp_u = str(explicit_status or "").strip().upper()
    if exp_u in ("OPEN", "ONGOING", "CLOSE", "CLOSED"):
        c_status = normalize_case_track_status(exp_u)
    d_type = str(explicit_others or "").strip()
    cr_meta = {}
    f_time = ""

    while True:
        m_st = re.match(r"^\s*\[CSTATE:([^\]]*)\]\s*", rec, flags=re.IGNORECASE)
        if m_st:
            if not c_status:
                c_status = normalize_case_track_status(m_st.group(1))
            rec = rec[m_st.end():]
            continue
        m_dt = re.match(r"^\s*\[DTYPE:([^\]]*)\]\s*", rec, flags=re.IGNORECASE)
        if m_dt:
            if not d_type:
                d_type = m_dt.group(1).strip()
            rec = rec[m_dt.end():]
            continue
        m_ft = re.match(r"^\s*\[FTIME:([^\]]*)\]\s*", rec, flags=re.IGNORECASE)
        if m_ft:
            if not f_time:
                f_time = m_ft.group(1).strip()
            rec = rec[m_ft.end():]
            continue
        m_cr = re.match(r"^\s*\[CRMETA:([^\]]*)\]\s*", rec, flags=re.IGNORECASE)
        if m_cr:
            b64_s = m_cr.group(1).strip()
            try:
                parsed_m = json.loads(base64.b64decode(b64_s).decode("utf-8"))
                if isinstance(parsed_m, dict):
                    cr_meta = parsed_m
            except Exception:
                pass
            rec = rec[m_cr.end():]
            continue
        break

    if not c_status:
        c_status = "Open"
    return c_status, d_type, rec.strip(), cr_meta, f_time

def unpack_abnormal_case_record(raw_record, explicit_status="", explicit_others=""):
    """向下相容介面：回傳 (Case Status, Defect Type, Feedback 文字)"""
    c_st, d_tp, fb_s, _, _ = unpack_abnormal_case_record_full(raw_record, explicit_status, explicit_others)
    return c_st, d_tp, fb_s

def get_case_tool_db_key(tid, tname=""):
    """為共用機台編號之雙腔體設備 (如 SE-003 Sputter-Ti/Al 與 Sputter-Cu) 產生獨立雲端儲存鍵值，免改 GAS 即可分開紀錄"""
    tid_s = str(tid).strip()
    if is_abnormal_case_db_key(tid_s) or is_tool_history_db_key(tid_s):
        return tid_s.upper()
    tid_u = tid_s.upper()
    tname_u = str(tname).strip().upper()
    if tid_u == "SE-003-CU" or (tid_u == "SE-003" and "CU" in tname_u and "TI" not in tname_u):
        return "SE-003-CU"
    if tid_u == "SE-003-TI":
        return "SE-003"
    return tid_s

def get_case_tool_badge_label(tid, tname=""):
    """回傳 Module 總表『模組機台狀態』色塊顯示之機台名稱（PVD 雙腔體分別顯示 SE-003-Ti 與 SE-003-Cu）"""
    tid_s = str(tid).strip()
    tid_u = tid_s.upper()
    tname_u = str(tname).strip().upper()
    if tid_u in ("SE-003", "SE-003-TI", "SE-003-CU"):
        if tid_u == "SE-003-CU" or ("CU" in tname_u and "TI" not in tname_u):
            return "SE-003-Cu"
        return "SE-003-Ti"
    return tid_s

def map_case_db_key_to_physical_tid(db_key):
    """將雲端儲存鍵值還原為共用實體機台編號 (例如 SE-003-CU -> SE-003)"""
    k_u = str(db_key).strip().upper()
    if k_u.startswith("SE-003"):
        return "SE-003"
    for _, tid, _ in CASE_CENTER_TOOLS:
        if tid.upper() == k_u:
            return tid
    return str(db_key).strip()

def get_latest_saturday_noon_tw(now_tw=None):
    """回傳台灣時區 (UTC+8) 最近一次已到達的『週六中午 12:00:00』時間點，作為每週停機時數自動歸零基準"""
    if now_tw is None:
        tw_tz = datetime.timezone(datetime.timedelta(hours=8))
        now_tw = datetime.datetime.now(tw_tz).replace(tzinfo=None)
    days_since_sat = (now_tw.weekday() - 5) % 7
    cand_sat_noon = datetime.datetime.combine(
        now_tw.date() - datetime.timedelta(days=days_since_sat),
        datetime.time(12, 0, 0),
    )
    if now_tw < cand_sat_noon:
        cand_sat_noon -= datetime.timedelta(days=7)
    return cand_sat_noon

def extract_downtime_ts_tag(raw_record):
    """擷取內嵌於紀錄中的停機時數時間戳記 [DTS:YYYY-MM-DD HH:MM:SS]（若無則回傳空字串）"""
    m = re.search(r"\[DTS:([^\]]+)\]", str(raw_record or ""), flags=re.IGNORECASE)
    return m.group(1).strip() if m else ""

def extract_tool_state_record_and_others(raw_record, explicit_status="", explicit_others="", had_downtime=False):
    """從雲端紀錄解析機況 (UP / DACT / PM)、機台紀錄與 Others 欄位，並剝除內部標籤前綴"""
    rec = str(raw_record or "")
    others_parts = []
    if str(explicit_others or "").strip():
        others_parts.append(str(explicit_others).strip())

    def _collect_others(m):
        inner_o = m.group(1).strip()
        if inner_o:
            others_parts.append(inner_o)
        return ""

    rec = re.sub(r"\[OTHERS\](.*?)\[/OTHERS\]", _collect_others, rec, flags=re.DOTALL | re.IGNORECASE)
    rec = re.sub(r"\s*\[DTS:[^\]]*\]\s*", "\n", rec, flags=re.IGNORECASE)

    st_code = ""
    exp_u = str(explicit_status or "").strip().upper()
    if exp_u in ("UP", "DACT", "PM"):
        st_code = exp_u

    m = re.match(r"^\s*\[STATE:(UP|DACT|PM)\]\s*", rec, flags=re.IGNORECASE)
    if m:
        if not st_code:
            st_code = m.group(1).upper()
        rec = rec[m.end():]
    rec = re.sub(r"^\s*\[STATE:(UP|DACT|PM)\]\s*", "", rec, flags=re.IGNORECASE)

    if not st_code:
        st_code = "DACT" if had_downtime else "UP"

    dedup_others = []
    for op in others_parts:
        if op not in dedup_others:
            dedup_others.append(op)
    return st_code, rec.strip(), "\n".join(dedup_others).strip()

def extract_tool_state_and_record(raw_record, explicit_status="", had_downtime=False):
    """從雲端紀錄解析機況 (UP / DACT / PM) 並剝除內部狀態前綴與 Others 區塊，保持顯示文字乾淨"""
    st_code, clean_rec, _ = extract_tool_state_record_and_others(
        raw_record, explicit_status=explicit_status, explicit_others="", had_downtime=had_downtime
    )
    return st_code, clean_rec

def pack_tool_state_and_record(tool_state, clean_record, others_record="", downtime_ts=""):
    """儲存至雲端前將機況 (UP / DACT / PM)、停機時數週期戳記與 Others 欄位一併封裝入紀錄，免改 GAS 即可永久保存"""
    st_u = str(tool_state or "UP").strip().upper()
    if st_u not in ("UP", "DACT", "PM"):
        st_u = "UP"
    cleaned = re.sub(r"\[OTHERS\](.*?)\[/OTHERS\]", "", str(clean_record or ""), flags=re.DOTALL | re.IGNORECASE)
    cleaned = re.sub(r"\s*\[DTS:[^\]]*\]\s*", "\n", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"^\s*\[STATE:(UP|DACT|PM)\]\s*", "", cleaned, flags=re.IGNORECASE).strip()

    cleaned_others = re.sub(r"\[/?OTHERS\]", "", str(others_record or ""), flags=re.IGNORECASE).strip()
    dts_clean = re.sub(r"[\[\]]", "", str(downtime_ts or "").strip())

    header_tag = f"[STATE:{st_u}]" + (f"[DTS:{dts_clean}]" if dts_clean else "")
    packed = f"{header_tag}\n{cleaned}" if cleaned else header_tag
    if cleaned_others:
        packed = f"{packed}\n[OTHERS]{cleaned_others}[/OTHERS]"
    return packed

# =========================================================================
# 1. 系統全域基礎配置、RWD 響應式樣式與捲軸位置鎖定器
# =========================================================================
st.set_page_config(
    layout="wide",
    page_title="TSRI Lot Tracing System",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
* {
    overflow-anchor: none !important;
}

div[data-baseweb="tab-list"] {
    overflow-x: auto !important;
    overflow-y: hidden !important;
    flex-wrap: nowrap !important;
    -webkit-overflow-scrolling: touch;
    scrollbar-width: thin;
    gap: 6px;
}
div[data-baseweb="tab-list"] button {
    white-space: nowrap !important;
    flex-shrink: 0 !important;
}

[data-stale="true"] {
    opacity: 1 !important;
    transition: none !important;
}

.rwd-table-scroll {
    width: 100%;
    overflow-x: auto;
    -webkit-overflow-scrolling: touch;
    margin-top: 8px;
    margin-bottom: 12px;
    border-radius: 6px;
}

.ksr-legend {
    font-size: 13px;
    line-height: 1.6;
    font-weight: bold;
}
.ksr-title {
    font-size: 30px;
    font-weight: bold;
    color: #b30000;
    text-align: center;
    line-height: 1.2;
    padding-bottom: 2px;
}
.ksr-divider {
    border-bottom: 3px solid #b8860b;
    margin-top: 4px;
    margin-bottom: 16px;
}

div[data-testid="stSelectbox"]:has(input[aria-label="ksr_tech_filter"]) div[data-baseweb="select"] > div,
div[data-testid="stSelectbox"]:has(input[aria-label="ksr_shuttle_filter"]) div[data-baseweb="select"] > div,
div[data-testid="stSelectbox"]:has(input[aria-label="bank_shuttle_filter"]) div[data-baseweb="select"] > div,
div[data-testid="stSelectbox"]:has(input[aria-label="shipped_shuttle_filter"]) div[data-baseweb="select"] > div,
.ksr-compact-filter div[data-baseweb="select"] > div {
    min-height: 32px !important;
    height: 32px !important;
    font-size: 13px !important;
    padding-top: 0px !important;
    padding-bottom: 0px !important;
}

.mobile-swipe-hint {
    display: none;
    font-size: 12px;
    color: #6c757d;
    margin-bottom: 6px;
}

@media screen and (max-width: 768px) {
    .block-container {
        padding-top: 2.2rem !important;
        padding-left: 0.75rem !important;
        padding-right: 0.75rem !important;
        padding-bottom: 2rem !important;
    }
    .app-main-title {
        font-size: 18px !important;
        padding-top: 0.4rem !important;
        padding-bottom: 0.5rem !important;
    }
    div[role="dialog"] {
        width: 96vw !important;
        max-width: 96vw !important;
        margin: 0 auto !important;
    }
    .stButton > button {
        min-height: 42px !important;
        font-size: 15px !important;
    }
    div[role="radiogroup"] {
        gap: 8px !important;
        flex-wrap: wrap !important;
    }
    .ksr-title {
        font-size: 22px;
        margin: 4px 0;
    }
    .ksr-legend {
        display: flex;
        gap: 12px;
        flex-wrap: wrap;
        justify-content: center;
        font-size: 12px;
    }
    .ksr-legend br {
        display: none;
    }
    .mobile-swipe-hint {
        display: block;
    }
}
</style>
""", unsafe_allow_html=True)

components.html(
    """
    <script>
    (function() {
        try {
            const pWin = window.parent;
            const pDoc = pWin.document;
            if (pWin.__tsriScrollKeeperInstalled) return;
            pWin.__tsriScrollKeeperInstalled = true;

            function getScroller() {
                return pDoc.querySelector('section.main') || pDoc.querySelector('[data-testid="stAppViewContainer"]') || pDoc.scrollingElement || pDoc.documentElement;
            }

            let savedTop = 0;
            let lastInteractTime = 0;
            let isTabSwitch = false;

            const recordPos = (e) => {
                if (e && e.target && e.target.closest && e.target.closest('[data-baseweb="tab-list"]')) {
                    isTabSwitch = true;
                    savedTop = 0;
                    return;
                }
                isTabSwitch = false;
                const sc = getScroller();
                if (sc && sc.scrollTop > 0) {
                    savedTop = sc.scrollTop;
                }
                lastInteractTime = Date.now();
            };

            pDoc.addEventListener('pointerdown', recordPos, true);
            pDoc.addEventListener('keydown', recordPos, true);

            const observer = new MutationObserver(() => {
                if (isTabSwitch) return;
                if (Date.now() - lastInteractTime < 1800 && savedTop > 15) {
                    const sc = getScroller();
                    if (sc && sc.scrollTop < 10) {
                        sc.scrollTop = savedTop;
                        requestAnimationFrame(() => {
                            if (sc.scrollTop < 10) sc.scrollTop = savedTop;
                        });
                    }
                }
            });

            observer.observe(pDoc.body, { childList: true, subtree: true });

            function triggerCcBtn(targetKey, targetLbl) {
                if (targetKey) {
                    const directBtn = pDoc.querySelector('.st-key-' + targetKey + ' button');
                    if (directBtn) {
                        directBtn.click();
                        return true;
                    }
                }
                if (targetLbl) {
                    const btns = pDoc.querySelectorAll('button');
                    for (const b of btns) {
                        const txt = (b.textContent || b.innerText || '').trim();
                        if (txt === targetLbl) {
                            b.click();
                            return true;
                        }
                    }
                }
                return false;
            }

            if (pWin.__ccRowClickHandler) {
                pDoc.removeEventListener('click', pWin.__ccRowClickHandler, true);
            }
            pWin.__ccRowClickHandler = function(e) {
                if (!e || !e.target || !e.target.closest) return;
                const rptBtn = e.target.closest('.cc-rpt-dl-btn[data-cc-target-key], .cc-rpt-dl-btn[data-cc-target-lbl], .cc-crpt-dl-btn[data-cc-target-key], .cc-crpt-dl-btn[data-cc-target-lbl]');
                if (rptBtn) {
                    e.preventDefault();
                    e.stopPropagation();
                    triggerCcBtn(rptBtn.getAttribute('data-cc-target-key'), rptBtn.getAttribute('data-cc-target-lbl'));
                    return;
                }
                if (e.target.closest('.cc-no-row-open')) return;

                // 1. 直接點擊 Module 總表的機台色塊 (Pill) -> 切換 Module 並開啟該機台 NotePad
                const pill = e.target.closest('.cc-tool-pill[data-cc-target-key], .cc-tool-pill[data-cc-target-lbl]');
                if (pill) {
                    e.preventDefault();
                    e.stopPropagation();
                    triggerCcBtn(pill.getAttribute('data-cc-target-key'), pill.getAttribute('data-cc-target-lbl'));
                    return;
                }

                // 2. 點擊 Module 總表的核取方塊或整列 -> 即時切換勾選狀態並於下方展開該模組機台明細
                const modTr = e.target.closest('tr.cc-mod-sum-tr[data-cc-target-key], tr.cc-mod-sum-tr[data-cc-target-lbl]');
                if (modTr) {
                    e.preventDefault();
                    e.stopPropagation();
                    const chk = modTr.querySelector('.cc-ms-chk');
                    const wasChecked = chk && chk.classList.contains('checked');
                    const tbl = modTr.closest('table.cc-mod-sum-table');
                    if (tbl) {
                        tbl.querySelectorAll('.cc-ms-chk').forEach(el => el.classList.remove('checked'));
                    }
                    if (chk && !wasChecked) {
                        chk.classList.add('checked');
                    }
                    triggerCcBtn(modTr.getAttribute('data-cc-target-key'), modTr.getAttribute('data-cc-target-lbl'));
                    return;
                }

                // 3. 點擊下方機台明細表列 -> 若無反白選取文字則開啟 NotePad
                const tr = e.target.closest('tr.cc-clickable-tr');
                if (tr) {
                    const sel = pWin.getSelection ? pWin.getSelection().toString() : '';
                    if (sel && sel.length > 0) return;
                    triggerCcBtn(tr.getAttribute('data-cc-target-key'), tr.getAttribute('data-cc-btn'));
                }
            };
            pDoc.addEventListener('click', pWin.__ccRowClickHandler, true);

            // 每週六中午 12:00 (台灣時間 UTC+8) 若畫面維持開啟，自動觸發刷新以即時歸零本週停機時數
            if (!pWin.__ccSatNoonTimerInstalled) {
                pWin.__ccSatNoonTimerInstalled = true;
                function scheduleNextSatNoonRefresh() {
                    const nowUtcMs = Date.now();
                    const twMs = nowUtcMs + 8 * 3600 * 1000;
                    const twDate = new Date(twMs);
                    const wd = twDate.getUTCDay(); // 0=Sun .. 6=Sat
                    let daysUntilSat = (6 - wd + 7) % 7;
                    const targetTw = new Date(twMs);
                    targetTw.setUTCDate(twDate.getUTCDate() + daysUntilSat);
                    targetTw.setUTCHours(12, 0, 2, 0);
                    if (targetTw.getTime() <= twMs) {
                        targetTw.setUTCDate(targetTw.getUTCDate() + 7);
                    }
                    const waitMs = Math.min(targetTw.getTime() - twMs, 2147483000);
                    setTimeout(() => {
                        if (Date.now() + 8 * 3600 * 1000 >= targetTw.getTime() - 1000) {
                            const refBtn = pDoc.querySelector('.st-key-case_center_refresh button');
                            if (refBtn) {
                                refBtn.click();
                            } else {
                                pWin.location.reload();
                            }
                        }
                        scheduleNextSatNoonRefresh();
                    }, waitMs);
                }
                scheduleNextSatNoonRefresh();
            }
        } catch (err) {}
    })();
    </script>
    """,
    height=1,
)

if "search_wafer_id_history" not in st.session_state:
    st.session_state.search_wafer_id_history = ""

if "_pending_sync_history_wid" not in st.session_state:
    st.session_state._pending_sync_history_wid = None

if "ongoing_table_ver" not in st.session_state:
    st.session_state.ongoing_table_ver = 0

if "ongoing_dialog_open" not in st.session_state:
    st.session_state.ongoing_dialog_open = False

if "upload_working_df" not in st.session_state:
    st.session_state.upload_working_df = None

if "upload_editor_ver" not in st.session_state:
    st.session_state.upload_editor_ver = 0

if "upload_route_sync_token" not in st.session_state:
    st.session_state.upload_route_sync_token = ""

if "last_uploaded_file_sig" not in st.session_state:
    st.session_state.last_uploaded_file_sig = None

if "case_selected_module" not in st.session_state:
    st.session_state.case_selected_module = "LIT"

if "case_center_view_mode" not in st.session_state:
    st.session_state.case_center_view_mode = "機況"

if "case_tool_table_ver" not in st.session_state:
    st.session_state.case_tool_table_ver = 0

if "case_notepad_open" not in st.session_state:
    st.session_state.case_notepad_open = False

if "case_pasted_img_map" not in st.session_state:
    st.session_state.case_pasted_img_map = {}

if "case_last_paste_token" not in st.session_state:
    st.session_state.case_last_paste_token = ""

st.markdown("<div class='app-main-title' style='font-size: 20px; font-weight: bold; padding-top: 0.2rem; padding-bottom: 0.8rem;'>TSRI Lot Tracing System</div>", unsafe_allow_html=True)

MY_ORGANIZATION_GAS_URL = "https://script.google.com/macros/s/AKfycbxSpHeSlbCyMgn0cH60fh62eM_nYoaCwkSCZF1UJMTeC-3z1wQJ1RVLXge1kvzadmKM/exec"
SPREADSHEET_ID = "1RQt29KIb4rkVo4A-Y3GouMAezYEBakb1q283d1sgdZU"

# =========================================================================
# 1.2 樂觀即時更新與背景非同步試算表同步引擎 (Optimistic UI & Background Cloud Sync)
#     按下儲存或過站後 0 秒即時更新畫面，所有 Google Sheets 寫入皆於背景執行緒排隊完成
# =========================================================================
@st.cache_resource
def _get_bg_sync_manager():
    return {
        "lock": threading.Lock(),
        "executor": concurrent.futures.ThreadPoolExecutor(max_workers=1),
        "pending_count": 0,
        "errors": [],
        "sheet_overrides": {},      # sheet_name -> (ts_float, df_patched)
        "dirty_sheets": set(),      # 背景寫入完成後標記需於下次讀取時自動背景刷新之分頁
        "refreshing_sheets": set(),
        "weekly_reset_keys": set(), # 記錄本週六 12:00 週期已自動同步歸零至雲端之 (cycle_str, db_key)
    }

def get_optimistic_sheet_df(sheet_name):
    mgr = _get_bg_sync_manager()
    with mgr["lock"]:
        entry = mgr["sheet_overrides"].get(sheet_name)
    if not entry:
        return None
    _, df_ov = entry
    return df_ov

def set_optimistic_sheet_df(sheet_name, df_new):
    mgr = _get_bg_sync_manager()
    cp = df_new.copy()
    with mgr["lock"]:
        mgr["sheet_overrides"][sheet_name] = (time.time(), cp)
    st.session_state[f"_last_good_df_{sheet_name}"] = cp
    st.session_state.pop("_cc_assembled_cache", None)

def clear_all_caches_and_overrides():
    """使用者手動點擊 Refresh Data 時強制清空本地暫存與快取，重新從 Google Sheets 拉取最新狀態"""
    mgr = _get_bg_sync_manager()
    with mgr["lock"]:
        mgr["sheet_overrides"].clear()
        mgr["dirty_sheets"].clear()
    st.session_state.pop("_cc_assembled_cache", None)
    st.cache_data.clear()

def _trigger_silent_sheet_revalidation(sheet_name):
    """當背景寫入完成且佇列歸零時，於背景靜默重抓最新 Google CSV 並無縫替換快取，完全不卡前端"""
    mgr = _get_bg_sync_manager()
    with mgr["lock"]:
        if sheet_name in mgr["refreshing_sheets"]:
            return
        mgr["refreshing_sheets"].add(sheet_name)

    def _bg_fetch():
        try:
            time.sleep(1.5)
            with mgr["lock"]:
                if mgr["pending_count"] > 0:
                    return
            _download_sheet_from_google.clear()
            fresh_df = _download_sheet_from_google(sheet_name)
            if fresh_df is not None and (not fresh_df.empty or len(fresh_df.columns) > 1):
                with mgr["lock"]:
                    if mgr["pending_count"] == 0:
                        mgr["sheet_overrides"][sheet_name] = (time.time() - 30.0, fresh_df.copy())
                        mgr["dirty_sheets"].discard(sheet_name)
        except Exception:
            pass
        finally:
            with mgr["lock"]:
                mgr["refreshing_sheets"].discard(sheet_name)

    threading.Thread(target=_bg_fetch, daemon=True).start()

def enqueue_background_cloud_job(label, job_fn, affected_sheets=()):
    """將耗時的圖床上傳與 Google Apps Script 請求丟入單一序列背景佇列，立即釋放前端 UI"""
    mgr = _get_bg_sync_manager()
    with mgr["lock"]:
        mgr["pending_count"] += 1

    def _runner():
        err_msg = ""
        try:
            err_msg = job_fn() or ""
        except Exception as exc:
            err_msg = str(exc)
        finally:
            trigger_list = []
            with mgr["lock"]:
                mgr["pending_count"] = max(0, mgr["pending_count"] - 1)
                if err_msg:
                    mgr["errors"].append(f"[{label}] {err_msg}")
                    mgr["sheet_overrides"].clear()
                else:
                    for sh in affected_sheets:
                        if sh in mgr["sheet_overrides"]:
                            _, cur_df = mgr["sheet_overrides"][sh]
                            mgr["sheet_overrides"][sh] = (time.time(), cur_df)
                        mgr["dirty_sheets"].add(sh)
                    if mgr["pending_count"] == 0:
                        trigger_list = list(mgr["dirty_sheets"])
            for sh_reval in trigger_list:
                _trigger_silent_sheet_revalidation(sh_reval)

    mgr["executor"].submit(_runner)

def render_bg_sync_feedback():
    """在畫面角落以不佔空間的 Toast 顯示即時更新通知，若背景同步失敗則自動彈出醒目紅色警示"""
    msg = st.session_state.pop("_instant_toast_msg", None)
    if msg:
        try:
            st.toast(msg, icon="⚡")
        except Exception:
            pass
    mgr = _get_bg_sync_manager()
    errs_to_show = []
    with mgr["lock"]:
        if mgr["errors"]:
            errs_to_show = list(mgr["errors"])
            mgr["errors"].clear()
    for em in errs_to_show:
        st.error(f"⚠️ 背景同步至雲端試算表時發生異常：{em}（請點擊 Refresh Data 重新確認雲端資料）")

def clean_step(val):
    s = str(val).strip()
    if not s or s in ["nan", "NaN", "None"]:
        return ""
    try:
        f_val = float(s)
        if abs(f_val - round(f_val)) < 1e-6:
            return str(int(round(f_val)))
        else:
            return f"{f_val:.2f}"
    except Exception:
        if s.endswith(".0"):
            return s[:-2]
        return s

def gas_safe_step(val):
    s = str(val).strip()
    try:
        f = round(float(s), 2)
        if f.is_integer():
            return str(int(f))
        return str(f)
    except Exception:
        return s

def extract_lot_id_tag(wid):
    s = str(wid).strip()
    m = re.search(r'(lot\s*\d+)', s, re.IGNORECASE)
    if m:
        num = re.findall(r'\d+', m.group(1))[0]
        return f"Lot{num}"
    if "-" in s:
        return s.split("-")[0].strip()
    return ""

def normalize_date_str(raw_val, allow_fallback_text=False):
    s = str(raw_val).strip()
    if not s or s.upper() in ["NAN", "NONE", "BANK", "HOLD", "INPR", "SCRP", "SKIP"]:
        return ""
    date_token = s.split(" ")[0].strip()
    m = re.match(r'^(\d{4})[-/\.](\d{1,2})[-/\.](\d{1,2})$', date_token)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{y:04d}-{mo:02d}-{d:02d}"
    try:
        dt = pd.to_datetime(s)
        if pd.notna(dt):
            return dt.strftime("%Y-%m-%d")
    except Exception:
        pass
    if allow_fallback_text:
        return s
    return date_token

def find_est_ship_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if any(k in cl for k in ["預計出貨", "預估出貨", "出貨日", "est. ship", "est ship", "estimated ship", "ship date", "delivery"]):
            return c
    return None

def find_tech_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if cl in ["tech.", "tech", "technology"]:
            return c
    for c in columns:
        cl = str(c).strip().lower()
        if "tech" in cl:
            return c
    return None

def find_log_record_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if cl in ["action record", "hold note", "hold_note"]:
            return c
    for c in columns:
        cl = str(c).strip().lower()
        if "action record" in cl or "hold note" in cl:
            return c
    return "Action Record"

def find_mother_record_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if cl in ["action record", "hold note", "hold_note"]:
            return c
    for c in columns:
        cl = str(c).strip().lower()
        if "action record" in cl or "hold note" in cl:
            return c
    return None

def find_defect_desc_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if cl in ["defect description", "defect_description", "defect desc"]:
            return c
    for c in columns:
        cl = str(c).strip().lower()
        if "defect description" in cl or "defect_description" in cl:
            return c
    return None

def find_rework_col(columns):
    for c in columns:
        cl = str(c).strip().lower()
        if cl in ["rework次數", "rework 次數", "rework count", "rework_count", "rework"]:
            return c
    for c in columns:
        cl = str(c).strip().lower()
        if "rework" in cl:
            return c
    return None

def parse_rework_int(raw_val):
    s = str(raw_val if raw_val is not None else "").strip()
    if not s or s.lower() in ("nan", "none"):
        return 0
    m = re.search(r"\d+", s)
    return int(m.group(0)) if m else 0

def extract_first_non_empty(w_group, col_name):
    if not col_name or col_name not in w_group.columns:
        return ""
    for _, r in w_group.iterrows():
        v = str(r.get(col_name, "")).strip()
        if v and v.lower() not in ["nan", "none"]:
            return v
    return ""

def extract_wafer_tech(w_group, tech_col):
    return extract_first_non_empty(w_group, tech_col)

def is_tsv15_wafer(tech_str, w_group=None, step_col="Step"):
    t_clean = str(tech_str).strip().upper().replace(" ", "")
    if "1.5" in t_clean or "2.0" in t_clean:
        return True
    if "1.0" in t_clean:
        return False
    if w_group is not None and step_col in w_group.columns:
        max_num = 0
        for s in w_group[step_col]:
            cs = clean_step(s)
            if "." in cs:
                return True
            nums = re.findall(r'\d+', cs)
            if nums:
                v = int(nums[0])
                if v > max_num:
                    max_num = v
        if max_num > 92:
            return True
    return False

def get_total_target_steps(tech_str, w_group=None, step_col="Step"):
    if is_tsv15_wafer(tech_str, w_group, step_col):
        return 116
    return 92

def normalize_tech_category(tech_str, is_15):
    t_raw = str(tech_str).strip()
    t_up = t_raw.upper().replace(" ", "")
    if "1.5" in t_up and "2.0" in t_up:
        return "TSV1.5+TSV2.0"
    if "2.0" in t_up:
        return "TSV2.0"
    if "1.5" in t_up:
        return "TSV1.5"
    if "1.0" in t_up:
        return "TSV1.0"
    if t_raw:
        return t_raw
    return "TSV1.5" if is_15 else "TSV1.0"

def optional_fragment(func):
    if hasattr(st, "fragment"):
        return st.fragment(func)
    if hasattr(st, "experimental_fragment"):
        return st.experimental_fragment(func)
    return func

@st.cache_resource
def _get_http_session():
    sess = requests.Session()
    sess.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    })
    adapter = requests.adapters.HTTPAdapter(pool_connections=10, pool_maxsize=10)
    sess.mount("https://", adapter)
    return sess

@st.cache_data(show_spinner=False)
def _discover_sheet_gid_map():
    sess = _get_http_session()
    gid_map = {"route_template": "0"}
    try:
        # 僅抓取超輕量 htmlview (比 /edit 快 5 倍以上)
        resp = sess.get(f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/htmlview", timeout=6)
        if resp.status_code == 200:
            txt = resp.text
            for m in re.finditer(r'name:\s*"([^"]+)"[^}]*?gid:\s*"(\d+)"', txt):
                gid_map[m.group(1).strip().lower()] = m.group(2)
            for m in re.finditer(r'"sheetId":(\d+),"title":"([^"]+)"', txt):
                gid_map[m.group(2).strip().lower()] = m.group(1)
    except Exception:
        pass
    return gid_map

@st.cache_data(show_spinner=False)
def _download_sheet_from_google(sheet_name="route_template"):
    sess = _get_http_session()
    clean_target = str(sheet_name).strip()
    enc_sheet = requests.utils.quote(clean_target)
    candidate_urls = []

    if clean_target == "route_template":
        candidate_urls.append(f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/export?format=csv&gid=0")
    else:
        gid_map = _discover_sheet_gid_map()
        matched_gid = gid_map.get(clean_target.lower())
        if not matched_gid:
            for k_name, v_gid in gid_map.items():
                if clean_target.lower() in k_name or k_name in clean_target.lower():
                    matched_gid = v_gid
                    break

        # 🎯 關鍵加速：若選用分頁 (`case_center` / `SPC Viewer`) 尚未在試算表中建立，直接快取回傳空表
        if clean_target.lower() in ("case_center", "spc viewer") and not matched_gid and len(gid_map) > 1:
            return pd.DataFrame()

        if matched_gid:
            candidate_urls.append(f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/export?format=csv&gid={matched_gid}")

        candidate_urls.append(f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/gviz/tq?tqx=out:csv&headers=1&sheet={enc_sheet}")

    last_err = ""
    for url in candidate_urls:
        try:
            response = sess.get(url, timeout=12)
            if response.status_code == 200:
                head_sample = response.text[:300].lstrip().lower()
                if head_sample.startswith("<!doctype html") or head_sample.startswith("<html"):
                    last_err = "試算表共用權限受阻（回傳了 Google 登入頁），請確認試算表權限設為「知道連結的任何人皆可檢視」"
                    break

                df_data = pd.read_csv(StringIO(response.text), dtype=str, na_filter=False)
                if df_data.empty and len(df_data.columns) <= 1:
                    if clean_target.lower() in ("case_center", "spc viewer"):
                        return pd.DataFrame()
                    last_err = f"分頁 `{sheet_name}` 目前無資料或分頁名稱不符"
                    continue

                cols_clean = [str(c).strip().replace('\n', '').replace('\r', '') for c in df_data.columns]
                if clean_target == "wafer_status":
                    cols_lower = [c.lower() for c in cols_clean]
                    if not any("action" == c or "action record" == c or "hold note" == c for c in cols_lower):
                        last_err = f"分頁 `{sheet_name}` 欄位結構不符: {cols_clean[:5]}"
                        continue
                elif clean_target.lower() == "case_center":
                    cols_lower = [c.lower() for c in cols_clean]
                    if not any("tool id" == c or "tool record" == c or "機台紀錄" == c for c in cols_lower):
                        return pd.DataFrame()
                elif clean_target.lower() == "spc viewer":
                    cols_lower = [c.lower() for c in cols_clean]
                    if not any(c in ("group", "pt_1", "wafer_id", "wafer id") for c in cols_lower):
                        return pd.DataFrame()

                df_data.columns = cols_clean
                for col in df_data.columns:
                    df_data[col] = df_data[col].str.strip()
                    df_data[col] = df_data[col].replace({"nan": "", "NaN": "", "None": ""})
                return df_data
            else:
                if clean_target.lower() in ("case_center", "spc viewer") and response.status_code in [400, 404]:
                    return pd.DataFrame()
                last_err = f"Google 伺服器回傳 HTTP {response.status_code}"
        except Exception as e:
            last_err = f"網路連線逾時或異常 ({e})"

    if clean_target.lower() in ("case_center", "spc viewer"):
        return pd.DataFrame()
    raise RuntimeError(last_err)

def prefetch_all_sheets_parallel():
    """首次載入或按下 Refresh 時，使用多執行緒同時平行下載尚未有本地即時快取的分頁"""
    _discover_sheet_gid_map()
    targets = [
        sh for sh in ("route_template", "wafer_status", "case_center", "SPC Viewer")
        if get_optimistic_sheet_df(sh) is None
    ]
    if not targets:
        return
    with concurrent.futures.ThreadPoolExecutor(max_workers=len(targets)) as ex:
        futs = [ex.submit(_download_sheet_from_google, sh) for sh in targets]
        for f in futs:
            try:
                f.result()
            except Exception:
                pass

def fetch_route_data_via_csv(sheet_name="route_template"):
    ov_df = get_optimistic_sheet_df(sheet_name)
    if ov_df is not None:
        st.session_state[f"_last_good_df_{sheet_name}"] = ov_df
        return ov_df, "Connected"
    backup_key = f"_last_good_df_{sheet_name}"
    try:
        df = _download_sheet_from_google(sheet_name)
        st.session_state[backup_key] = df
        return df, "Connected"
    except Exception as e:
        err_msg = str(e)
        if backup_key in st.session_state and not st.session_state[backup_key].empty:
            return st.session_state[backup_key], f"Cached ({err_msg})"
        return pd.DataFrame(), err_msg

def _apply_optimistic_route_and_log_patch(
    w_id,
    s_no,
    col_updates=None,
    action_name="",
    comment_str="",
    now_str="",
    jump_step="",
    avail_steps=None,
    spc_val="",
    rework_count_val="",
):
    """在本地記憶體即時套用母表 (route_template) 與歷史紀錄 (wafer_status) 變更，使畫面 0 延遲反應最新貨況"""
    eff_rw_for_log = str(rework_count_val or "").strip()
    df_r_cur, _ = fetch_route_data_via_csv("route_template")
    if df_r_cur is not None and not df_r_cur.empty:
        df_r = df_r_cur.copy()
        w_col = next((c for c in df_r.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
        s_col = next((c for c in df_r.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
        fco_col = next((c for c in df_r.columns if "check out" in str(c).lower()), "Check out Time")

        if w_col in df_r.columns and s_col in df_r.columns:
            wid_u = str(w_id).strip().upper()
            sno_clean = clean_step(s_no)
            w_mask = df_r[w_col].astype(str).str.strip().str.upper() == wid_u
            s_cleaned_series = df_r[s_col].apply(clean_step)
            row_mask = w_mask & (s_cleaned_series == sno_clean)

            if col_updates:
                for c_k, c_v in col_updates.items():
                    if c_k not in df_r.columns and str(c_k).strip().lower() in (
                        "defect description", "spc result", "spc_result", "result", "rework次數", "rework 次數", "rework count"
                    ):
                        df_r[c_k] = ""
                    if c_k in df_r.columns:
                        df_r.loc[row_mask, c_k] = str(c_v).strip()

            act_u = str(action_name or "").strip().upper()
            rw_col_r = find_rework_col(df_r.columns)
            if fco_col in df_r.columns and act_u:
                if act_u == "CHECK OUT":
                    df_r.loc[row_mask, fco_col] = now_str
                elif act_u == "HOLD":
                    df_r.loc[row_mask, fco_col] = "HOLD"
                elif act_u in ("UNHOLD", "UNSCRAP", "KICK OFF"):
                    df_r.loc[row_mask, fco_col] = ""
                elif act_u == "BANK":
                    df_r.loc[row_mask, fco_col] = "BANK"
                elif act_u in ("SCRAP", "SCRP"):
                    df_r.loc[row_mask, fco_col] = "SCRP"
                elif act_u == "REWORK":
                    if not rw_col_r:
                        df_r["Rework次數"] = ""
                        rw_col_r = "Rework次數"
                    hn_col_r = find_mother_record_col(df_r.columns)
                    avail_c = [clean_step(x) for x in (avail_steps or [])]
                    tgt_c = clean_step(jump_step) or sno_clean
                    if sno_clean in avail_c and tgt_c in avail_c:
                        c_i = avail_c.index(sno_clean)
                        t_i = avail_c.index(tgt_c)
                        lo_i, hi_i = min(t_i, c_i), max(t_i, c_i)
                        steps_rw_set = set(avail_c[lo_i : hi_i + 1])
                    else:
                        steps_rw_set = {sno_clean, tgt_c}

                    max_rw_seen = 0
                    for idx_rw in df_r.index[w_mask & s_cleaned_series.isin(steps_rw_set)]:
                        cur_fco_u = str(df_r.at[idx_rw, fco_col]).strip().upper()
                        if cur_fco_u != "SKIP":
                            df_r.at[idx_rw, fco_col] = ""
                            nxt_rw = parse_rework_int(df_r.at[idx_rw, rw_col_r]) + 1
                            df_r.at[idx_rw, rw_col_r] = str(nxt_rw)
                            if nxt_rw > max_rw_seen:
                                max_rw_seen = nxt_rw
                        if clean_step(df_r.at[idx_rw, s_col]) == sno_clean and hn_col_r and cur_fco_u == "HOLD":
                            df_r.at[idx_rw, hn_col_r] = ""
                    if not eff_rw_for_log and max_rw_seen > 0:
                        eff_rw_for_log = str(max_rw_seen)
                elif act_u == "JUMP / SKIP STAGE" and avail_steps:
                    avail_c = [clean_step(x) for x in avail_steps]
                    tgt_c = clean_step(jump_step)
                    if sno_clean in avail_c and tgt_c in avail_c:
                        c_i = avail_c.index(sno_clean)
                        t_i = avail_c.index(tgt_c)
                        if t_i < c_i:
                            steps_to_clear = set(avail_c[t_i : c_i + 1])
                            df_r.loc[w_mask & s_cleaned_series.isin(steps_to_clear), fco_col] = ""
                        elif t_i > c_i:
                            steps_to_skip = set(avail_c[c_i : t_i])
                            df_r.loc[w_mask & s_cleaned_series.isin(steps_to_skip), fco_col] = "SKIP"

            if not eff_rw_for_log and rw_col_r and rw_col_r in df_r.columns and row_mask.any():
                cur_rw_cell = str(df_r.loc[row_mask, rw_col_r].iloc[0]).strip()
                if cur_rw_cell:
                    eff_rw_for_log = cur_rw_cell

            set_optimistic_sheet_df("route_template", df_r)

    # 同步附加一筆即時歷史紀錄至本地 wafer_status，讓 Wafer History / Hold Note / Rework次數 立即顯示
    if action_name:
        df_l_cur, _ = fetch_route_data_via_csv("wafer_status")
        if df_l_cur is None or len(df_l_cur.columns) == 0:
            df_l = pd.DataFrame(columns=["Wafer ID", "Step", "Action", "Check out Time", "Action Record", "SPC data", "Rework次數"])
        else:
            df_l = df_l_cur.copy()

        lw_cols = [c for c in df_l.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
        ls_col = next((c for c in df_l.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
        la_col = next((c for c in df_l.columns if str(c).strip().lower() == "action"), "Action")
        lt_col = next((c for c in df_l.columns if "check out" in str(c).lower()), "Check out Time")
        lh_col = find_log_record_col(df_l.columns)
        lrw_col = find_rework_col(df_l.columns)
        if not lrw_col and (str(action_name).strip().upper() == "REWORK" or eff_rw_for_log):
            df_l["Rework次數"] = ""
            lrw_col = "Rework次數"

        new_log = {c: "" for c in df_l.columns}
        if lw_cols:
            new_log[lw_cols[0]] = str(w_id).strip()
        if ls_col in df_l.columns:
            new_log[ls_col] = clean_step(s_no)
        if la_col in df_l.columns:
            act_disp = "Skip" if action_name == "Jump / Skip Stage" else action_name
            new_log[la_col] = act_disp
        if lt_col in df_l.columns:
            new_log[lt_col] = now_str
        if lh_col in df_l.columns and comment_str:
            new_log[lh_col] = comment_str
        if "SPC data" in df_l.columns and spc_val:
            new_log["SPC data"] = spc_val
        if lrw_col and lrw_col in df_l.columns and eff_rw_for_log:
            new_log[lrw_col] = eff_rw_for_log

        df_l = pd.concat([df_l, pd.DataFrame([new_log])], ignore_index=True)
        set_optimistic_sheet_df("wafer_status", df_l)

def _run_sequential_gas_urls(urls_list):
    """背景依序發送 GAS GET 更新請求，回傳錯誤訊息 (若全數成功則回傳空字串)"""
    sess = requests.Session()
    for u in urls_list:
        res = sess.get(u, timeout=25, allow_redirects=True)
        if res.status_code not in [200, 302]:
            return f"HTTP {res.status_code}: {res.text[:160]}"
        if "Error" in res.text or "Exception" in res.text or "找不到對應的 Wafer ID 與 Step" in res.text:
            return f"GAS 回應異常: {res.text[:160]}"
    return ""

# 1. 供 Ongoing / KSR 抓取目前有效 HOLD / SCRP 備註 (向量化高速版，取代緩慢的 iterrows)
def build_log_hold_note_map(df_logs):
    hold_map = {}
    if df_logs is None or df_logs.empty:
        return hold_map
    lw_cols = [c for c in df_logs.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
    ls_col = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
    lh_col = find_log_record_col(df_logs.columns)
    la_col = next((c for c in df_logs.columns if str(c).strip().lower() == "action"), "Action")
    if lw_cols and ls_col in df_logs.columns and lh_col in df_logs.columns and la_col in df_logs.columns:
        lw_col = lw_cols[0]
        w_vals = df_logs[lw_col].tolist()
        s_vals = df_logs[ls_col].tolist()
        a_vals = df_logs[la_col].tolist()
        n_vals = df_logs[lh_col].tolist()
        for wv, sv, av, nv in zip(w_vals, s_vals, a_vals, n_vals):
            act_v = str(av).strip().upper()
            if act_v in ["HOLD", "SCRAP", "SCRP"]:
                note_v = str(nv).strip()
                if note_v:
                    hold_map[(str(wv).strip().upper(), clean_step(sv))] = note_v
            elif act_v in ["UNHOLD", "UNSCRAP", "REWORK"]:
                hold_map.pop((str(wv).strip().upper(), clean_step(sv)), None)
    return hold_map

# 2. 供 Wafer History 依 Step 號碼從 wafer_status 對應讀取所有 Action Record (高速 zip 版)
def build_step_action_record_map(df_logs, target_wafer_id):
    rec_map = {}
    if df_logs is None or df_logs.empty or not str(target_wafer_id).strip():
        return rec_map
    lw_cols = [c for c in df_logs.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
    ls_col = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
    lh_col = find_log_record_col(df_logs.columns)
    if not lw_cols or ls_col not in df_logs.columns or lh_col not in df_logs.columns:
        return rec_map
    lw_col = lw_cols[0]
    wid_u = str(target_wafer_id).strip().upper()
    sub_logs = df_logs[df_logs[lw_col].str.upper() == wid_u]
    for sv, nv in zip(sub_logs[ls_col].tolist(), sub_logs[lh_col].tolist()):
        note_v = strip_tool_log_tags_for_plain_table(str(nv).strip())
        if note_v:
            s_key = clean_step(sv)
            if s_key:
                rec_map[s_key] = note_v
    return rec_map

def make_auto_dismiss_dialog(title, width="large"):
    try:
        return st.dialog(title, width=width, on_dismiss="rerun")
    except TypeError:
        return st.dialog(title, width=width)

# =========================================================================
# 1.5 純向量無背景 Process Flow SVG 產生器
# =========================================================================
@st.cache_data(show_spinner=False)
def build_process_flow_svgs():
    C_SI = "#4A90D9"
    C_OX = "#92D050"
    C_M1 = "#BFBFBF"
    C_GLUE = "#D9D9D9"
    C_GLASS = "#DDEBF7"
    C_PR = "#E69CEB"
    C_LINER = "#FFFF00"
    C_SEED = "#ED7D31"
    C_CU = "#FFC000"
    C_STUD = "#F8CBAD"
    C_SN = "#BFBFBF"
    C_TAPE = "#4FC3F7"
    C_BLUE_TXT = "#0000EE"

    def rct(x, y, w, h, fill, sw=1.1, dash=""):
        d = f' stroke-dasharray="{dash}"' if dash else ""
        return f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="{fill}" stroke="#000" stroke-width="{sw}"{d}/>'

    def poly(pts, fill, sw=1.1):
        pts_str = " ".join(f"{px:.1f},{py:.1f}" for px, py in pts)
        return f'<polygon points="{pts_str}" fill="{fill}" stroke="#000" stroke-width="{sw}" stroke-linejoin="miter"/>'

    def txt(x, y, s, sz=10, col="#000", bold=True, rot=0, anchor="middle"):
        fw = "bold" if bold else "normal"
        tf = f' transform="rotate({rot} {x:.1f} {y:.1f})"' if rot else ""
        return f'<text x="{x:.1f}" y="{y:.1f}" text-anchor="{anchor}" dominant-baseline="central" font-size="{sz}" font-weight="{fw}" fill="{col}" font-family="sans-serif"{tf}>{s}</text>'

    def sub_txt(x, y, prefix, sub, suffix, sz=14):
        return (
            f'<text x="{x:.1f}" y="{y:.1f}" text-anchor="middle" font-size="{sz}" font-weight="bold" fill="#000" font-family="sans-serif">'
            f'{prefix}<tspan dy="4" font-size="{int(sz*0.72)}">{sub}</tspan><tspan dy="-4">{suffix}</tspan></text>'
        )

    def sup_sub_txt(x, y, p1, sup, p2, sub, p3, sz=14):
        return (
            f'<text x="{x:.1f}" y="{y:.1f}" text-anchor="middle" font-size="{sz}" font-weight="bold" fill="#000" font-family="sans-serif">'
            f'{p1}<tspan dy="-5" font-size="{int(sz*0.68)}">{sup}</tspan><tspan dy="5">{p2}</tspan>'
            f'<tspan dy="4" font-size="{int(sz*0.72)}">{sub}</tspan><tspan dy="-4">{p3}</tspan></text>'
        )

    def timeline_row(y_line, nodes, x1=45, x2=1145, arr_id="pf-arr"):
        p = [f'<line x1="{x1}" y1="{y_line}" x2="{x2}" y2="{y_line}" stroke="#000" stroke-width="2.5" marker-end="url(#{arr_id})"/>']
        for nx, title_html in nodes:
            p.append(title_html)
            p.append(f'<circle cx="{nx}" cy="{y_line}" r="11" fill="#fff" stroke="#000" stroke-width="2"/>')
        return "".join(p)

    def base_stack(cx, y_m1, w=170, has_glass=True):
        x0 = cx - w / 2.0
        s = [
            rct(x0, y_m1, w, 11, C_M1),
            txt(cx, y_m1 + 5.5, "T18-M1", sz=8.5, col="#fff")
        ]
        if has_glass:
            s.extend([
                rct(x0, y_m1 + 11, w, 9, C_GLUE),
                txt(cx, y_m1 + 15.5, "Glue", sz=8, col="#000"),
                rct(x0, y_m1 + 20, w, 11, C_GLASS),
                txt(cx, y_m1 + 25.5, "Glass", sz=8.5, col="#000")
            ])
        return "".join(s)

    def tsv_pillars_ox_si(cx, y_top, w_tot=170, top_ox="full", si_etch=False, bot_ox_etch=False, ox_col_txt="#fff", bot_ox_col="#fff", si_col="#fff"):
        x0 = cx - w_tot / 2.0
        pw = round(w_tot * 42.0 / 170.0, 1)
        vw = round((w_tot - 3 * pw) / 2.0, 1)
        pxs = [x0, x0 + pw + vw, x0 + 2 * (pw + vw)]
        vxs = [x0 + pw, x0 + 2 * pw + vw]
        y_ox1 = y_top
        y_si = y_top + 14.0
        y_ox2 = y_si + 38.0
        p = []
        if not bot_ox_etch:
            p.append(rct(x0, y_ox2, w_tot, 13, C_OX))
            p.append(txt(cx, y_ox2 + 6.5, "OX", sz=9.5, col=bot_ox_col))
        else:
            for px in pxs:
                p.append(rct(px, y_ox2, pw, 13, C_OX))
                p.append(txt(px + pw / 2.0, y_ox2 + 6.5, "OX", sz=9, col=bot_ox_col))
        if not si_etch:
            p.append(rct(x0, y_si, w_tot, 38, C_SI))
            p.append(txt(cx, y_si + 19, "Si", sz=10, col=si_col))
        else:
            for px in pxs:
                p.append(rct(px, y_si, pw, 38, C_SI))
                p.append(txt(px + pw / 2.0, y_si + 19, "Si", sz=9.5, col=si_col))
        if top_ox == "full":
            p.append(rct(x0, y_ox1, w_tot, 14, C_OX))
            p.append(txt(cx, y_ox1 + 7, "OX", sz=9.5, col=ox_col_txt))
        elif top_ox == "pillars":
            for px in pxs:
                p.append(rct(px, y_ox1, pw, 14, C_OX))
                p.append(txt(px + pw / 2.0, y_ox1 + 7, "OX", sz=9, col=ox_col_txt))
        return "".join(p), pxs, vxs, pw, y_ox1, y_si, y_ox2

    def filled_tsv_core(cx, y_top, has_glass=True, over_cu_h=0, over_label="", has_tpad=False, show_via_label=True):
        x0 = cx - 85.0
        pxs = [x0, x0 + 64.0, x0 + 128.0]
        vxs = [x0 + 42.0, x0 + 106.0]
        p = []
        y_lt = y_top
        y_ox1 = y_top + 6.0
        y_si = y_ox1 + 13.0
        y_ox2 = y_si + 40.0
        y_m1 = y_ox2 + 13.0

        p.append(poly([
            (x0, y_lt), (x0 + 45, y_lt), (x0 + 45, y_m1),
            (x0 + 42, y_m1), (x0 + 42, y_ox1), (x0, y_ox1)
        ], C_LINER, sw=1.0))
        p.append(poly([
            (x0 + 61, y_lt), (x0 + 109, y_lt), (x0 + 109, y_m1), (x0 + 106, y_m1),
            (x0 + 106, y_ox1), (x0 + 64, y_ox1), (x0 + 64, y_m1), (x0 + 61, y_m1)
        ], C_LINER, sw=1.0))
        p.append(poly([
            (x0 + 125, y_lt), (x0 + 170, y_lt), (x0 + 170, y_ox1),
            (x0 + 128, y_ox1), (x0 + 128, y_m1), (x0 + 125, y_m1)
        ], C_LINER, sw=1.0))

        for px in pxs:
            p.append(rct(px, y_ox1, 42, 13, C_OX))
            p.append(txt(px + 21, y_ox1 + 6.5, "OX", sz=9, col="#fff"))
            p.append(rct(px, y_si, 42, 40, C_SI))
            p.append(txt(px + 21, y_si + 20, "Si", sz=9.5, col="#fff"))
            p.append(rct(px, y_ox2, 42, 13, C_OX))
            p.append(txt(px + 21, y_ox2 + 6.5, "OX", sz=9, col="#fff"))

        if over_cu_h > 0:
            y_seed_top = y_lt - 2.2
            y_cu_top = y_seed_top - over_cu_h
            p.append(poly([
                (x0, y_seed_top), (x0 + 47, y_seed_top), (x0 + 47, y_m1 - 2.2), (x0 + 59, y_m1 - 2.2),
                (x0 + 59, y_seed_top), (x0 + 111, y_seed_top), (x0 + 111, y_m1 - 2.2), (x0 + 123, y_m1 - 2.2),
                (x0 + 123, y_seed_top), (x0 + 170, y_seed_top),
                (x0 + 170, y_lt), (x0 + 125, y_lt), (x0 + 125, y_m1), (x0 + 109, y_m1),
                (x0 + 109, y_lt), (x0 + 61, y_lt), (x0 + 61, y_m1), (x0 + 45, y_m1),
                (x0 + 45, y_lt), (x0, y_lt)
            ], C_SEED, sw=0.8))
            p.append(poly([
                (x0, y_cu_top), (x0 + 170, y_cu_top), (x0 + 170, y_seed_top),
                (x0 + 123, y_seed_top), (x0 + 123, y_m1 - 2.2), (x0 + 111, y_m1 - 2.2), (x0 + 111, y_seed_top),
                (x0 + 59, y_seed_top), (x0 + 59, y_m1 - 2.2), (x0 + 47, y_m1 - 2.2), (x0 + 47, y_seed_top),
                (x0, y_seed_top)
            ], C_CU, sw=1.1))
            if over_label:
                p.append(txt(cx, y_cu_top + over_cu_h / 2.0, over_label, sz=9.5, col="#000"))
        elif has_tpad:
            tpad_h = 8.0
            y_sd_top = y_lt - 2.0
            y_tp_top = y_sd_top - tpad_h
            for vx in vxs:
                pad_l = vx - 10.0
                pad_r = vx + 32.0
                p.append(poly([
                    (pad_l, y_sd_top), (vx + 5.0, y_sd_top), (vx + 5.0, y_m1 - 2.2),
                    (vx + 17.0, y_m1 - 2.2), (vx + 17.0, y_sd_top), (pad_r, y_sd_top),
                    (pad_r, y_lt), (vx + 19.0, y_lt), (vx + 19.0, y_m1),
                    (vx + 3.0, y_m1), (vx + 3.0, y_lt), (pad_l, y_lt)
                ], C_SEED, sw=0.75))
                p.append(poly([
                    (pad_l, y_tp_top), (pad_r, y_tp_top), (pad_r, y_sd_top),
                    (vx + 17.0, y_sd_top), (vx + 17.0, y_m1 - 2.2),
                    (vx + 5.0, y_m1 - 2.2), (vx + 5.0, y_sd_top), (pad_l, y_sd_top)
                ], C_CU, sw=1.0))
                if show_via_label:
                    p.append(txt(vx + 11.0, y_lt + 35, "TSV Cu", sz=8.5, col="#000", rot=90))
        else:
            for vx in vxs:
                p.append(poly([
                    (vx + 3.0, y_lt), (vx + 5.0, y_lt), (vx + 5.0, y_m1 - 2.2),
                    (vx + 17.0, y_m1 - 2.2), (vx + 17.0, y_lt), (vx + 19.0, y_lt),
                    (vx + 19.0, y_m1), (vx + 3.0, y_m1)
                ], C_SEED, sw=0.8))
                p.append(rct(vx + 5.0, y_lt, 12.0, y_m1 - 2.2 - y_lt, C_CU, sw=1.0))
                if show_via_label:
                    p.append(txt(vx + 11.0, y_lt + 36, "TSV Cu", sz=8.5, col="#000", rot=90))

        p.append(base_stack(cx, y_m1, w=170, has_glass=has_glass))
        return "".join(p), pxs, vxs, y_lt, y_m1

    defs = (
        '<defs><marker id="pf-arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="5.5" markerHeight="5.5" orient="auto">'
        '<path d="M 0 1 L 10 5 L 0 9 z" fill="#000"/></marker></defs>'
    )
    xs5 = [145, 370, 595, 820, 1045]

    # 1. Frontside Process (1~18站: SnAg Bump)
    s_fs = [f'<svg viewBox="0 0 1190 225" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    s_fs.append(timeline_row(48, [
        (xs5[0], txt(xs5[0], 20, "Ti/Cu seed layer", sz=14)),
        (xs5[1], txt(xs5[1], 20, "LIT Patterning", sz=14)),
        (xs5[2], txt(xs5[2], 20, "SnAg Bump (7 μm)", sz=14)),
        (xs5[3], txt(xs5[3], 20, "PR Remove", sz=14)),
        (xs5[4], txt(xs5[4], 20, "Seed layer etch", sz=14)),
    ]))
    for i, cx in enumerate(xs5):
        x0 = cx - 85.0
        s_fs.extend([
            rct(x0, 118, 170, 20, C_M1), txt(cx, 128, "Device (T18-M1)", sz=9.5, col="#000"),
            rct(x0, 138, 170, 13, C_OX), txt(cx, 144.5, "OX", sz=9.5, col="#fff"),
            rct(x0, 151, 170, 38, C_SI), txt(cx, 170, "Si", sz=10, col="#fff"),
        ])
        if i < 4:
            s_fs.append(rct(x0, 113.5, 170, 4.5, C_CU, sw=0.9))
        else:
            for bx in [x0 + 38.0, x0 + 104.0]:
                s_fs.append(rct(bx, 113.5, 28, 4.5, C_CU, sw=0.9))
        if i in [1, 2]:
            pr_col = C_BLUE_TXT if i == 1 else "#000"
            for px_pr in [x0, x0 + 66.0, x0 + 132.0]:
                s_fs.append(rct(px_pr, 91.5, 38, 22, C_PR))
                s_fs.append(txt(px_pr + 19, 102.5, "PR", sz=9, col=pr_col))
        if i in [2, 3, 4]:
            sn_col = C_BLUE_TXT if i == 2 else "#000"
            for bx in [x0 + 38.0, x0 + 104.0]:
                s_fs.append(rct(bx, 99.5, 28, 14, C_SN))
                s_fs.append(txt(bx + 14, 106.5, "Sn", sz=9, col=sn_col))
    s_fs.append("</svg>")
    svg_frontside = "".join(s_fs)

    # 2. W2W Bonding & Grinding Process (19~36站: 僅保留 Best Known Method)
    s1 = [f'<svg viewBox="0 0 1190 255" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    s1.append(timeline_row(48, [
        (xs5[0], txt(xs5[0], 20, "305 Glue on Wafer", sz=14)),
        (xs5[1], txt(xs5[1], 20, "701 Glue on Glass", sz=14)),
        (xs5[2], txt(xs5[2], 20, "W2W Bonding", sz=14)),
        (xs5[3], txt(xs5[3], 20, "Wafer Edge Trim", sz=14)),
        (xs5[4], txt(xs5[4], 20, "Wafer Grinding &amp; CMP(拋光)", sz=13.5))
    ]))
    for idx in [0, 1]:
        cx = xs5[idx]
        x0 = cx - 85.0
        s1.extend([
            rct(x0, 78, 170, 16, C_GLUE), txt(cx, 86, "305 Glue", sz=9.5, col=C_BLUE_TXT),
            rct(x0, 94, 170, 19, C_M1), txt(cx, 103.5, "Device (T18-M1)", sz=9.5, col="#000"),
            rct(x0, 113, 170, 12, C_OX), txt(cx, 119, "OX", sz=9.5, col="#fff"),
            rct(x0, 125, 170, 38, C_SI), txt(cx, 144, "Si", sz=10, col="#fff")
        ])
    cx2_b = xs5[1]
    s1.extend([
        rct(cx2_b - 85, 184, 170, 16, C_GLUE), txt(cx2_b, 192, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(cx2_b - 85, 200, 170, 16, C_GLASS), txt(cx2_b, 208, "Glass", sz=9.5, col="#000")
    ])
    cx3_b = xs5[2]
    x3_b = cx3_b - 85.0
    s1.extend([
        rct(x3_b, 78, 170, 36, C_SI), txt(cx3_b, 96, "Si", sz=10, col="#fff"),
        rct(x3_b, 114, 170, 12, C_OX), txt(cx3_b, 120, "OX", sz=9.5, col="#fff"),
        rct(x3_b, 126, 170, 19, C_M1), txt(cx3_b, 135.5, "Device (T18-M1)", sz=9.5, col="#000"),
        rct(x3_b, 145, 170, 15, C_GLUE), txt(cx3_b, 152.5, "305 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x3_b, 160, 170, 15, C_GLUE), txt(cx3_b, 167.5, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x3_b, 175, 170, 16, C_GLASS), txt(cx3_b, 183, "Glass", sz=9.5, col="#000")
    ])
    cx4_b = xs5[3]
    x4_b = cx4_b - 85.0
    s1.extend([
        rct(x4_b + 6, 82, 158, 32, C_SI), txt(cx4_b, 98, "Si", sz=10, col="#fff"),
        rct(x4_b + 6, 114, 158, 12, C_OX), txt(cx4_b, 120, "OX", sz=9.5, col="#fff"),
        rct(x4_b + 6, 126, 158, 19, C_M1), txt(cx4_b, 135.5, "Device (T18-M1)", sz=9.5, col="#000"),
        rct(x4_b, 145, 170, 15, C_GLUE), txt(cx4_b, 152.5, "305 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x4_b, 160, 170, 15, C_GLUE), txt(cx4_b, 167.5, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x4_b, 175, 170, 16, C_GLASS), txt(cx4_b, 183, "Glass", sz=9.5, col="#000")
    ])
    cx5_b = xs5[4]
    x5_b = cx5_b - 85.0
    s1.extend([
        rct(x5_b + 6, 98, 158, 16, C_SI), txt(cx5_b, 106, "Si", sz=9.5, col="#fff"),
        rct(x5_b + 6, 114, 158, 12, C_OX), txt(cx5_b, 120, "OX", sz=9.5, col="#fff"),
        rct(x5_b + 6, 126, 158, 19, C_M1), txt(cx5_b, 135.5, "Device (T18-M1)", sz=9.5, col="#000"),
        rct(x5_b, 145, 170, 15, C_GLUE), txt(cx5_b, 152.5, "305 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x5_b, 160, 170, 15, C_GLUE), txt(cx5_b, 167.5, "701 Glue", sz=9.5, col=C_BLUE_TXT),
        rct(x5_b, 175, 170, 16, C_GLASS), txt(cx5_b, 183, "Glass", sz=9.5, col="#000")
    ])
    s1.append("</svg>")
    svg_bonding = "".join(s1)

    # 3. TSV Etch Process (37~61站: 6 nodes 含 PR Remove)
    xs6 = [115, 310, 505, 700, 895, 1090]
    s2 = [f'<svg viewBox="0 0 1210 225" style="width:100%; min-width:900px; height:auto; display:block;">{defs}']
    s2.append(timeline_row(48, [
        (xs6[0], sub_txt(xs6[0], 20, "Top SiO", "2", " CVD")),
        (xs6[1], txt(xs6[1], 20, "TSV LIT Patterning", sz=13.5)),
        (xs6[2], sub_txt(xs6[2], 20, "Surface SiO", "2", " Etch", sz=13.5)),
        (xs6[3], txt(xs6[3], 20, "Bosch Si Etch", sz=13.5)),
        (xs6[4], sup_sub_txt(xs6[4], 20, "1", "st", " BT SiO", "2", " Etch", sz=13.5)),
        (xs6[5], txt(xs6[5], 20, "PR Remove", sz=13.5)),
    ], x1=30, x2=1180))
    configs_etch = [
        (xs6[0], False, C_BLUE_TXT, "full", False, False, C_BLUE_TXT, "#fff", "#fff"),
        (xs6[1], True,  C_BLUE_TXT, "full", False, False, "#fff", "#fff", "#fff"),
        (xs6[2], True,  "#000",     "pillars", False, False, C_BLUE_TXT, "#fff", "#fff"),
        (xs6[3], True,  "#000",     "pillars", True, False, "#fff", "#fff", C_BLUE_TXT),
        (xs6[4], True,  "#000",     "pillars", True, True, "#fff", C_BLUE_TXT, "#fff"),
        (xs6[5], False, "#000",     "pillars", True, True, "#fff", C_BLUE_TXT, "#fff"),
    ]
    for cx, has_pr, pr_tcol, t_ox, s_et, b_et, t_col, b_col, s_col in configs_etch:
        body_svg, pxs, _, pw, _, _, y_ox2 = tsv_pillars_ox_si(
            cx, 102, w_tot=156, top_ox=t_ox, si_etch=s_et, bot_ox_etch=b_et,
            ox_col_txt=t_col, bot_ox_col=b_col, si_col=s_col
        )
        if has_pr:
            for px in pxs:
                s2.append(rct(px, 82, pw, 20, C_PR))
                s2.append(txt(px + pw / 2.0, 92, "PR", sz=9, col=pr_tcol))
        s2.append(body_svg)
        s2.append(base_stack(cx, y_ox2 + 13, w=156, has_glass=True))
    s2.append("</svg>")
    svg_etch = "".join(s2)

    # 4. TSV Cu ECP Process (62~68站: 4 nodes)
    xs4 = [210, 465, 720, 975]
    s3 = [f'<svg viewBox="0 0 1190 230" style="width:100%; min-width:820px; height:auto; display:block;">{defs}']
    s3.append(timeline_row(52, [
        (xs4[0], sub_txt(xs4[0], 22, "Liner SiO", "2", " CVD")),
        (xs4[1], sup_sub_txt(xs4[1], 22, "2", "nd", " Bottom SiO", "2", " Etch")),
        (xs4[2], txt(xs4[2], 22, "Ti/Cu seed layer", sz=14)),
        (xs4[3], txt(xs4[3], 22, "TSV Cu ECP", sz=14))
    ], x1=90, x2=1110))
    for i, cx in enumerate(xs4):
        x0 = cx - 85.0
        pxs = [x0, x0 + 64.0, x0 + 128.0]
        y_lt, y_ox1, y_si, y_ox2, y_m1 = 86.0, 100.0, 113.0, 151.0, 164.0
        if i == 0:
            y_bot_open = y_m1 - 8.0
            s3.append(poly([
                (x0, y_lt), (x0 + 46, y_lt), (x0 + 46, y_bot_open), (x0 + 60, y_bot_open),
                (x0 + 60, y_lt), (x0 + 110, y_lt), (x0 + 110, y_bot_open), (x0 + 124, y_bot_open),
                (x0 + 124, y_lt), (x0 + 170, y_lt),
                (x0 + 170, y_ox1), (x0 + 128, y_ox1), (x0 + 128, y_m1),
                (x0 + 106, y_m1), (x0 + 106, y_ox1), (x0 + 64, y_ox1), (x0 + 64, y_m1),
                (x0 + 42, y_m1), (x0 + 42, y_ox1), (x0, y_ox1)
            ], C_LINER, sw=1.2))
        else:
            s3.append(poly([(x0, y_lt), (x0 + 46, y_lt), (x0 + 46, y_m1), (x0 + 42, y_m1), (x0 + 42, y_ox1), (x0, y_ox1)], C_LINER, sw=1.2))
            s3.append(poly([(x0 + 60, y_lt), (x0 + 110, y_lt), (x0 + 110, y_m1), (x0 + 106, y_m1), (x0 + 106, y_ox1), (x0 + 64, y_ox1), (x0 + 64, y_m1), (x0 + 60, y_m1)], C_LINER, sw=1.2))
            s3.append(poly([(x0 + 124, y_lt), (x0 + 170, y_lt), (x0 + 170, y_ox1), (x0 + 128, y_ox1), (x0 + 128, y_m1), (x0 + 124, y_m1)], C_LINER, sw=1.2))

        for px in pxs:
            s3.append(txt(px + 21, y_lt + 7, "Liner", sz=9.5, col="#000"))
            s3.append(rct(px, y_ox1, 42, 13, C_OX))
            s3.append(txt(px + 21, y_ox1 + 6.5, "OX", sz=9, col="#fff"))
            s3.append(rct(px, y_si, 42, 38, C_SI))
            s3.append(txt(px + 21, y_si + 19, "Si", sz=9.5, col="#fff"))
            s3.append(rct(px, y_ox2, 42, 13, C_OX))
            s3.append(txt(px + 21, y_ox2 + 6.5, "OX", sz=9, col="#fff"))

        if i == 1:
            s3.append(f'<line x1="{x0+46:.1f}" y1="{y_ox2:.1f}" x2="{x0+60:.1f}" y2="{y_ox2:.1f}" stroke="#0000ff" stroke-width="2" stroke-dasharray="2.5,2"/>')
            s3.append(f'<line x1="{x0+110:.1f}" y1="{y_ox2:.1f}" x2="{x0+124:.1f}" y2="{y_ox2:.1f}" stroke="#0000ff" stroke-width="2" stroke-dasharray="2.5,2"/>')
        elif i in [2, 3]:
            y_sd = y_lt - 2.8
            s3.append(poly([
                (x0, y_sd), (x0 + 48.5, y_sd), (x0 + 48.5, y_m1 - 2.8), (x0 + 57.5, y_m1 - 2.8),
                (x0 + 57.5, y_sd), (x0 + 112.5, y_sd), (x0 + 112.5, y_m1 - 2.8), (x0 + 121.5, y_m1 - 2.8),
                (x0 + 121.5, y_sd), (x0 + 170, y_sd),
                (x0 + 170, y_lt), (x0 + 124, y_lt), (x0 + 124, y_m1), (x0 + 110, y_m1),
                (x0 + 110, y_lt), (x0 + 60, y_lt), (x0 + 60, y_m1), (x0 + 46, y_m1),
                (x0 + 46, y_lt), (x0, y_lt)
            ], C_SEED, sw=1.0))

        if i == 3:
            for vx_cu in [x0 + 48.5, x0 + 112.5]:
                cu_h = (y_m1 - 2.8) - (y_lt - 2.8)
                s3.append(rct(vx_cu, y_lt - 2.8, 9.0, cu_h, C_CU, sw=1.1))
                s3.append(txt(vx_cu + 4.5, y_lt + 37, "TSV Cu", sz=8.5, col=C_BLUE_TXT, rot=90))

        s3.append(base_stack(cx, y_m1, w=170, has_glass=True))
    s3.append("</svg>")
    svg_cu_ecp = "".join(s3)

    # 5. T-Pad Process (69~92站: 雙排 10 站一體成形 T-Pad)
    s4 = [f'<svg viewBox="0 0 1190 455" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    s4.append(timeline_row(44, [
        (xs5[0], txt(xs5[0], 18, "Cu ECP (Over)", sz=14)),
        (xs5[1], txt(xs5[1], 18, "Cu CMP (to 2μm)", sz=14)),
        (xs5[2], txt(xs5[2], 18, "RDL Pattern by C4 Mask", sz=13.5)),
        (xs5[3], txt(xs5[3], 18, "Cu Etch", sz=14)),
        (xs5[4], txt(xs5[4], 18, "PR Remove", sz=14))
    ]))
    for i, cx in enumerate(xs5):
        if i == 0:
            core_svg, _, _, _, _ = filled_tsv_core(cx, 104, has_glass=True, over_cu_h=16, over_label="TSV Cu (Over 5μm)")
            s4.append(core_svg)
        elif i in [1, 2]:
            core_svg, _, vxs, _, _ = filled_tsv_core(cx, 104, has_glass=True, over_cu_h=7)
            s4.append(core_svg)
            if i == 2:
                for vx in vxs:
                    s4.append(rct(vx - 10.0, 81.0, 42, 13.8, C_PR))
                    s4.append(txt(vx + 11.0, 88.0, "PR", sz=9, col=C_BLUE_TXT))
        elif i in [3, 4]:
            core_svg, _, vxs, _, _ = filled_tsv_core(cx, 104, has_glass=True, has_tpad=True, show_via_label=(i == 4))
            s4.append(core_svg)
            if i == 3:
                for vx in vxs:
                    s4.append(rct(vx - 10.0, 80.0, 42, 14.0, C_PR))
                    s4.append(txt(vx + 11.0, 87.0, "PR", sz=9, col="#000"))

    s4.append(timeline_row(268, [
        (xs5[0], sub_txt(xs5[0], 242, "SiO", "2", " CVD")),
        (xs5[1], sub_txt(xs5[1], 242, "SiO", "2", " CMP")),
        (xs5[2], sub_txt(xs5[2], 242, "LIT Pattern for SiO", "2", " Etch", sz=13.5)),
        (xs5[3], sub_txt(xs5[3], 242, "SiO", "2", " Etch")),
        (xs5[4], txt(xs5[4], 242, "PR Remove", sz=14))
    ]))
    for i, cx in enumerate(xs5):
        x0 = cx - 85.0
        if i == 0:
            s4.append(rct(x0, 304, 170, 32, C_OX))
        elif i in [1, 2]:
            s4.append(rct(x0, 314, 170, 22, C_OX))
        elif i in [3, 4]:
            for sx, sw_ox in [(x0, 38.0), (x0 + 68.0, 34.0), (x0 + 132.0, 38.0)]:
                s4.append(rct(sx, 314, sw_ox, 22, C_OX))
                s4.append(txt(sx + sw_ox / 2.0, 325, "OX", sz=8.5, col=C_BLUE_TXT))
        core_svg, _, vxs, _, _ = filled_tsv_core(cx, 336, has_glass=True, has_tpad=True, show_via_label=False)
        s4.append(core_svg)
        if i == 0:
            s4.append(txt(cx, 315, "OX", sz=9.5, col=C_BLUE_TXT))
        elif i in [1, 2]:
            s4.append(txt(cx, 320, "OX", sz=9, col=C_BLUE_TXT if i == 1 else "#000"))
        if i in [2, 3]:
            for sx, sw_pr in [(x0, 38.0), (x0 + 68.0, 34.0), (x0 + 132.0, 38.0)]:
                s4.append(rct(sx, 300, sw_pr, 14, C_PR))
                s4.append(txt(sx + sw_pr / 2.0, 307, "PR", sz=8.5, col=C_BLUE_TXT))
    s4.append("</svg>")
    svg_cu_pad = "".join(s4)

    # 6A. Bump Process - TSV1.0 版本 (Without T-Pad, Step 69~82: 5 站)
    sb10 = [f'<svg viewBox="0 0 1190 250" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    sb10.append(timeline_row(48, [
        (xs5[0], txt(xs5[0], 20, "Ti/Cu seed layer", sz=14)),
        (xs5[1], txt(xs5[1], 20, "LIT Patterning", sz=14)),
        (xs5[2], txt(xs5[2], 20, "Cu Stud (7±2 μm)", sz=14)),
        (xs5[3], txt(xs5[3], 20, "SnAg Bump (75±5 μm)", sz=13.5)),
        (xs5[4], txt(xs5[4], 20, "JSR Remove", sz=14)),
    ]))
    for i, cx in enumerate(xs5):
        x0 = cx - 85.0
        core_svg, _, _, _, _ = filled_tsv_core(cx, 126, has_glass=True, has_tpad=False, show_via_label=True)
        sb10.append(core_svg)
        sb10.append(rct(x0, 122.5, 170, 3.5, C_SEED, sw=0.7))
        jsr_segs = [(x0, 36.0), (x0 + 68.0, 34.0), (x0 + 134.0, 36.0)]
        open_segs = [(x0 + 36.0, 32.0), (x0 + 102.0, 32.0)]
        if i in [1, 2, 3]:
            j_col = C_BLUE_TXT if i == 1 else "#000"
            for sx, sw_j in jsr_segs:
                sb10.append(rct(sx, 97.5, sw_j, 25.0, C_PR))
                sb10.append(txt(sx + sw_j / 2.0, 110, "JSR", sz=8.5, col=j_col))
        if i in [2, 3, 4]:
            cu_col = C_BLUE_TXT if i == 2 else "#000"
            for bx, bw in open_segs:
                sb10.append(rct(bx, 111.5, bw, 11.0, C_STUD))
                sb10.append(txt(bx + bw / 2.0, 117.0, "Cu", sz=8.5, col=cu_col))
        if i in [3, 4]:
            sn_col = C_BLUE_TXT if i == 3 else "#000"
            for bx, bw in open_segs:
                sb10.append(rct(bx, 91.5, bw, 20.0, C_SN))
                sb10.append(txt(bx + bw / 2.0, 101.5, "Sn", sz=8.5, col=sn_col))
    sb10.append("</svg>")
    svg_bump_10 = "".join(sb10)

    # 6B. Bump Process - TSV1.5 版本 (With T-Pad, Step 93~106: 4 站)
    xb4 = [175, 425, 675, 925]
    sb15 = [f'<svg viewBox="0 0 1190 250" style="width:100%; min-width:820px; height:auto; display:block;">{defs}']
    sb15.append(timeline_row(48, [
        (xb4[0], txt(xb4[0], 20, "Ti/Cu seed layer", sz=14)),
        (xb4[1], txt(xb4[1], 20, "JSR Patterning", sz=14)),
        (xb4[2], txt(xb4[2], 20, "Cu Stud + Sn/Ag Bump", sz=14)),
        (xb4[3], txt(xb4[3], 20, "JSR Remove", sz=14))
    ], x1=65, x2=1120))
    for i, cx in enumerate(xb4):
        x0 = cx - 85.0
        ox_segs = [(x0, 38.0), (x0 + 68.0, 34.0), (x0 + 132.0, 38.0)]
        for sx, sw_ox in ox_segs:
            sb15.append(rct(sx, 104, sw_ox, 22, C_OX))
        core_svg, _, _, _, _ = filled_tsv_core(cx, 126, has_glass=True, has_tpad=True, show_via_label=True)
        sb15.append(core_svg)
        for sx, sw_ox in ox_segs:
            sb15.append(txt(sx + sw_ox / 2.0, 115, "OX", sz=8.5, col="#fff"))
        sb15.append(poly([
            (x0, 101.2), (x0 + 40.8, 101.2), (x0 + 40.8, 113.2), (x0 + 65.2, 113.2),
            (x0 + 65.2, 101.2), (x0 + 104.8, 101.2), (x0 + 104.8, 113.2), (x0 + 129.2, 113.2),
            (x0 + 129.2, 101.2), (x0 + 170, 101.2),
            (x0 + 170, 104.0), (x0 + 132.0, 104.0), (x0 + 132.0, 116.0), (x0 + 102.0, 116.0),
            (x0 + 102.0, 104.0), (x0 + 68.0, 104.0), (x0 + 68.0, 116.0), (x0 + 38.0, 116.0),
            (x0 + 38.0, 104.0), (x0, 104.0)
        ], C_SEED, sw=0.7))
        if i in [1, 2]:
            j_col = C_BLUE_TXT if i == 1 else "#000"
            for sx, sw_j in ox_segs:
                sb15.append(rct(sx, 78, sw_j, 23.2, C_PR))
                sb15.append(txt(sx + sw_j / 2.0, 89.6, "JSR", sz=8.5, col=j_col))
        if i in [2, 3]:
            for ox_l in [x0 + 38.0, x0 + 102.0]:
                sb15.append(rct(ox_l + 2.8, 105.0, 24.4, 8.2, C_STUD))
                sb15.append(txt(ox_l + 15.0, 109.1, "Cu", sz=7.8, col=C_BLUE_TXT))
                sb15.append(poly([
                    (ox_l, 78.0), (ox_l + 30.0, 78.0), (ox_l + 30.0, 101.2),
                    (ox_l + 27.2, 101.2), (ox_l + 27.2, 105.0),
                    (ox_l + 2.8, 105.0), (ox_l + 2.8, 101.2), (ox_l, 101.2)
                ], C_SN, sw=1.0))
                sb15.append(txt(ox_l + 15.0, 91.0, "SnAg", sz=8.2, col=C_BLUE_TXT))
    sb15.append("</svg>")
    svg_bump_15 = "".join(sb15)

    # 7A. Dicing Process - TSV1.0 版本 (Without T-Pad, Step 83~92: 5 站)
    sd10 = [f'<svg viewBox="0 0 1190 255" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    sd10.append(timeline_row(48, [
        (xs5[0], txt(xs5[0], 20, "Cu/Ti seed layer Etch", sz=14)),
        (xs5[1], txt(xs5[1], 20, "Bump cover by PR", sz=14)),
        (xs5[2], txt(xs5[2], 20, "Dicing tape lamination", sz=13.5)),
        (xs5[3], txt(xs5[3], 20, "Laser Debond &amp; Wash", sz=13.5)),
        (xs5[4], txt(xs5[4], 20, "Dicing &amp; Pick-up Chip-let", sz=13.5))
    ]))
    for i, cx in enumerate(xs5):
        has_gls = (i < 3)
        x0 = cx - 85.0
        if i in [1, 2, 3]:
            sd10.append(rct(x0, 93, 170, 33, C_PR))
            sd10.append(txt(cx, 109.5, "PR", sz=9, col=C_BLUE_TXT if i == 1 else "#000"))
        if i in [2, 3]:
            sd10.append(rct(x0, 73, 170, 20, C_TAPE))
            sd10.append(txt(cx, 83, "Blue Tape", sz=9.5, col=C_BLUE_TXT if i == 2 else "#000"))
        core_svg, _, _, _, _ = filled_tsv_core(cx, 126, has_glass=has_gls, has_tpad=False, show_via_label=True)
        sd10.append(core_svg)
        for bx in [x0 + 36.0, x0 + 102.0]:
            sd10.append(rct(bx, 123.0, 32.0, 3.0, C_SEED, sw=0.7))
            sd10.append(rct(bx, 111.5, 32.0, 11.5, C_STUD))
            sd10.append(txt(bx + 16.0, 117.2, "Cu", sz=8.5, col="#000"))
            sd10.append(rct(bx, 97.5, 32.0, 14.0, C_SN))
            sd10.append(txt(bx + 16.0, 104.5, "Sn", sz=8.5, col="#000"))
    sd10.append("</svg>")
    svg_dicing_10 = "".join(sd10)

    # 7B. Dicing Process - TSV1.5 版本 (With T-Pad, Step 107~116: 5 站)
    sd15 = [f'<svg viewBox="0 0 1190 265" style="width:100%; min-width:860px; height:auto; display:block;">{defs}']
    sd15.append(timeline_row(48, [
        (xs5[0], txt(xs5[0], 20, "Cu/Ti seed layer Etch", sz=14)),
        (xs5[1], txt(xs5[1], 20, "Bump cover by PR", sz=14)),
        (xs5[2], txt(xs5[2], 20, "Dicing tape lamination", sz=13.5)),
        (xs5[3], txt(xs5[3], 20, "Laser Debond &amp; Wash", sz=13.5)),
        (xs5[4], txt(xs5[4], 20, "Dicing &amp; Pick-up Chip-let", sz=13.5))
    ]))
    for i, cx in enumerate(xs5):
        has_gls = (i < 3)
        x0 = cx - 85.0
        ox_segs = [(x0, 38.0), (x0 + 68.0, 34.0), (x0 + 132.0, 38.0)]
        if i in [1, 2, 3]:
            sd15.append(rct(x0, 84, 170, 26, C_PR))
            sd15.append(txt(cx, 96, "PR", sz=8.8, col=C_BLUE_TXT))
        if i in [2, 3]:
            sd15.append(rct(x0, 64, 170, 20, C_TAPE))
            sd15.append(txt(cx, 74, "Blue Tape", sz=9.5, col=C_BLUE_TXT))
        for sx, sw_ox in ox_segs:
            sd15.append(rct(sx, 110, sw_ox, 22, C_OX))
        core_svg, _, _, _, _ = filled_tsv_core(cx, 132, has_glass=has_gls, has_tpad=True, show_via_label=True)
        sd15.append(core_svg)
        for sx, sw_ox in ox_segs:
            sd15.append(txt(sx + sw_ox / 2.0, 121, "OX", sz=8.5, col="#fff"))
        for ox_l in [x0 + 38.0, x0 + 102.0]:
            sd15.append(poly([
                (ox_l - 3.0, 107.5), (ox_l + 2.8, 107.5), (ox_l + 2.8, 119.2),
                (ox_l + 27.2, 119.2), (ox_l + 27.2, 107.5), (ox_l + 33.0, 107.5),
                (ox_l + 33.0, 110.0), (ox_l + 30.0, 110.0), (ox_l + 30.0, 122.0),
                (ox_l, 122.0), (ox_l, 110.0), (ox_l - 3.0, 110.0)
            ], C_SEED, sw=0.7))
            sd15.append(rct(ox_l + 2.8, 111.0, 24.4, 8.2, C_STUD))
            sd15.append(txt(ox_l + 15.0, 115.1, "Cu", sz=7.8, col=C_BLUE_TXT))
            sd15.append(poly([
                (ox_l - 3.0, 88.0), (ox_l + 33.0, 88.0), (ox_l + 33.0, 107.5),
                (ox_l + 27.2, 107.5), (ox_l + 27.2, 111.0),
                (ox_l + 2.8, 111.0), (ox_l + 2.8, 107.5), (ox_l - 3.0, 107.5)
            ], C_SN, sw=1.0))
            sd15.append(txt(ox_l + 15.0, 98.5, "SnAg", sz=8.2, col=C_BLUE_TXT))
    sd15.append("</svg>")
    svg_dicing_15 = "".join(sd15)

    return {
        "frontside": svg_frontside,
        "bonding": svg_bonding,
        "etch": svg_etch,
        "cu_ecp": svg_cu_ecp,
        "cu_pad": svg_cu_pad,
        "bump_10": svg_bump_10,
        "bump_15": svg_bump_15,
        "dicing_10": svg_dicing_10,
        "dicing_15": svg_dicing_15,
    }

# =========================================================================
# 2. 將所有彈出視窗與局部刷新區塊定義在全域
# =========================================================================

def extract_row_spc_group(row_dict):
    for k, v in (row_dict or {}).items():
        if str(k).strip().lower() in ("spc group", "spc_group"):
            val = str(v or "").strip()
            if val and val.lower() not in ("nan", "none"):
                return val
    return ""

def _parse_first_float(raw_val):
    """從欄位字串擷取數值 (支援逗號與常見單位前後綴)；無有效數字則回傳 None"""
    s = str(raw_val or "").strip().replace(",", "")
    if not s or s.lower() in ("nan", "none"):
        return None
    try:
        return float(s)
    except ValueError:
        m = re.search(r"[-+]?\d+(?:\.\d+)?", s)
        if m:
            try:
                return float(m.group(0))
            except ValueError:
                return None
    return None

def is_wafer_check_row(row_dict):
    """判定該站點是否為 Wafer Check 檢驗站點 (Step description 含 'wafer check')"""
    if not row_dict:
        return False
    for k, v in row_dict.items():
        kl = str(k).strip().lower()
        if "step description" in kl or ("description" in kl and "defect" not in kl):
            return "wafer check" in str(v or "").strip().lower()
    return False

def evaluate_spc_result_value(spc_data_val, spc_group_val, target_val, ucl_val, lcl_val):
    """
    若 SPC data 有數值，且同時具備 SPC Group 以及 Target / UCL / LCL 規格，
    自動判定回傳 'Pass' 或 'OOC'；若條件未齊全則回傳空字串 ''。
    """
    grp_s = str(spc_group_val or "").strip()
    if not grp_s or grp_s.lower() in ("nan", "none"):
        return ""
    val_num = _parse_first_float(spc_data_val)
    tgt_num = _parse_first_float(target_val)
    ucl_num = _parse_first_float(ucl_val)
    lcl_num = _parse_first_float(lcl_val)
    if val_num is None or tgt_num is None or ucl_num is None or lcl_num is None:
        return ""
    if val_num > ucl_num or val_num < lcl_num:
        return "OOC"
    return "Pass"

def resolve_row_spc_result(row_dict, spc_data_override=None, wafer_check_choice=None):
    """綜合計算單一站點之 SPC Result ('Pass' / 'OOC' / 'Defect' / 原值)"""
    if not row_dict:
        return ""
    fco_k = next((k for k in row_dict.keys() if "check out" in str(k).lower()), "Check out Time")
    fco_u = str(row_dict.get(fco_k, "")).strip().upper()
    if fco_u == "SKIP":
        return ""

    spc_k = next((k for k in row_dict.keys() if str(k).strip().lower() == "spc data"), "SPC data")
    tgt_k = next((k for k in row_dict.keys() if str(k).strip().lower() == "target"), "Target")
    ucl_k = next((k for k in row_dict.keys() if str(k).strip().lower() == "ucl"), "UCL")
    lcl_k = next((k for k in row_dict.keys() if str(k).strip().lower() == "lcl"), "LCL")
    res_k = next((k for k in row_dict.keys() if str(k).strip().lower() in ("spc result", "spc_result")), "SPC Result")

    eff_spc_data = row_dict.get(spc_k, "") if spc_data_override is None else spc_data_override
    spc_grp = extract_row_spc_group(row_dict)
    auto_spc_res = evaluate_spc_result_value(
        eff_spc_data,
        spc_grp,
        row_dict.get(tgt_k, ""),
        row_dict.get(ucl_k, ""),
        row_dict.get(lcl_k, ""),
    )
    if auto_spc_res:
        return auto_spc_res

    if wafer_check_choice in ("Pass", "Defect"):
        return wafer_check_choice

    existing_res = str(row_dict.get(res_k, "")).strip()
    ex_u = existing_res.upper()
    if ex_u == "PASS":
        return "Pass"
    if ex_u == "OOC":
        return "OOC"
    if ex_u == "DEFECT":
        return "Defect"
    return existing_res

def enrich_route_df_spc_results(df_in):
    """於顯示母表前自動對符合條件的站點填入即時計算之 SPC Result (Pass / OOC)，並統一大小寫顯示"""
    if df_in is None or df_in.empty:
        return df_in
    df_out = df_in.copy()
    res_col = next((c for c in df_out.columns if str(c).strip().lower() in ("spc result", "spc_result")), None)
    if not res_col:
        df_out["SPC Result"] = ""
        res_col = "SPC Result"
    for idx in df_out.index:
        r_dict = df_out.loc[idx].to_dict()
        computed = resolve_row_spc_result(r_dict)
        if computed != str(df_out.at[idx, res_col]).strip():
            df_out.at[idx, res_col] = computed
    return df_out

def parse_tagged_result_images(raw_val):
    """
    解析母表 Result 欄位圖片（支援單站多筆 Defect 專屬標籤格式 `[D1] https://...`、`[D2] https://...` 及舊版無標籤網址）。
    回傳 (tagged_map, untagged_list, ordered_pairs)：
      - tagged_map: {1: [url1, ...], 2: [url3, ...]}
      - untagged_list: [urlA, ...]
      - ordered_pairs: [(tag_int_or_None, clean_url), ...]
    """
    s = str(raw_val or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return {}, [], []
    tagged_map = {}
    untagged_list = []
    ordered_pairs = []
    for line in re.split(r"[\r\n]+", s):
        for seg in line.split(" | "):
            tok = seg.strip()
            if not tok:
                continue
            tag_idx = None
            m_tag = re.match(r"^\[\s*D(\d+)\s*\]\s*(.+)$", tok, flags=re.IGNORECASE)
            if m_tag:
                try:
                    tag_idx = int(m_tag.group(1))
                except Exception:
                    tag_idx = None
                u = m_tag.group(2).strip()
            else:
                u = tok
            if u.lower().startswith(("http://", "https://", "data:image/")):
                if tag_idx is not None and tag_idx >= 1:
                    lst = tagged_map.setdefault(tag_idx, [])
                    if u not in lst:
                        lst.append(u)
                        ordered_pairs.append((tag_idx, u))
                else:
                    if u not in untagged_list:
                        untagged_list.append(u)
                        ordered_pairs.append((None, u))
    return tagged_map, untagged_list, ordered_pairs

def parse_result_image_urls(raw_val):
    """將母表 Result 欄位解析為乾淨的純圖片 URL / Data URL 清單（自動剝除 `[D1]` 等項目歸屬前綴）"""
    _, _, ordered_pairs = parse_tagged_result_images(raw_val)
    urls = []
    for _, u in ordered_pairs:
        if u not in urls:
            urls.append(u)
    return urls

def join_result_image_urls(urls_list):
    """將多張圖片網址合併為單一儲存格字串"""
    clean_u = []
    for u in (urls_list or []):
        us = re.sub(r"^\[\s*D\d+\s*\]\s*", "", str(u or "").strip(), flags=re.IGNORECASE).strip()
        if us and us not in clean_u:
            clean_u.append(us)
    return "\n".join(clean_u)

def pack_tagged_result_images(per_defect_urls_list):
    """
    將同站各筆 Defect 的圖片清單 `[[d1_u1, d1_u2], [d2_u1, ...]]` 封裝為母表 Result 欄位字串。
    僅有 1 筆 Defect 時維持無前綴純網址；有 2 筆(含)以上時自動標註 `[D1] url`、`[D2] url` 以嚴格區分照片歸屬。
    """
    groups = list(per_defect_urls_list or [])
    if len(groups) <= 1:
        return join_result_image_urls(groups[0] if groups else [])
    lines_out = []
    for idx_1, g_urls in enumerate(groups, 1):
        seen_g = []
        for u in (g_urls or []):
            us = re.sub(r"^\[\s*D\d+\s*\]\s*", "", str(u or "").strip(), flags=re.IGNORECASE).strip()
            if us and us not in seen_g:
                seen_g.append(us)
                lines_out.append(f"[D{idx_1}] {us}")
    return "\n".join(lines_out)

def pack_station_defect_descriptions(defect_items):
    """
    將同站 1~N 筆 Defect `[{"defect_type": ..., "defect_desc": ...}, ...]` 封裝為母表 `Defect Description` 儲存格文字。
    - 單筆且未指定 Defect Type：直接儲存純文字描述（與舊版 100% 相容）。
    - 多筆或有指定 Defect Type：每筆一行 `[1] [Chipping] 切割道裂痕`、`[2] [表面汙染] Chip表面汙染物多`，在 Wafer History 清晰易讀且可精準拆單。
    """
    items = list(defect_items or [])
    if not items:
        return ""
    if len(items) == 1:
        dt0 = re.sub(r"[\[\]\r\n]+", " ", str(items[0].get("defect_type", "")).strip()).strip()
        dd0 = re.sub(r"[\r\n]+", " ", str(items[0].get("defect_desc", "")).strip()).strip()
        if not dt0:
            return dd0
        return f"[1] [{dt0}] {dd0}".strip()

    lines = []
    for i_1, it in enumerate(items, 1):
        dt_s = re.sub(r"[\[\]\r\n]+", " ", str(it.get("defect_type", "")).strip()).strip()
        dd_s = re.sub(r"[\r\n]+", " ", str(it.get("defect_desc", "")).strip()).strip()
        if dt_s and dd_s:
            lines.append(f"[{i_1}] [{dt_s}] {dd_s}")
        elif dt_s:
            lines.append(f"[{i_1}] [{dt_s}]")
        elif dd_s:
            lines.append(f"[{i_1}] {dd_s}")
        else:
            lines.append(f"[{i_1}]")
    return "\n".join(lines)

def parse_station_defect_entries(raw_def_desc, raw_result_val):
    """
    從母表單一站點之 `Defect Description` 與 `Result` 解析出 1~N 筆獨立 Defect 項目：
    回傳 `[{"idx": 1, "defect_type": "...", "defect_desc": "...", "imgs": [...]}, ...]`
    """
    desc_text = str(raw_def_desc or "").strip()
    if desc_text.lower() in ("nan", "none"):
        desc_text = ""
    tagged_map, untagged_list, _ = parse_tagged_result_images(raw_result_val)

    raw_lines = desc_text.splitlines() if desc_text else []
    header_pat = re.compile(r"^\s*\[(\d+)\](?:\s*\[([^\]]*)\])?\s*(.*)$")
    has_numbered_lines = any(header_pat.match(ln) for ln in raw_lines)

    entries_by_idx = {}
    if has_numbered_lines:
        cur_idx = None
        for ln in raw_lines:
            m = header_pat.match(ln)
            if m:
                cur_idx = max(1, int(m.group(1)))
                dt_part = str(m.group(2) or "").strip()
                dd_part = str(m.group(3) or "").strip()
                entries_by_idx[cur_idx] = {
                    "idx": cur_idx,
                    "defect_type": dt_part,
                    "defect_desc": dd_part,
                }
            elif cur_idx is not None and ln.strip():
                prev_dd = entries_by_idx[cur_idx]["defect_desc"]
                entries_by_idx[cur_idx]["defect_desc"] = f"{prev_dd} {ln.strip()}".strip()

        for img_k in tagged_map.keys():
            if img_k not in entries_by_idx:
                entries_by_idx[img_k] = {"idx": img_k, "defect_type": "", "defect_desc": ""}

        sorted_keys = sorted(entries_by_idx.keys())
        out_entries = []
        for pos_k, k_num in enumerate(sorted_keys):
            ent = entries_by_idx[k_num]
            imgs_k = list(tagged_map.get(k_num, []))
            if pos_k == 0 and untagged_list:
                for u_un in untagged_list:
                    if u_un not in imgs_k:
                        imgs_k.append(u_un)
            out_entries.append({
                "idx": k_num,
                "defect_type": ent["defect_type"],
                "defect_desc": ent["defect_desc"],
                "imgs": imgs_k,
            })
        return out_entries if out_entries else [{"idx": 1, "defect_type": "", "defect_desc": "", "imgs": []}]

    # 無 [1] / [2] 編號列時：若圖片本身帶有 [D2] 以上標籤，亦自動依圖片標籤拆出對應項目
    max_img_tag = max(tagged_map.keys()) if tagged_map else 1
    if max_img_tag >= 2:
        out_entries = []
        for k_num in range(1, max_img_tag + 1):
            imgs_k = list(tagged_map.get(k_num, []))
            if k_num == 1 and untagged_list:
                for u_un in untagged_list:
                    if u_un not in imgs_k:
                        imgs_k.append(u_un)
            out_entries.append({
                "idx": k_num,
                "defect_type": "",
                "defect_desc": (desc_text if k_num == 1 else ""),
                "imgs": imgs_k,
            })
        return out_entries

    all_single_imgs = list(tagged_map.get(1, []))
    for u_un in untagged_list:
        if u_un not in all_single_imgs:
            all_single_imgs.append(u_un)
    return [{
        "idx": 1,
        "defect_type": "",
        "defect_desc": desc_text,
        "imgs": all_single_imgs,
    }]

def normalize_df_result_col_for_preview(df_in):
    """供 st.dataframe ImageColumn 預覽使用：若儲存格內含多張圖片網址，表格縮圖欄取第 1 張顯示（詳細檢視區完整呈現所有圖片）"""
    if df_in is None or df_in.empty:
        return df_in
    res_c = next((c for c in df_in.columns if str(c).strip().lower() == "result"), None)
    if not res_c:
        return df_in
    df_cp = df_in.copy()
    def _first_preview(val):
        u_list = parse_result_image_urls(val)
        return u_list[0] if u_list else str(val or "").strip()
    df_cp[res_c] = df_cp[res_c].apply(_first_preview)
    return df_cp

def render_multi_images_gallery_html(raw_val, max_w=160, max_h=115, extra_cls=""):
    """將單張或多張圖片網址渲染為並排可點擊放大檢視的縮圖庫 HTML（同站多筆 Defect 時自動標示 D1 / D2 歸屬徽章）"""
    tagged_map, _, ordered_pairs = parse_tagged_result_images(raw_val)
    if not ordered_pairs:
        return ""
    cls_attr = f" class='{extra_cls}'" if extra_cls else ""
    show_d_tag = (len(tagged_map) >= 2) or any((k is not None and k >= 2) for k in tagged_map.keys())
    per_tag_counters = {}
    items = []
    total_u = len(ordered_pairs)
    tag_palette = ["#123552", "#c92a2a", "#0b7285", "#5f3dc4", "#e67700", "#2b8a3e"]

    for idx_u, (tag_k, u) in enumerate(ordered_pairs, 1):
        esc_u = html_lib.escape(u)
        if show_d_tag and tag_k is not None:
            per_tag_counters[tag_k] = per_tag_counters.get(tag_k, 0) + 1
            tot_in_tag = len(tagged_map.get(tag_k, []))
            sub_seq = per_tag_counters[tag_k]
            lbl_b = f"D{tag_k} ({sub_seq}/{tot_in_tag})" if tot_in_tag > 1 else f"D{tag_k}"
            bg_b = tag_palette[(tag_k - 1) % len(tag_palette)]
            badge_html = (
                f"<span style='position:absolute; top:3px; left:4px; background:{bg_b}; color:#fff; "
                f"font-size:10.5px; font-weight:bold; padding:1px 6px; border-radius:4px; pointer-events:none; "
                f"box-shadow:0 1px 3px rgba(0,0,0,0.25);'>{lbl_b}</span>"
            )
            title_tip = f"點擊於新分頁放大檢視 Defect #{tag_k} 原圖 ({sub_seq}/{tot_in_tag})"
        else:
            badge_html = (
                f"<span style='position:absolute; top:3px; left:4px; background:rgba(0,0,0,0.65); color:#fff; "
                f"font-size:10.5px; font-weight:bold; padding:1px 5px; border-radius:4px; pointer-events:none;'>"
                f"{idx_u}/{total_u}</span>"
                if total_u > 1 else ""
            )
            title_tip = f"點擊於新分頁放大檢視原圖 ({idx_u}/{total_u})"

        items.append(
            f"<div style='position:relative; display:inline-block;'>"
            f"<a{cls_attr} href='{esc_u}' target='_blank' title='{title_tip}'>"
            f"<img{cls_attr} src='{esc_u}' style='max-width:{max_w}px; max-height:{max_h}px; border-radius:6px; "
            f"border:1px solid #ced4da; box-shadow:0 2px 5px rgba(0,0,0,0.08); cursor:zoom-in; display:block;' />"
            f"</a>{badge_html}</div>"
        )
    return (
        "<div style='display:flex; flex-wrap:wrap; gap:8px; justify-content:center; align-items:center;'>"
        + "".join(items)
        + "</div>"
    )

def upload_image_bytes_list_to_freeimage(img_payloads):
    """批次將多張上傳圖片 ([(bytes, mime_str), ...]) 上傳至圖床，回傳圖片網址清單"""
    uploaded_urls = []
    for raw_b, mime_s in (img_payloads or []):
        if not raw_b:
            continue
        url_got = ""
        try:
            payload = {"key": "6d207e02198a847aa98d0a2a901485a5", "action": "upload", "format": "json"}
            res_img = requests.post(
                "https://freeimage.host/api/1/upload",
                data=payload,
                files={"source": ("result.jpg", raw_b, mime_s or "image/png")},
                timeout=25,
            )
            if res_img.status_code == 200:
                img_j = res_img.json().get("image", {})
                url_got = (img_j.get("image", {}) if isinstance(img_j.get("image"), dict) else {}).get("url") or img_j.get("url", "")
        except Exception:
            url_got = ""
        if url_got:
            uploaded_urls.append(url_got)
    return uploaded_urls

def make_route_row_styler(wip_row_idx, has_scrap, wip_is_hold, spc_res_col_name="SPC Result"):
    """同時標示當站 WIP 列底色，並將 SPC Result 欄位中的 Pass 標為綠字粗體、OOC 與 Defect 標為紅字粗體"""
    def _style_fn(row):
        is_wip = (row.name == wip_row_idx and not has_scrap)
        base_css = ""
        if is_wip:
            if wip_is_hold:
                base_css = "background-color: #fff3cd; color: #856404; font-weight: bold;"
            else:
                base_css = "background-color: #d4edda; color: #155724; font-weight: bold;"
        out_styles = []
        for col_n in row.index:
            cell_css = base_css
            col_low = str(col_n).strip().lower()
            if col_low in ("spc result", "spc_result"):
                val_u = str(row[col_n] or "").strip().upper()
                if val_u == "PASS":
                    bg_part = "background-color: #fff3cd;" if (is_wip and wip_is_hold) else ("background-color: #d4edda;" if is_wip else "")
                    cell_css = f"{bg_part} color: #198754; font-weight: bold;"
                elif val_u in ("OOC", "DEFECT"):
                    bg_part = "background-color: #fff3cd;" if (is_wip and wip_is_hold) else ("background-color: #ffe3e3;" if not is_wip else "background-color: #f8d7da;")
                    cell_css = f"{bg_part} color: #dc3545; font-weight: bold;"
            elif "rework" in col_low:
                if parse_rework_int(row[col_n]) > 0:
                    bg_part = (
                        "background-color: #fff3cd;"
                        if (is_wip and wip_is_hold)
                        else ("background-color: #d4edda;" if is_wip else "background-color: #fff4e6;")
                    )
                    cell_css = f"{bg_part} color: #d9480f; font-weight: bold;"
            out_styles.append(cell_css)
        return out_styles
    return _style_fn

def lookup_existing_spc_5pts(spc_group, wafer_id):
    if not spc_group or not wafer_id:
        return ("", "", "", "", "")
    df_spc, _ = fetch_route_data_via_csv("SPC Viewer")
    if df_spc is None or df_spc.empty:
        return ("", "", "", "", "")
    g_col = next((c for c in df_spc.columns if str(c).strip().lower() == "group"), "Group")
    w_col = next((c for c in df_spc.columns if str(c).strip().lower() in ("wafer_id", "wafer id")), "Wafer_ID")
    if g_col not in df_spc.columns or w_col not in df_spc.columns:
        return ("", "", "", "", "")
    sub = df_spc[
        (df_spc[g_col].astype(str).str.strip().str.upper() == str(spc_group).strip().upper())
        & (df_spc[w_col].astype(str).str.strip().str.upper() == str(wafer_id).strip().upper())
    ]
    if sub.empty:
        return ("", "", "", "", "")
    last_r = sub.iloc[-1]
    return tuple(str(last_r.get(f"Pt_{i}", "")).strip() for i in range(1, 6))

def compute_spc_5pt_metrics(raw_pts):
    """解析 [Center, Top, Left, Bottom, Right] 五點量測值，5 點皆有效時回傳 (pts_float_list, avg_str, unif_str)"""
    vals = []
    for p in (raw_pts or []):
        s = str(p or "").strip().replace(",", "")
        if not s:
            return None
        try:
            vals.append(float(s))
        except ValueError:
            return None
    if len(vals) != 5:
        return None
    avg_v = sum(vals) / 5.0
    unif_v = ((max(vals) - min(vals)) / (2.0 * abs(avg_v)) * 100.0) if abs(avg_v) > 1e-12 else 0.0
    avg_str = f"{avg_v:.2f}".rstrip("0").rstrip(".")
    unif_str = f"{unif_v:.2f}"
    return vals, avg_str, unif_str

def _upsert_local_spc_viewer_df(spc_group, time_str, wafer_id, pts_5, avg_str, unif_str, recipe_str):
    std_cols = ["Group", "Time", "Wafer_ID", "Pt_1", "Pt_2", "Pt_3", "Pt_4", "Pt_5", "Avg", "Unif", "Recipe"]
    df_cur, _ = fetch_route_data_via_csv("SPC Viewer")
    if df_cur is None or df_cur.empty:
        df_s = pd.DataFrame(columns=std_cols)
    else:
        df_s = df_cur.copy()
        for sc in std_cols:
            if sc not in df_s.columns:
                df_s[sc] = ""
    g_col = next((c for c in df_s.columns if str(c).strip().lower() == "group"), "Group")
    t_col = next((c for c in df_s.columns if str(c).strip().lower() == "time"), "Time")
    w_col = next((c for c in df_s.columns if str(c).strip().lower() in ("wafer_id", "wafer id")), "Wafer_ID")
    r_col = next((c for c in df_s.columns if str(c).strip().lower() == "recipe"), "Recipe")
    avg_col = next((c for c in df_s.columns if str(c).strip().lower() == "avg"), "Avg")
    unif_col = next((c for c in df_s.columns if str(c).strip().lower() == "unif"), "Unif")

    mask = (
        (df_s[g_col].astype(str).str.strip().str.upper() == str(spc_group).strip().upper())
        & (df_s[w_col].astype(str).str.strip().str.upper() == str(wafer_id).strip().upper())
    )
    row_vals = {
        g_col: str(spc_group).strip(),
        t_col: str(time_str).strip(),
        w_col: str(wafer_id).strip(),
        "Pt_1": f"{pts_5[0]:g}" if isinstance(pts_5[0], float) else str(pts_5[0]),
        "Pt_2": f"{pts_5[1]:g}" if isinstance(pts_5[1], float) else str(pts_5[1]),
        "Pt_3": f"{pts_5[2]:g}" if isinstance(pts_5[2], float) else str(pts_5[2]),
        "Pt_4": f"{pts_5[3]:g}" if isinstance(pts_5[3], float) else str(pts_5[3]),
        "Pt_5": f"{pts_5[4]:g}" if isinstance(pts_5[4], float) else str(pts_5[4]),
        avg_col: str(avg_str),
        unif_col: str(unif_str),
        r_col: str(recipe_str).strip(),
    }
    if mask.any():
        for k_col, v_col in row_vals.items():
            if k_col in df_s.columns:
                df_s.loc[mask, k_col] = v_col
    else:
        nr = {c: row_vals.get(c, "") for c in df_s.columns}
        df_s = pd.concat([df_s, pd.DataFrame([nr])], ignore_index=True)
    set_optimistic_sheet_df("SPC Viewer", df_s)

def render_spc_5pt_expander(spc_group_val, tw_id, ts_no, key_prefix, target_data_aria_label):
    """在填有 SPC Group 的站點彈出視窗內，渲染可收放的 5 點量測欄位 (Center/Top/Left/Bottom/Right)，並自動將平均填入 SPC data"""
    if not spc_group_val:
        return None
    ex_pts = lookup_existing_spc_5pts(spc_group_val, tw_id)
    has_existing = any(bool(x) for x in ex_pts)
    with st.expander(f"📐 SPC 5-Point Measurement (SPC Group: {spc_group_val})", expanded=has_existing):
        st.caption("填寫 5 點量測數值（依序對應 `SPC Viewer` 工作表之 `Pt_1`～`Pt_5`），填滿 5 點後平均值將自動帶入 `SPC data`：")
        p_cols = st.columns(5)
        labels = [
            ("Center", ex_pts[0]),
            ("Top", ex_pts[1]),
            ("Left", ex_pts[2]),
            ("Bottom", ex_pts[3]),
            ("Right", ex_pts[4]),
        ]
        pt_inputs = []
        for idx_p, (lbl_p, def_v) in enumerate(labels):
            with p_cols[idx_p]:
                val_p = st.text_input(
                    lbl_p,
                    value=def_v,
                    key=f"{key_prefix}_pt{idx_p+1}_{tw_id}_{ts_no}",
                    placeholder=f"Pt_{idx_p+1}",
                )
                pt_inputs.append(val_p)

        calc_res = compute_spc_5pt_metrics(pt_inputs)
        if calc_res is not None:
            pts_f_pre, avg_s, unif_s = calc_res
            rng_s = f"{(max(pts_f_pre) - min(pts_f_pre)):.2f}".rstrip("0").rstrip(".")
            st.info(f"📊 **5 點平均 (Avg)：`{avg_s}`** ｜ **Range (Max-Min)：`{rng_s}`** ｜ **Uniformity：`{unif_s}%`**（送出後自動更新 `SPC data` 並寫入 `SPC Viewer` 工作表）")

        target_lbl_json = json.dumps(target_data_aria_label)
        components.html(
            f"""
            <script>
            (function() {{
                const pWin = window.parent;
                const pDoc = pWin.document;
                const targetAria = {target_lbl_json};
                const ptLabels = ["Center", "Top", "Left", "Bottom", "Right"];
                function getDlg() {{
                    return pDoc.querySelector('div[role="dialog"]') || pDoc.querySelector('[data-testid="stDialog"]') || pDoc;
                }}
                function bindLiveAvg() {{
                    const dlg = getDlg();
                    const ptInputs = ptLabels.map(l => dlg.querySelector('input[aria-label="' + l + '"]')).filter(Boolean);
                    const spcInput = dlg.querySelector('input[aria-label="' + targetAria + '"]');
                    if (ptInputs.length !== 5 || !spcInput) return;
                    ptInputs.forEach(inp => {{
                        if (inp.__spcAvgBound) return;
                        inp.__spcAvgBound = true;
                        inp.addEventListener('input', () => {{
                            const nums = ptInputs.map(el => parseFloat((el.value || '').replace(/,/g, '').trim()));
                            if (nums.every(n => !isNaN(n))) {{
                                const avg = nums.reduce((a, b) => a + b, 0) / 5.0;
                                const avgStr = String(Math.round(avg * 100) / 100);
                                const prev = spcInput.value;
                                const proto = pWin.HTMLInputElement ? pWin.HTMLInputElement.prototype : HTMLInputElement.prototype;
                                Object.getOwnPropertyDescriptor(proto, 'value').set.call(spcInput, avgStr);
                                if (spcInput._valueTracker) spcInput._valueTracker.setValue(prev);
                                spcInput.dispatchEvent(new (pWin.InputEvent || Event)('input', {{ bubbles: true }}));
                                spcInput.dispatchEvent(new Event('change', {{ bubbles: true }}));
                            }}
                        }});
                    }});
                }}
                bindLiveAvg();
                setInterval(bindLiveAvg, 250);
            }})();
            </script>
            """,
            height=0,
        )
    return pt_inputs

def _reset_defect_dialog_state(prefix_str, tw_id, ts_no):
    """開啟彈出視窗前重設同站多筆 Defect 暫存狀態，確保永遠載入試算表最新內容"""
    safe_s = clean_step(ts_no)
    base_p = f"{prefix_str}_mdef_{tw_id}_{safe_s}"
    st.session_state.pop(f"{base_p}_cnt", None)
    for idx_cl in range(1, 12):
        for sub_k in ("dt", "dd", "mode", "files"):
            st.session_state.pop(f"{base_p}_{sub_k}_{idx_cl}", None)

def _inc_multi_defect_cnt(cnt_key):
    st.session_state[cnt_key] = min(10, int(st.session_state.get(cnt_key, 1) or 1) + 1)

def _dec_multi_defect_cnt(cnt_key, base_prefix):
    cur_c = int(st.session_state.get(cnt_key, 1) or 1)
    if cur_c > 1:
        for sub_k in ("dt", "dd", "mode", "files"):
            st.session_state.pop(f"{base_prefix}_{sub_k}_{cur_c}", None)
        st.session_state[cnt_key] = cur_c - 1

def render_multi_defect_editor_ui(prefix_str, tw_id, safe_s_no, raw_def_desc, raw_result_val, allow_img_mode_choice=True):
    """
    同站多筆 Defect 動態清單編輯器：
    - 支援一鍵『➕ 新增同站 Defect 項目』與『➖ 移除最後一項』（僅局部刷新彈出視窗，不關閉對話框）
    - 每一筆 Defect 可獨立填寫 Defect Type、異常事實描述，並各自獨立上傳多張專屬照片！
    """
    existing_entries = parse_station_defect_entries(raw_def_desc, raw_result_val)
    base_p = f"{prefix_str}_mdef_{tw_id}_{safe_s_no}"
    cnt_key = f"{base_p}_cnt"
    if cnt_key not in st.session_state:
        st.session_state[cnt_key] = max(1, len(existing_entries))

    cur_cnt = max(1, int(st.session_state.get(cnt_key, 1) or 1))

    hdr_c1, hdr_c2, hdr_c3 = st.columns([2.6, 1.15, 0.95], vertical_alignment="center")
    with hdr_c1:
        st.markdown(
            f"**🧩 同站異常明細清單（目前共 `{cur_cnt}` 項 Defect — Case Center 將自動拆為 `{cur_cnt}` 筆獨立 Issue ID）**"
        )
    with hdr_c2:
        st.button(
            "➕ 新增同站 Defect",
            key=f"{base_p}_add_btn",
            use_container_width=True,
            on_click=_inc_multi_defect_cnt,
            args=(cnt_key,),
        )
    with hdr_c3:
        st.button(
            "➖ 移除末項",
            key=f"{base_p}_rem_btn",
            disabled=(cur_cnt <= 1),
            use_container_width=True,
            on_click=_dec_multi_defect_cnt,
            args=(cnt_key, base_p),
        )

    collected_items = []
    for idx_1 in range(1, cur_cnt + 1):
        ex_item = existing_entries[idx_1 - 1] if (idx_1 - 1) < len(existing_entries) else {
            "idx": idx_1,
            "defect_type": "",
            "defect_desc": "",
            "imgs": [],
        }
        ex_imgs_i = list(ex_item.get("imgs") or [])
        try:
            card_ctx = st.container(border=True)
        except TypeError:
            card_ctx = st.container()

        with card_ctx:
            f_c1, f_c2 = st.columns([1.05, 1.95])
            with f_c1:
                dt_val = st.text_input(
                    f"🏷️ Defect #{idx_1} 類型 (Defect Type)",
                    value=str(ex_item.get("defect_type", "")),
                    placeholder="如：Chipping / 表面汙染 / Scratch...",
                    key=f"{base_p}_dt_{idx_1}",
                )
            with f_c2:
                dd_val = st.text_input(
                    f"📝 Defect #{idx_1} 異常事實描述 (Defect Description)",
                    value=str(ex_item.get("defect_desc", "")),
                    placeholder="填寫此項缺陷事實描述（自動帶入該筆 Case 與單頁 PPT）...",
                    key=f"{base_p}_dd_{idx_1}",
                )

            mode_i = "append" if ex_imgs_i else "overwrite"
            if ex_imgs_i:
                st.caption(f"📷 Defect #{idx_1} 目前已綁定 **{len(ex_imgs_i)}** 張專屬照片：")
                st.markdown(
                    render_multi_images_gallery_html(join_result_image_urls(ex_imgs_i), max_w=115, max_h=82),
                    unsafe_allow_html=True,
                )
                if allow_img_mode_choice:
                    m_choice = st.radio(
                        f"Defect #{idx_1} 照片更新方式",
                        options=["➕ 附加新照片（保留此項現有照片）", "🔄 覆蓋此項照片（以新上傳取代）", "🗑️ 清空此項所有照片"],
                        index=0,
                        horizontal=True,
                        label_visibility="collapsed",
                        key=f"{base_p}_mode_{idx_1}",
                    )
                    if m_choice.startswith("🔄"):
                        mode_i = "overwrite"
                    elif m_choice.startswith("🗑️"):
                        mode_i = "clear"
                    else:
                        mode_i = "append"

            up_files_i = st.file_uploader(
                f"📷 上傳 Defect #{idx_1} 專屬照片（可按住 Ctrl / Shift 一次複選或拖曳多張圖片）",
                type=["png", "jpg", "jpeg"],
                accept_multiple_files=True,
                disabled=(mode_i == "clear"),
                key=f"{base_p}_files_{idx_1}",
            )

            collected_items.append({
                "idx": idx_1,
                "defect_type": dt_val.strip(),
                "defect_desc": dd_val.strip(),
                "existing_imgs": ex_imgs_i,
                "img_mode": mode_i,
                "uploaded_files": up_files_i or [],
            })

    return collected_items

def prepare_multi_defect_submission(multi_defect_items):
    """
    將 `render_multi_defect_editor_ui` 收集之多筆 Defect 轉換為：
    (packed_def_desc_str, optimistic_tagged_result_str, serializable_bg_plan, has_any_new_uploads)
    """
    desc_records = []
    per_def_opt_urls = []
    bg_plan = []
    any_uploads = False

    for item in (multi_defect_items or []):
        desc_records.append({
            "defect_type": item.get("defect_type", ""),
            "defect_desc": item.get("defect_desc", ""),
        })
        ex_imgs = list(item.get("existing_imgs") or [])
        mode_s = str(item.get("img_mode") or "append")
        up_list = item.get("uploaded_files") or []
        if not isinstance(up_list, list):
            up_list = [up_list]

        payloads_i = []
        opt_durls_i = []
        if mode_s != "clear":
            for f_obj in up_list:
                if f_obj is not None:
                    rb = f_obj.getvalue()
                    if rb:
                        mt = getattr(f_obj, "type", "") or "image/png"
                        payloads_i.append((rb, mt))
                        opt_durls_i.append(f"data:{mt};base64,{base64.b64encode(rb).decode('ascii')}")

        if payloads_i:
            any_uploads = True

        if mode_s == "clear":
            opt_final_i = []
        elif opt_durls_i:
            opt_final_i = (ex_imgs + opt_durls_i) if mode_s == "append" else opt_durls_i
        else:
            opt_final_i = ex_imgs

        per_def_opt_urls.append(opt_final_i)
        bg_plan.append({
            "existing_imgs": ex_imgs,
            "img_mode": mode_s,
            "payloads": payloads_i,
        })

    packed_desc = pack_station_defect_descriptions(desc_records)
    packed_opt_res = pack_tagged_result_images(per_def_opt_urls)
    return packed_desc, packed_opt_res, bg_plan, any_uploads

def resolve_multi_defect_cloud_result_str(bg_plan):
    """於背景執行緒逐項將新上傳圖片傳至圖床，並組裝出帶 `[D1]` / `[D2]` 標籤之最終雲端 Result 字串"""
    per_def_cloud_urls = []
    for slot in (bg_plan or []):
        mode_s = str(slot.get("img_mode") or "append")
        keep_http = [
            re.sub(r"^\[\s*D\d+\s*\]\s*", "", str(u).strip(), flags=re.IGNORECASE).strip()
            for u in (slot.get("existing_imgs") or [])
            if re.sub(r"^\[\s*D\d+\s*\]\s*", "", str(u).strip(), flags=re.IGNORECASE).strip().lower().startswith(("http://", "https://"))
        ]
        pls = list(slot.get("payloads") or [])
        if mode_s == "clear":
            per_def_cloud_urls.append([])
        elif pls:
            up_urls = upload_image_bytes_list_to_freeimage(pls)
            if mode_s == "append":
                per_def_cloud_urls.append(keep_http + up_urls)
            else:
                per_def_cloud_urls.append(up_urls if up_urls else keep_http)
        else:
            per_def_cloud_urls.append(keep_http)
    return pack_tagged_result_images(per_def_cloud_urls)

@make_auto_dismiss_dialog(" ", width="large")
def show_ongoing_action_dialog(tw_id, ts_no, target_row_dict, avail_steps):
    safe_ts_no = clean_step(ts_no)
    rw_col_og_hdr = find_rework_col(target_row_dict.keys())
    curr_step_rw_cnt = parse_rework_int(target_row_dict.get(rw_col_og_hdr, "")) if rw_col_og_hdr else 0
    rw_hdr_badge = f" | **Rework次數:** `{curr_step_rw_cnt}`" if (rw_col_og_hdr or curr_step_rw_cnt > 0) else ""
    st.markdown(f"**Wafer ID:** `{tw_id}` | **Step:** `{safe_ts_no}`{rw_hdr_badge}")
    st.caption("*(💡 This Wafer ID has been synced to the Wafer History tab)*")
    
    df_route_hist, _ = fetch_route_data_via_csv("route_template")
    df_logs_hist, _ = fetch_route_data_via_csv("wafer_status")
    hold_map_hist = build_log_hold_note_map(df_logs_hist) if not df_logs_hist.empty else {}
    step_rec_map_hist = build_step_action_record_map(df_logs_hist, tw_id) if not df_logs_hist.empty else {}

    fco_key = next((k for k in target_row_dict.keys() if "check out" in str(k).lower()), "Check out Time")
    current_status = str(target_row_dict.get(fco_key, "")).strip().upper()
    is_held = (current_status == "HOLD")
    is_scrap = (current_status == "SCRP")
    
    hn_key = next((k for k in target_row_dict.keys() if str(k).strip().lower() in ["action record", "hold note"]), "Hold Note")
    active_hold_note = str(target_row_dict.get(hn_key, "")).strip()
    if not active_hold_note:
        active_hold_note = hold_map_hist.get((str(tw_id).strip().upper(), safe_ts_no), "")

    if is_scrap:
        if active_hold_note:
            st.error(f"This wafer is currently SCRAPPED.\n\n**Scrap Note:** {active_hold_note}")
        else:
            st.error("This wafer is currently SCRAPPED.")
    elif is_held:
        if active_hold_note:
            st.warning(f"This wafer is currently on HOLD.\n\n**Hold Note:** {active_hold_note}")
        else:
            st.warning("This wafer is currently on HOLD. *(No Hold Note recorded)*")
    
    st.markdown("**Process Parameters**")
    c1, c2, c3 = st.columns(3)
    with c1:
        edit_tool = st.text_input("Process Tool", value=target_row_dict.get("Process Tool", ""))
    with c2:
        edit_recipe = st.text_input("Process Recipe", value=target_row_dict.get("Recipe", ""))
    with c3:
        edit_cp = st.text_input("Check Point", value=target_row_dict.get("Check point", ""))
    
    is_wc_ongoing = is_wafer_check_row(target_row_dict)
    spc_res_k_og = next((k for k in target_row_dict.keys() if str(k).strip().lower() in ("spc result", "spc_result")), "SPC Result")
    prev_res_raw_og = str(target_row_dict.get(spc_res_k_og, "")).strip()
    prev_wc_og = prev_res_raw_og.upper()
    def_desc_k_og = find_defect_desc_col(target_row_dict.keys()) or "Defect Description"
    prev_def_desc_og = str(target_row_dict.get(def_desc_k_og, "")).strip()

    og_d_col1, og_d_col2 = st.columns([1.15, 1.45])
    with og_d_col1:
        st.markdown("**Data**")
        spc_data = st.text_input("**Data**", label_visibility="collapsed")
    with og_d_col2:
        if is_wc_ongoing:
            st.markdown("**🔍 Wafer Check Result** *(預設 Pass；選 Defect 可登記同站多筆異常)*")
            og_res_opts = ["Pass", "Defect"]
            def_wc_idx_og = 1 if prev_wc_og == "DEFECT" else 0
        else:
            st.markdown("**🔍 Check / SPC Result (線上檢驗 / Defect 登記)**")
            keep_lbl_og = (
                f"保持原值 ({prev_res_raw_og})"
                if prev_res_raw_og and prev_wc_og not in ("PASS", "DEFECT")
                else "未設定 / 自動判定"
            )
            og_res_opts = [keep_lbl_og, "Pass", "Defect", "清除判定"]
            if prev_wc_og == "PASS":
                def_wc_idx_og = 1
            elif prev_wc_og == "DEFECT":
                def_wc_idx_og = 2
            else:
                def_wc_idx_og = 0

        picked_og_res = st.radio(
            "Wafer Check Result",
            options=og_res_opts,
            index=def_wc_idx_og,
            horizontal=True,
            label_visibility="collapsed",
            key=f"og_wc_res_{tw_id}_{safe_ts_no}",
        )

    if picked_og_res in ("Pass", "Defect"):
        wc_result_ongoing = picked_og_res
    elif picked_og_res == "清除判定":
        wc_result_ongoing = "__CLEAR__"
    else:
        wc_result_ongoing = None

    spc_group_ongoing = extract_row_spc_group(target_row_dict)
    spc_5pts_ongoing = render_spc_5pt_expander(spc_group_ongoing, tw_id, safe_ts_no, "og_spc", "**Data**")

    wc_def_desc_ongoing = ""
    og_multi_defect_items = None
    result_images = []

    if wc_result_ongoing == "Defect":
        og_multi_defect_items = render_multi_defect_editor_ui(
            "og",
            tw_id,
            safe_ts_no,
            prev_def_desc_og,
            target_row_dict.get("Result", ""),
            allow_img_mode_choice=True,
        )
    else:
        st.markdown("**📝 Defect Description / 檢驗備註** *(選填)*")
        wc_def_desc_ongoing = st.text_input(
            "Defect Description",
            value=prev_def_desc_og,
            placeholder="可填寫站點備註；若需登錄同站多筆 Defect 並分別綁定照片，請先將上方判定選為 Defect...",
            label_visibility="collapsed",
            key=f"og_def_desc_{tw_id}_{safe_ts_no}",
        )
        result_images = st.file_uploader(
            "**Result Images (可一次選取或拖曳多張圖片上傳)**",
            type=["png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key=f"img_{tw_id}_{safe_ts_no}",
        )
    
    st.markdown("---")
    t_fold_og, s_fold_og, l_fold_og, w_fold_og = resolve_tool_log_folder_path(edit_tool, safe_ts_no, tw_id)
    st.markdown(
        f"**📂 上傳機台 Log 檔 (Machine / Tool Log — 格式不限，可一次選取或拖曳多個檔案)** "
        f"<span style='font-size:12.5px; font-weight:normal;'>"
        f"（<a href='{TOOL_LOG_DRIVE_ROOT_URL}' target='_blank' style='color:#0d6efd; text-decoration:none;'>開啟 Google Drive 最外層資料夾 ↗</a>）</span>",
        unsafe_allow_html=True,
    )
    st.caption(
        f"📁 自動歸檔資料夾路徑：`Lot Action - Tool Log` ➔ `{t_fold_og}` ➔ `{s_fold_og}` ➔ `{l_fold_og}` ➔ `{w_fold_og}`"
    )
    existing_tlogs_og_html = extract_existing_step_tool_logs_html(df_logs_hist, tw_id, safe_ts_no)
    if existing_tlogs_og_html:
        st.markdown(
            f"<div style='background:#f8f9fa; border:1px solid #e9ecef; border-radius:6px; padding:6px 10px; margin-bottom:6px;'>"
            f"<div style='font-size:12px; font-weight:bold; color:#0b7285;'>📎 此站點已歸檔之機台 Log 檔：</div>"
            f"{existing_tlogs_og_html}</div>",
            unsafe_allow_html=True,
        )
    og_tool_log_files = st.file_uploader(
        "Upload Machine Tool Log Files (Ongoing)",
        type=None,
        accept_multiple_files=True,
        label_visibility="collapsed",
        key=f"og_tlog_files_{tw_id}_{safe_ts_no}",
    )

    st.markdown("---")
    st.markdown("**Wafer Action**")
    
    if is_scrap:
        options = ["Unscrap"]
    elif is_held:
        options = ["Release Hold", "Rework"]
    else:
        options = ["Check Out", "Save Data Only", "Rework", "Jump / Skip Stage", "Hold", "Bank in", "Scrap"]
        
    action_type = st.radio("Wafer Action Options", options=options, horizontal=True, label_visibility="collapsed")
    
    jump_target, comment = None, ""
    if action_type == "Rework":
        avail_cleaned = [clean_step(s) for s in (avail_steps or []) if clean_step(s)]
        if safe_ts_no in avail_cleaned:
            curr_pos_rw = avail_cleaned.index(safe_ts_no)
            rw_cand_steps = avail_cleaned[: curr_pos_rw + 1]
        else:
            rw_cand_steps = avail_cleaned if avail_cleaned else [safe_ts_no]

        step_label_map_rw = {}
        skip_steps_rw = set()
        if not df_route_hist.empty:
            w_cols_rw = [c for c in df_route_hist.columns if "wafer" in str(c).lower()]
            s_col_rw = next((c for c in df_route_hist.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
            d_col_rw = next((c for c in df_route_hist.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
            m_col_rw = next((c for c in df_route_hist.columns if "module" in str(c).lower()), "Module")
            t_col_rw = next((c for c in df_route_hist.columns if "tool" in str(c).lower()), "Process Tool")
            f_col_rw = next((c for c in df_route_hist.columns if "check out" in str(c).lower()), "Check out Time")
            rw_c_rw = find_rework_col(df_route_hist.columns)
            if w_cols_rw and s_col_rw in df_route_hist.columns:
                sub_rw_df = df_route_hist[df_route_hist[w_cols_rw[0]].astype(str).str.strip().str.upper() == str(tw_id).strip().upper()]
                for _, rr in sub_rw_df.iterrows():
                    sc_v = clean_step(rr.get(s_col_rw, ""))
                    if not sc_v:
                        continue
                    f_u = str(rr.get(f_col_rw, "")).strip().upper()
                    if f_u == "SKIP" and sc_v != safe_ts_no:
                        skip_steps_rw.add(sc_v)
                    desc_v = str(rr.get(d_col_rw, "")).strip()
                    mod_v = str(rr.get(m_col_rw, "")).strip()
                    tool_v = re.sub(r"\s+", " ", str(rr.get(t_col_rw, "")).strip())
                    rw_n = parse_rework_int(rr.get(rw_c_rw, "")) if rw_c_rw else 0
                    meta_p = " / ".join([x for x in (mod_v, tool_v) if x])
                    rw_p = f" [已 Rework {rw_n} 次]" if rw_n > 0 else ""
                    cur_p = " (目前當站)" if sc_v == safe_ts_no else ""
                    step_label_map_rw[sc_v] = (
                        f"Step {sc_v} — {desc_v}"
                        + (f" ({meta_p})" if meta_p else "")
                        + rw_p
                        + cur_p
                    )

        non_skip_rw_opts = [s for s in rw_cand_steps if s not in skip_steps_rw]
        final_rw_opts = non_skip_rw_opts if non_skip_rw_opts else rw_cand_steps
        def_rw_idx = max(0, len(final_rw_opts) - 1)

        rw_c1, rw_c2 = st.columns([1.25, 1.55])
        with rw_c1:
            jump_target = st.selectbox(
                "🔄 Rework 跳回站點 (選擇重工起始站):",
                options=final_rw_opts,
                index=def_rw_idx,
                format_func=lambda s: step_label_map_rw.get(s, f"Step {s}"),
                key=f"og_rw_target_{tw_id}_{safe_ts_no}",
            )
        with rw_c2:
            comment = st.text_input(
                "📝 Reason for rework (重工原因 — 將寫入 Wafer History):",
                placeholder="例如：顯影偏移重工 / 蝕刻殘留補做...",
                key=f"og_rw_reason_{tw_id}_{safe_ts_no}",
            )
        st.caption(
            f"💡 送出後將自動清除 `Step {jump_target}` ～ `Step {safe_ts_no}` 區間內非 SKIP 站點之過站時間、"
            f"將 `Rework次數` 自動 `+1`，並同步寫入 `route_template` 與 `wafer_status` (Wafer History)。"
        )
    elif action_type == "Jump / Skip Stage":
        jump_target = st.selectbox("Jump to step (Forward or Backward):", options=avail_steps)
        comment = st.text_input("Reason for jump/skip:")
    elif action_type == "Hold":
        comment = st.text_input("Reason for hold:")
    elif action_type == "Bank in":
        comment = st.text_input("Reason for bank:")
    elif action_type == "Scrap":
        comment = st.text_input("Reason for scrap:")
    elif action_type == "Unscrap":
        comment = st.text_input("Reason for unscrap:")
    elif action_type == "Release Hold":
        comment = st.text_input("Reason for release:")
        
    if st.button("Confirm and Submit", type="primary", use_container_width=True):
        action_name = ""
        if action_type == "Check Out":
            action_name = "Check out"
        elif action_type == "Save Data Only":
            action_name = "Key in data"
        elif action_type == "Rework":
            action_name = "Rework"
        elif action_type == "Jump / Skip Stage":
            action_name = "Jump / Skip Stage"
        elif action_type == "Hold":
            action_name = "Hold"
        elif action_type == "Release Hold":
            action_name = "Unhold"
        elif action_type == "Bank in":
            action_name = "Bank"
        elif action_type == "Scrap":
            action_name = "Scrap"
        elif action_type == "Unscrap":
            action_name = "Unscrap"
        
        st.session_state.ongoing_dialog_open = False
        st.session_state.ongoing_action = {
            "name": action_name, 
            "w_id": tw_id, 
            "s_no": safe_ts_no,
            "spc": spc_data, 
            "spc_group": spc_group_ongoing,
            "spc_5pts": spc_5pts_ongoing,
            "is_wafer_check": is_wc_ongoing,
            "wafer_check_res": wc_result_ongoing,
            "defect_desc": wc_def_desc_ongoing,
            "multi_defects": og_multi_defect_items,
            "imgs": result_images, 
            "tool_logs": og_tool_log_files,
            "jump_step": jump_target, 
            "comment": comment,
            "tool": edit_tool,
            "recipe": edit_recipe,
            "cp": edit_cp,
            "avail_steps": avail_steps,
            "orig_row": target_row_dict
        }
        st.rerun()

    st.markdown("---")
    with st.expander("📜 View Wafer History", expanded=True):
        if not df_route_hist.empty:
            wafer_col_list = [c for c in df_route_hist.columns if "Wafer" in c or "wafer" in c]
            if wafer_col_list:
                actual_string_col = wafer_col_list[0]
                filtered_route = df_route_hist[df_route_hist[actual_string_col].astype(str).str.upper() == str(tw_id).upper()]
                if not filtered_route.empty:
                    display_route = filtered_route.copy().reset_index(drop=True)
                    if "Step" in display_route.columns:
                        display_route["Step"] = display_route["Step"].apply(clean_step)
                    
                    hn_col_hist = find_mother_record_col(display_route.columns)
                    if not hn_col_hist:
                        display_route["Action Record"] = ""
                        hn_col_hist = "Action Record"

                    if step_rec_map_hist:
                        for idx, r in display_route.iterrows():
                            s_clean = clean_step(r.get("Step", ""))
                            if s_clean in step_rec_map_hist:
                                display_route.at[idx, hn_col_hist] = step_rec_map_hist[s_clean]

                    wip_row_idx = 0
                    wip_is_hold = False
                    fco_col_hist = next((c for c in display_route.columns if "check out" in str(c).lower()), "Check out Time")
                    has_scrap_h = False
                    for idx, row in display_route.iterrows():
                        co_val = str(row.get(fco_col_hist, "")).strip().upper()
                        if co_val == "SCRP":
                            has_scrap_h = True
                            break
                    
                    if not has_scrap_h:
                        for idx, row in display_route.iterrows():
                            co_val = str(row.get(fco_col_hist, "")).strip().upper()
                            if co_val in ["", "NAN", "INPR", "HOLD", "BANK"]:
                                wip_row_idx = idx
                                if co_val == "HOLD":
                                    wip_is_hold = True
                                break

                    target_cols_order = [
                        "step", "stage owner", "step description", "process tool", "recipe", 
                        "check point", "spc data", "result", "check out time", "rework次數", "q time", 
                        "spc group", "target", "ucl", "lcl", "spc result", "defect description"
                    ]
                    final_cols = []
                    for tgt in target_cols_order:
                        for c in display_route.columns:
                            if str(c).strip().lower() == tgt:
                                final_cols.append(c)
                                break
                    rw_col_og_tbl = find_rework_col(display_route.columns)
                    if rw_col_og_tbl and rw_col_og_tbl not in final_cols:
                        final_cols.append(rw_col_og_tbl)
                    if hn_col_hist and hn_col_hist not in final_cols:
                        final_cols.append(hn_col_hist)
                                
                    display_route = enrich_route_df_spc_results(display_route)
                    spc_res_col_og = next((c for c in display_route.columns if str(c).strip().lower() in ("spc result", "spc_result")), None)
                    if spc_res_col_og and spc_res_col_og not in final_cols:
                        final_cols.append(spc_res_col_og)
                    display_route_show = normalize_df_result_col_for_preview(display_route[final_cols])
                    col_cfg = {"Result": st.column_config.ImageColumn("Result (預覽圖片)", help="上傳的檢驗圖片（若有多張顯示首張縮圖）")}
                    for col_name in display_route_show.columns:
                        c_lower = str(col_name).lower().strip()
                        if c_lower in ["hold note", "hold_note", "action record"]:
                            col_cfg[col_name] = st.column_config.TextColumn("Action Record", width="large")
                        elif c_lower in ["step description", "recipe", "defect description", "defect_description"]:
                            col_cfg[col_name] = st.column_config.TextColumn(width="large")

                    styled_display_route = display_route_show.style.apply(
                        make_route_row_styler(wip_row_idx, has_scrap_h, wip_is_hold, spc_res_col_og or "SPC Result"),
                        axis=1,
                    )
                    st.dataframe(styled_display_route, use_container_width=True, hide_index=True, column_config=col_cfg)
                else:
                    st.info("No history found for this wafer.")
        else:
            st.info("Cannot connect to history database.")

@st.dialog("Edit History Data", width="large")
def show_history_edit_dialog(tw_id, ts_no, target_row_dict):
    safe_s_no = clean_step(ts_no)
    st.markdown(f"**Wafer ID:** `{tw_id}` | **Step:** `{safe_s_no}`")
    st.info("Note: Modifications here will overwrite the Route Template records.")
    
    st.markdown("**Process Parameters**")
    c1, c2, c3 = st.columns(3)
    with c1:
        edit_tool = st.text_input("Process Tool", value=str(target_row_dict.get("Process Tool", "")))
    with c2:
        edit_recipe = st.text_input("Process Recipe", value=str(target_row_dict.get("Recipe", "")))
    with c3:
        edit_cp = st.text_input("Check Point", value=str(target_row_dict.get("Check point", "")))
    
    current_comment = str(target_row_dict.get("SPC data", "")).strip()
    if not current_comment:
        current_comment = str(target_row_dict.get("Comments", "")).strip()
    if not current_comment:
        current_comment = str(target_row_dict.get("備註", "")).strip()

    spc_res_k_h = next(
        (k for k in target_row_dict.keys() if str(k).strip().lower() in ("spc result", "spc_result")),
        "SPC Result",
    )
    prev_res_raw = str(target_row_dict.get(spc_res_k_h, "")).strip()
    prev_res_u = prev_res_raw.upper()
    is_wc_hist = is_wafer_check_row(target_row_dict)

    cd_spc, cd_res = st.columns([1.15, 1.45])
    with cd_spc:
        st.markdown("**SPC Data**")
        spc_data = st.text_input("Update SPC Data:", value=current_comment, label_visibility="collapsed")
    with cd_res:
        st.markdown("**🔍 Check / SPC Result (事後補登判定)**")
        if is_wc_hist:
            res_opts = ["Pass", "Defect"]
            def_res_idx = 1 if prev_res_u == "DEFECT" else 0
        else:
            keep_lbl = f"保持原值 ({prev_res_raw})" if prev_res_raw and prev_res_u not in ("PASS", "DEFECT") else "未設定 / 自動判定"
            res_opts = [keep_lbl, "Pass", "Defect", "清除判定"]
            if prev_res_u == "PASS":
                def_res_idx = 1
            elif prev_res_u == "DEFECT":
                def_res_idx = 2
            else:
                def_res_idx = 0
        picked_res_opt = st.radio(
            "Check / SPC Result",
            options=res_opts,
            index=def_res_idx,
            horizontal=True,
            label_visibility="collapsed",
            key=f"hist_wc_res_{tw_id}_{safe_s_no}",
        )

    spc_group_hist = extract_row_spc_group(target_row_dict)
    spc_5pts_hist = render_spc_5pt_expander(spc_group_hist, tw_id, safe_s_no, "hist_spc", "Update SPC Data:")

    def_desc_k_h = find_defect_desc_col(target_row_dict.keys()) or "Defect Description"
    prev_def_desc_h = str(target_row_dict.get(def_desc_k_h, "")).strip()
    existing_img_urls = parse_result_image_urls(target_row_dict.get("Result", ""))

    hist_multi_defect_items = None
    edit_defect_desc = prev_def_desc_h
    img_mode = "overwrite"
    result_images = []

    if picked_res_opt == "Defect":
        hist_multi_defect_items = render_multi_defect_editor_ui(
            "hist",
            tw_id,
            safe_s_no,
            prev_def_desc_h,
            target_row_dict.get("Result", ""),
            allow_img_mode_choice=True,
        )
    else:
        st.markdown("**📝 Defect Description / 檢驗備註**")
        edit_defect_desc = st.text_input(
            "Update Defect Description:",
            value=prev_def_desc_h,
            placeholder="可填寫檢驗備註；若需登錄同站多筆 Defect 並分別綁定照片，請先將上方判定選為 Defect...",
            label_visibility="collapsed",
            key=f"hist_def_desc_{tw_id}_{safe_s_no}",
        )
        st.markdown("**Result Images (可一次選取或拖曳多張圖片上傳)**")
        if existing_img_urls:
            st.caption(f"目前此站點已儲存 **{len(existing_img_urls)}** 張圖片（點擊縮圖可於新分頁放大檢視）：")
            st.markdown(render_multi_images_gallery_html(target_row_dict.get("Result", ""), max_w=135, max_h=95), unsafe_allow_html=True)
            img_mode_choice = st.radio(
                "圖片更新方式：",
                options=["➕ 附加新圖片（保留現有圖片並新增）", "🔄 覆蓋現有圖片（以新上傳圖片取代）", "🗑️ 清空此站所有圖片"],
                index=0,
                horizontal=True,
                key=f"hist_img_mode_{tw_id}_{safe_s_no}",
            )
            if img_mode_choice.startswith("➕"):
                img_mode = "append"
            elif img_mode_choice.startswith("🗑️"):
                img_mode = "clear"
            else:
                img_mode = "overwrite"

        result_images = st.file_uploader(
            "Upload one or multiple images (按住 Ctrl 或 Shift 即可複選多張圖片上傳)",
            type=["png", "jpg", "jpeg"],
            accept_multiple_files=True,
            disabled=(img_mode == "clear"),
            key=f"hist_img_{tw_id}_{safe_s_no}",
        )
    
    st.markdown("---")
    df_logs_for_h_dlg, _ = fetch_route_data_via_csv("wafer_status")
    t_fold_h, s_fold_h, l_fold_h, w_fold_h = resolve_tool_log_folder_path(edit_tool, safe_s_no, tw_id)
    st.markdown(
        f"**📂 上傳機台 Log 檔 (Machine / Tool Log — 格式不限，可一次選取或拖曳多個檔案)** "
        f"<span style='font-size:12.5px; font-weight:normal;'>"
        f"（<a href='{TOOL_LOG_DRIVE_ROOT_URL}' target='_blank' style='color:#0d6efd; text-decoration:none;'>開啟 Google Drive 最外層資料夾 ↗</a>）</span>",
        unsafe_allow_html=True,
    )
    st.caption(
        f"📁 自動歸檔資料夾路徑：`Lot Action - Tool Log` ➔ `{t_fold_h}` ➔ `{s_fold_h}` ➔ `{l_fold_h}` ➔ `{w_fold_h}`"
    )
    existing_tlogs_h_html = extract_existing_step_tool_logs_html(df_logs_for_h_dlg, tw_id, safe_s_no)
    if existing_tlogs_h_html:
        st.markdown(
            f"<div style='background:#f8f9fa; border:1px solid #e9ecef; border-radius:6px; padding:6px 10px; margin-bottom:6px;'>"
            f"<div style='font-size:12px; font-weight:bold; color:#0b7285;'>📎 此站點已歸檔之機台 Log 檔：</div>"
            f"{existing_tlogs_h_html}</div>",
            unsafe_allow_html=True,
        )
    hist_tool_log_files = st.file_uploader(
        "Upload Machine Tool Log Files (History Edit)",
        type=None,
        accept_multiple_files=True,
        label_visibility="collapsed",
        key=f"hist_tlog_files_{tw_id}_{safe_s_no}",
    )

    st.markdown("---")
    st.markdown("**Status Management (Rework / Undo)**")
    rw_col_hist_dlg = find_rework_col(target_row_dict.keys()) or "Rework次數"
    curr_rw_hist_str = str(target_row_dict.get(rw_col_hist_dlg, "")).strip()
    current_fco = str(target_row_dict.get("Check out Time", "")).strip()
    st_info_c1, st_info_c2 = st.columns([2.2, 1.0], vertical_alignment="center")
    with st_info_c1:
        st.markdown(f"**Current Status / Time:** `{current_fco if current_fco else 'Empty'}`")
    with st_info_c2:
        edit_rework_cnt = st.text_input(
            "🔄 Rework次數 (此站累計重工次數)",
            value=curr_rw_hist_str,
            placeholder="0",
            key=f"hist_rw_cnt_{tw_id}_{safe_s_no}",
        )
    
    fco_action = st.radio(
        "Modify Check out Time:",
        ["Keep Original (保持原本狀態)", "Set New Date & Time (設定新時間)", "Clear Time (清除時間以退站)"],
        horizontal=True,
        label_visibility="collapsed",
        key=f"fco_action_{tw_id}_{ts_no}"
    )
    
    default_date = datetime.datetime.now().date()
    default_time = datetime.datetime.now().time()
    if current_fco:
        try:
            parsed_dt = pd.to_datetime(current_fco)
            default_date = parsed_dt.date()
            default_time = parsed_dt.time()
        except Exception:
            pass
            
    cd1, cd2 = st.columns(2)
    is_disabled = st.session_state[f"fco_action_{tw_id}_{ts_no}"] != "Set New Date & Time (設定新時間)"
    with cd1:
        sel_date = st.date_input("Select Date", value=default_date, disabled=is_disabled)
    with cd2:
        sel_time = st.time_input("Select Time", value=default_time, step=60, disabled=is_disabled)
        
    if fco_action == "Keep Original (保持原本狀態)":
        edit_fco = current_fco
    elif fco_action == "Clear Time (清除時間以退站)":
        edit_fco = ""
    else:
        edit_fco = f"{sel_date.strftime('%Y-%m-%d')} {sel_time.strftime('%H:%M:%S')}"
    
    if st.button("Confirm and Submit", type="primary", use_container_width=True):
        if picked_res_opt in ("Pass", "Defect"):
            manual_res_choice = picked_res_opt
        elif picked_res_opt == "清除判定":
            manual_res_choice = "__CLEAR__"
        else:
            manual_res_choice = None

        st.session_state.history_edit_action = {
            "w_id": tw_id,
            "s_no": ts_no,
            "spc": spc_data,
            "spc_group": spc_group_hist,
            "spc_5pts": spc_5pts_hist,
            "is_wafer_check": is_wc_hist,
            "manual_check_res": manual_res_choice,
            "defect_desc": edit_defect_desc,
            "multi_defects": hist_multi_defect_items,
            "imgs": result_images,
            "tool_logs": hist_tool_log_files,
            "img_mode": img_mode,
            "existing_imgs": existing_img_urls,
            "tool": edit_tool,
            "recipe": edit_recipe,
            "cp": edit_cp,
            "fco": edit_fco,
            "rework_col": rw_col_hist_dlg,
            "rework_cnt": edit_rework_cnt,
            "orig_row": target_row_dict
        }
        st.rerun()

def render_ongoing_table_fragment(wip_data_list):
    if st.session_state.ongoing_dialog_open and "ongoing_action" not in st.session_state:
        st.session_state.ongoing_dialog_open = False
        old_key = f"ongoing_wafer_table_{st.session_state.ongoing_table_ver}"
        st.session_state.ongoing_table_ver += 1
        st.session_state.pop(old_key, None)

    df_wip = pd.DataFrame(wip_data_list)
    display_df = df_wip[["Lot Owner", "ID (Wafer)", "Step", "Stage Owner", "Module", "Step Description", "Process Tool", "Recipe", "Hold Note"]]
    hold_flags = df_wip["_is_hold"].tolist()

    def style_ongoing_rows(row):
        if hold_flags[row.name]:
            return ['background-color: #f8d7da; color: #721c24; font-weight: bold; text-align: center;'] * len(row)
        return ['text-align: center;'] * len(row)

    styled_df = display_df.style.apply(style_ongoing_rows, axis=1)
    curr_table_key = f"ongoing_wafer_table_{st.session_state.ongoing_table_ver}"
    calc_h = min(max(len(display_df) * 36 + 42, 140), 540)

    selection = st.dataframe(
        styled_df,
        use_container_width=True,
        hide_index=True,
        height=calc_h,
        on_select="rerun",
        selection_mode="single-row",
        key=curr_table_key
    )

    curr_sel = selection.get("selection", {}).get("rows", [])
    if curr_sel:
        selected_idx = curr_sel[0]
        selected_item = wip_data_list[selected_idx]
        picked_wid = str(selected_item['ID (Wafer)']).strip()

        st.session_state._pending_sync_history_wid = picked_wid
        if not st.session_state.ongoing_dialog_open:
            _reset_defect_dialog_state("og", selected_item['ID (Wafer)'], selected_item['_raw_step'])
        st.session_state.ongoing_dialog_open = True

        show_ongoing_action_dialog(
            selected_item['ID (Wafer)'],
            selected_item['_raw_step'],
            selected_item['_row_dict'],
            selected_item['_avail_steps']
        )

@optional_fragment
def render_wafer_history_fragment(search_id, display_route_show, wip_row_idx, has_scrap, wip_is_hold, original_display_route, display_route, hn_col_main, df_logs):
    col_cfg = {"Result": st.column_config.ImageColumn("Result (預覽圖片)", help="上傳的檢驗圖片（若有多張顯示首張縮圖，點選列可於下方檢視全部圖片）")}
    for col_name in display_route_show.columns:
        c_lower = str(col_name).lower().strip()
        if c_lower in ["hold note", "hold_note", "action record"]:
            col_cfg[col_name] = st.column_config.TextColumn("Action Record", width="large")
        elif c_lower in ["step description", "recipe", "defect description", "defect_description"]:
            col_cfg[col_name] = st.column_config.TextColumn(width="large")

    spc_res_col_frag = next((c for c in display_route_show.columns if str(c).strip().lower() in ("spc result", "spc_result")), "SPC Result")
    styled_display_route = display_route_show.style.apply(
        make_route_row_styler(wip_row_idx, has_scrap, wip_is_hold, spc_res_col_frag),
        axis=1,
    )

    selected_route_row = st.dataframe(
        styled_display_route, 
        use_container_width=True, 
        hide_index=True, 
        height=500,
        on_select="rerun", 
        selection_mode="single-row", 
        key=f"history_route_table_{str(search_id).strip().upper()}", 
        column_config=col_cfg
    )
    
    detail_box = st.container()
    with detail_box:
        if selected_route_row and selected_route_row.get("selection", {}).get("rows"):
            selected_idx = selected_route_row["selection"]["rows"][0]
            orig_step_col = next((c for c in original_display_route.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
            target_step_no = clean_step(original_display_route.iloc[selected_idx].get(orig_step_col, ""))
            target_row_data = original_display_route.iloc[selected_idx].to_dict()
            if hn_col_main and not str(target_row_data.get(hn_col_main, "")).strip():
                filled_hn = str(display_route.iloc[selected_idx].get(hn_col_main, "")).strip()
                if filled_hn:
                    target_row_data[hn_col_main] = filled_hn
            
            st.markdown("---")
            hc1, hc2 = st.columns([4, 1], vertical_alignment="center")
            hc1.markdown(f"<div style='font-size: 20px; font-weight: bold;'>Step {target_step_no} Action History</div>", unsafe_allow_html=True)
            if hc2.button("Edit Data", use_container_width=True, type="secondary", key=f"hist_edit_btn_{search_id}_{target_step_no}"):
                _reset_defect_dialog_state("hist", search_id, target_step_no)
                show_history_edit_dialog(search_id, target_step_no, target_row_data)
            
            step_logs = pd.DataFrame()
            if not df_logs.empty:
                log_wafer_cols = [c for c in df_logs.columns if "Wafer" in c or "wafer" in c or "晶圓" in c]
                log_step_col = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
                log_act_col_f = next((c for c in df_logs.columns if str(c).strip().lower() == "action"), "Action")
                log_rec_col_f = find_log_record_col(df_logs.columns)
                if log_wafer_cols and log_step_col in df_logs.columns:
                    log_wafer_col = log_wafer_cols[0]
                    w_sub_logs = df_logs[df_logs[log_wafer_col].astype(str).str.strip().str.upper() == search_id.strip().upper()]
                    if not w_sub_logs.empty:
                        clean_log_steps = w_sub_logs[log_step_col].apply(clean_step)
                        exact_step_mask = (clean_log_steps == target_step_no)
                        if log_act_col_f in w_sub_logs.columns and log_rec_col_f in w_sub_logs.columns:
                            tgt_pat = rf"➔\s*Step\s*{re.escape(target_step_no)}(?:|\])"
                            rw_jump_to_here_mask = (
                                (w_sub_logs[log_act_col_f].astype(str).str.strip().str.upper() == "REWORK")
                                & w_sub_logs[log_rec_col_f].astype(str).str.contains(tgt_pat, flags=re.IGNORECASE, regex=True, na=False)
                            )
                            step_logs = w_sub_logs[exact_step_mask | rw_jump_to_here_mask]
                        else:
                            step_logs = w_sub_logs[exact_step_mask]
            
            mother_result_val = str(original_display_route.iloc[selected_idx].get("Result", "")).strip()
            parsed_mother_imgs = parse_result_image_urls(mother_result_val)
            if parsed_mother_imgs:
                result_html = render_multi_images_gallery_html(mother_result_val, max_w=120, max_h=82)
            else:
                result_html = html_lib.escape(mother_result_val)

            mother_spc_val = str(original_display_route.iloc[selected_idx].get("SPC data", "")).strip()
            if not mother_spc_val:
                mother_spc_val = str(original_display_route.iloc[selected_idx].get("Comments", "")).strip()
            if not mother_spc_val:
                mother_spc_val = str(original_display_route.iloc[selected_idx].get("備註", "")).strip()
            mother_rw_col = find_rework_col(original_display_route.columns)
            mother_rw_val = str(original_display_route.iloc[selected_idx].get(mother_rw_col, "")).strip() if mother_rw_col else ""

            if not step_logs.empty:
                rec_col_log = find_log_record_col(step_logs.columns)
                rw_col_log = find_rework_col(step_logs.columns)
                html_parts = ['<div class="rwd-table-scroll" style="font-size: 14px;"><table style="width: 100%; min-width: 720px; border-collapse: collapse; border: 1px solid #ddd;">']
                html_parts.append(
                    '<tr style="background-color: #f8f9fa; color: #333;">'
                    '<th style="padding: 10px; border: 1px solid #ddd; text-align: center; width: 12%;">動作 (Action)</th>'
                    '<th style="padding: 10px; border: 1px solid #ddd; text-align: center; width: 18%;">日期與時間</th>'
                    '<th style="padding: 10px; border: 1px solid #ddd; text-align: center; width: 26%;">Action Record</th>'
                    '<th style="padding: 10px; border: 1px solid #ddd; text-align: center; width: 10%;">Rework次數</th>'
                    '<th style="padding: 10px; border: 1px solid #ddd; text-align: center; width: 16%;">SPC data</th>'
                    '<th style="padding: 10px; border: 1px solid #ddd; text-align: center; width: 18%;">Result (檢驗圖片)</th>'
                    '</tr>'
                )
                
                for _, log_row in step_logs.iterrows():
                    fco_log_col = next((c for c in step_logs.columns if "check out" in str(c).lower()), "Check out Time")
                    act_log_col = next((c for c in step_logs.columns if str(c).strip().lower() == "action"), "Action")
                    action_val = str(log_row.get(act_log_col, "")).strip()
                    act_u_row = action_val.upper()
                    time_val = str(log_row.get(fco_log_col, "")).strip()
                    action_rec_val = str(log_row.get(rec_col_log, log_row.get("Hold Note", ""))).strip()
                    rw_log_val = str(log_row.get(rw_col_log, "")).strip() if rw_col_log else ""
                    if not rw_log_val and act_u_row == "REWORK":
                        m_rw_tag = re.search(r"Rework\s*#(\d+)", action_rec_val, flags=re.IGNORECASE)
                        rw_log_val = m_rw_tag.group(1) if m_rw_tag else mother_rw_val
                    
                    spc_val = str(log_row.get("SPC data", "")).strip() or mother_spc_val
                    if not spc_val:
                        spc_val = str(log_row.get("Comments", "")).strip()
                    if not spc_val:
                        spc_val = str(log_row.get("備註", "")).strip()
                    
                    if act_u_row == "REWORK":
                        bg_color = "#fff4e6"
                        text_color = "#d9480f"
                    elif act_u_row == "HOLD":
                        bg_color = "#fff3cd"
                        text_color = "#d9534f"
                    elif act_u_row == "TOOL LOG":
                        bg_color = "#f0f9ff"
                        text_color = "#0b7285"
                    else:
                        bg_color = "#ffffff"
                        text_color = "#000000"
                    rw_disp_html = (
                        f'<span style="color:#d9480f; font-weight:bold;">{html_lib.escape(rw_log_val)}</span>'
                        if parse_rework_int(rw_log_val) > 0
                        else html_lib.escape(rw_log_val)
                    )
                    action_rec_html = format_action_record_html(action_rec_val)
                    act_col_color = text_color if act_u_row in ("REWORK", "TOOL LOG") else "#000"
                    html_parts.append(
                        f'<tr style="background-color: {bg_color};">'
                        f'<td style="padding: 10px; border: 1px solid #ddd; text-align: center; font-weight: bold; color: {act_col_color};">{html_lib.escape(action_val)}</td>'
                        f'<td style="padding: 10px; border: 1px solid #ddd; text-align: center; white-space: nowrap;">{html_lib.escape(time_val)}</td>'
                        f'<td style="padding: 10px; border: 1px solid #ddd; text-align: center; color: {text_color}; font-weight: bold;">{action_rec_html}</td>'
                        f'<td style="padding: 10px; border: 1px solid #ddd; text-align: center;">{rw_disp_html}</td>'
                        f'<td style="padding: 10px; border: 1px solid #ddd; text-align: center;">{html_lib.escape(spc_val)}</td>'
                        f'<td style="padding: 10px; border: 1px solid #ddd; text-align: center;">{result_html}</td>'
                        f'</tr>'
                    )
                html_parts.append('</table></div>')
                st.markdown("".join(html_parts), unsafe_allow_html=True)
            else:
                st.info("No Record")
                if parsed_mother_imgs:
                    st.markdown("---")
                    st.markdown(f"**Uploaded Result Images ({len(parsed_mother_imgs)} 張):**")
                    st.markdown(render_multi_images_gallery_html(mother_result_val, max_w=260, max_h=200), unsafe_allow_html=True)
                elif mother_result_val:
                    st.markdown(f"**Saved Result Record:** {mother_result_val}")
        else:
            st.caption("👆 點擊上方表格左側核取方塊，即可於此處檢視該站點 Action History 與執行 Edit Data。")

@optional_fragment
def render_bank_wafers_top_fragment(banked_wafers):
    bank_filter_options = ["All Shuttles (全部)"]
    bank_opt_to_shuttle = {}
    if banked_wafers:
        df_b_opt = pd.DataFrame(banked_wafers).sort_values("_Lot_Sort")
        for sh_k, sh_grp in df_b_opt.groupby("_Shuttle_Key", sort=False):
            lots_in_sh = []
            for lt in sh_grp["_Lot_Tag"]:
                if lt and lt not in lots_in_sh:
                    lots_in_sh.append(lt)
            opt_lbl = f"{sh_k} ({'/'.join(lots_in_sh)})" if lots_in_sh else sh_k
            bank_filter_options.append(opt_lbl)
            bank_opt_to_shuttle[opt_lbl] = sh_k

    bk_h1, bk_h2 = st.columns([6.4, 1.6], vertical_alignment="bottom")
    with bk_h1:
        st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.3rem;'>Bank Wafers & Wait Kick-off Wafers</div>", unsafe_allow_html=True)
    with bk_h2:
        st.markdown('<div class="ksr-compact-filter">', unsafe_allow_html=True)
        selected_bank_opt = st.selectbox(
            "bank_shuttle_filter",
            options=bank_filter_options,
            index=0,
            label_visibility="collapsed"
        )
        st.markdown('</div>', unsafe_allow_html=True)

    filtered_banked_wafers = banked_wafers
    if selected_bank_opt in bank_opt_to_shuttle:
        tgt_bank_sh = bank_opt_to_shuttle[selected_bank_opt]
        filtered_banked_wafers = [bw for bw in banked_wafers if bw["_Shuttle_Key"] == tgt_bank_sh]
            
    if filtered_banked_wafers:
        df_bank = pd.DataFrame(filtered_banked_wafers)
        edited_bank_df = st.data_editor(
            df_bank.drop(columns=["_Raw_Step", "_Shuttle_Key", "_Lot_Tag", "_Lot_Sort"]), 
            hide_index=True, 
            use_container_width=True, 
            disabled=["Shuttle Name", "Owner", "團隊", "ID (Wafer)", "Bank 停留站點", "備註"],
            key=f"bank_editor_{selected_bank_opt}"
        )
        
        selected_flags = edited_bank_df["Select"].tolist()
        selected_wids = [filtered_banked_wafers[i]["ID (Wafer)"] for i, flag in enumerate(selected_flags) if flag]
        selected_steps = [filtered_banked_wafers[i]["_Raw_Step"] for i, flag in enumerate(selected_flags) if flag]
        
        if selected_wids:
            st.markdown("---")
            if st.button("Bank Out/Kick-off", type="primary"):
                urls_to_send = []
                tw_tz = datetime.timezone(datetime.timedelta(hours=8))
                now_str = datetime.datetime.now(tw_tz).strftime("%Y-%m-%d %H:%M:%S")
                ko_comment = "[KICK OFF] 從 Bank Wafers 批次出庫下線"
                enc_time = requests.utils.quote(now_str)
                enc_comment = requests.utils.quote(ko_comment)

                for w, s in zip(selected_wids, selected_steps):
                    _apply_optimistic_route_and_log_patch(
                        w_id=w,
                        s_no=s,
                        action_name="Kick off",
                        comment_str=ko_comment,
                        now_str=now_str,
                    )
                    enc_s = requests.utils.quote(gas_safe_step(s))
                    urls_to_send.append(
                        f"{MY_ORGANIZATION_GAS_URL}?wafer_id={requests.utils.quote(str(w))}&step_no={enc_s}&action=Kick%20off&comment={enc_comment}&time={enc_time}"
                    )

                def _bg_kickoff_job(u_list=list(urls_to_send)):
                    def _send_one(u):
                        res = requests.get(u, timeout=20, allow_redirects=True)
                        if res.status_code not in [200, 302] or "Error" in res.text:
                            return f"Kick off error: {res.text[:120]}"
                        return ""
                    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
                        errs = [e for e in ex.map(_send_one, u_list) if e]
                    return " | ".join(errs)

                enqueue_background_cloud_job(
                    f"Kick off ({len(selected_wids)} 片)",
                    _bg_kickoff_job,
                    affected_sheets=("route_template", "wafer_status"),
                )
                st.session_state._instant_toast_msg = f"已即時完成 {len(selected_wids)} 片晶圓 Kick-off（背景同步試算表中）"
                st.rerun()
    else:
        if banked_wafers:
            st.info("目前所選的篩選條件下無處於 Bank 狀態的晶圓。")
        else:
            st.success("🎉 目前產線上沒有任何晶圓處於 Bank (入庫) 狀態。")

@st.dialog("Set Estimated Ship Date", width="medium")
def show_est_ship_edit_dialog(inpr_wafer_records, est_col_name):
    if not est_col_name:
        st.error("Estimated Ship Date column was not found in the Route Template sheet.")
        return

    wafer_labels = [f"{r['shuttle']} | {r['id']} (Final Step: {r['last_step']})" for r in inpr_wafer_records]
    sel_idx = st.selectbox("Select Wafer", options=range(len(wafer_labels)), format_func=lambda i: wafer_labels[i])
    sel_rec = inpr_wafer_records[sel_idx]

    curr_est = str(sel_rec.get("est_ship_date", "")).strip()
    st.markdown(
        f"**Kick-off Date:** `{sel_rec['kickoff_date'] if sel_rec['kickoff_date'] else 'N/A'}` | "
        f"**Current Est. Ship Date:** `{curr_est if curr_est else 'Empty'}`"
    )

    mode = st.radio(
        "Action",
        ["Select Date", "Clear Date"],
        horizontal=True,
        key=f"est_mode_{sel_rec['id']}"
    )

    default_dt = datetime.datetime.now().date()
    if curr_est:
        try:
            default_dt = pd.to_datetime(curr_est).date()
        except Exception:
            pass

    picked_dt = st.date_input(
        "Estimated Ship Date",
        value=default_dt,
        disabled=(mode == "Clear Date"),
        key=f"est_dt_{sel_rec['id']}"
    )
    new_est_str = picked_dt.strftime("%Y-%m-%d") if mode == "Select Date" else ""

    if st.button("Save", type="primary", use_container_width=True):
        st.session_state.est_ship_update_action = {
            "w_id": sel_rec["id"],
            "last_step": sel_rec["last_step"],
            "col_name": est_col_name,
            "new_val": new_est_str
        }
        st.rerun()

# =========================================================================
# 2.5 內建每週進度報告 (.pptx) 自動生成器 (100% 原生可編輯物件，對齊最新 TSRI 簡報格式)
# =========================================================================
TSRI_LOGO_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAfIAAABeCAYAAADYOJbxAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAAIdUA"
    "ACHVAQSctJ0AADWgSURBVHhe7Z0JmBxltf47vWdClplJZguZCYsxAhJAFr1sinK5yh8VMQJXBFGSmXDFXVBUoihIUFQ2JZANA2QW"
    "dmEyIbMvcQtCEsANvYiIVxQFZd/mf96aOs3pM191V3fXdPck3+953meq6luquqa73vr2kMVisVgsFovFYrFYLBaLxWKxWCwWi8Vi"
    "sVgsFovFYrFYLBaLxWKxWCwWi8VisVgsFovFYrFYLBaLxWKxWCzjiIXDH0pEo4+Vo+Kx2IB7mQ6DtU2PlasGKmbXu5dpsVgsFkvx"
    "SMRiH50aj4+Wo5LR6K/dy3QYqp8/Wq4aqGyY516mxWKxWCzFwxp5MLJGbrFYLJaSUM5GHo9GH4mFwx+eGo1+OhKJvGPlG/ccHTSY"
    "aDnIGrnFYrFYSkI5G7kf7VM9a/TU6urRq/cwG2yxZI3cYrFYLCWhHIw8GYu9jNI3/e2hv5+ky9p37OrMRKPR/6Drvoj0c9ITMq+6"
    "6dNGL2+YO9rbYDbciZI1covFYrGUhFIaeSwcPosuoYo0xbmY/ImSauORyPUy/zfNmmE03YmQNXKLxWKxlIRiGnkyGn2WStzn0Wmn"
    "jZ3dm0QotGciEnkn6bijjnrb2fhLJfFDpoZCDW4UTyjt3slIZC2f942VM0bXNZkNOChZI7dYLBZLSSiGkSei0T+hOtw9ZRpHHHHw"
    "nlSSPiEZi/U6cWOxx8mEt8VjsRE6dhXtr/jcZz6F6verSD90jkejv6bj/0R8iruqqqrqUMqqYizHdJLx+HJK9wLiNs2YPnrn3Caj"
    "ERcqa+QWi8ViKQkTbeR0ioVjZ0qHStitZLDPVs6Y8fybFix4Px2aORYynsH+XuRjAlXqVUcdfvjtlNdrMPdEOHz2WFAa4Wg43MLX"
    "9L6a2UYzLkTWyC0Wi8VSEibKyN1Oa2lQyfskKk3/AaVqMvJjcKyvr2dVd3f3XCeCBxmM3GGor+9r7maUSv/NpCfJ2Ltof4+xwyki"
    "sWi0C9dXmUyO3tpoNuV8ZI3cYrFYLCUhaCMnA/8jZRsby32MaDR6FBnry8lIZLV7KEV/b/fnAjRyST29NDxILw+PYnvs0BjJUOjI"
    "ZDz+Mq73gqbdjcacq4pt5Pf/KFTzq1WhBqmtK9PvuwlTuvsuC829p7q6oZjqrKra3XRcq3PGnL3unt2wIAghL/c2WCwWy85DkEZO"
    "Zn2Fm22KikTi31RCvo02UQ0+jgk0cmYWfcZ/VM2cscXdZ6J0/HFc9zvra4zmnIuKbeTb10ae3bEuMiq1bW34BTfYk21rwn/U6Xas"
    "Df/fXTNnVm6sru/cNHvuaL7qrKo5sY/ek0xhWp2VDZ83HdfaWFV7g+l4PtpY2fCMexssFotl5yEoI09EIv/pZulApe+r4rHYX9av"
    "W9XjHjJSBCN3+NJ5n3uIXjReQe2Ae8ghHo2uw/UvqpppNGi/Kgcjh7atjbxw3/dCs9xo4/Aycjc41BmqmrGpsuFZkxF6qXN2w41u"
    "cgdTHK3l9CK1qaq+zRQmdXd13eW3Tp9e3TV77qum8FzUWd3wsnuJuYDmmTfkKb/UkVCThe/5/jhQIH8lIa9KZy87U0nv8ZDkGyTk"
    "q1+Ki80fSLiOzzh7/tCf60iShv8HufzvLJbSU6iRo8qcsqkZy81hKkq6pIux09/X3e0c9aBYRj7Y2ztIf6bQC8e9ZN4/Gjs6Bl3r"
    "hfgshZh5uRg5tG1N5LXt60JvcaOmkc3ImY2z575mMkOtrsq6tPnwgSmeVFdV/TWI1x6qnGkKl4KRI27XrDmL/F6Tl7qqG15BXjnC"
    "ppiPTKz1EKf5uzimpTHFgTiv7eKYlgQvK5xGi/kgSR4/iGRCxpE6l8QG7KV/kCSf8tA/SYiP760pHNJzU+hzQfeQJHeSOMximTwU"
    "auSURWpM+KJFb5xPx1694fo1Lw72d/8TIqN+ibdNovDnyKifMoW9rt5R8/GUnjcc03qZt89uXvLablOn/mv58uVh99LREW8xPk/j"
    "bhVGo86mcjJy1gNrQx92o6fwa+RdlbXfMJmhVnsoFHGTpDDFY8GM3WgO91TV/8EUj8VGDjZNq93PFMevysTITfH8SmOK41cSNnI0"
    "gcHksf1R0vtI4BMkTvc9sf1bkobDtPIxclMcv9L9Rfj4COnf7vbxpBeF8P3gePI45r6wWMqXQowck7a42YQimLwlFsObMqrpUpRL"
    "iby/v3eru+kQjUYPS8ZiT9Fmatgbhq7hcx1dNcto1plUjkYObb9uCh68KfwaORl0vKuq4dlM6qxuwIN5HCYTZfXsXzN4/5rQMawH"
    "rg0dY4rH2lhd33F39dxjWHTeFaZ4flSgkZ/u7KXzWRLCMKUwTAjbb3P/en1ncfwl0nt96hKSV358/E0kVDNnEz6DKS828vtIMDps"
    "ryN9lTTg7kNnkMB8Eh+D9JTKmLQJx2GYmu+TEHa4s/d6Hsc6e+lwWIur37j7qNrH/iPu/s3uPsRpvIwc8PbRYjuTzidZLOVLPkZO"
    "BvgqJW0ay8EpzZ6YjEYfdnfTKFcjd2lIxuPP099UrUIsErkSn7Glvt5o2F4qVyN3tHZKarSAXyOfCB64LlQ17tykbWun/NiNMo6u"
    "qroNJlPORxvzayOXRn6/0v+SEIbvPvaxvcr96/WdxXGU8n7qbmeTrNKW0Ht0qpoczVgIf5B0L4kN7vfuPr9kwJw5jXzh9qpa/x0J"
    "v/WnxTGpYZLp5egqEsKvdvbSycfIGd5/h7MXCuE3jf3POXtjcBwvI0cNEv7+hIR2cmzfTjJxIQnh1sgt5U0+Ro7St5scLCRj/xf9"
    "Nc6XXuZGDubSPUBv71Q1ezISeQif87YcVlQrayMnbV87xWnLLqWR0zX8dNy5XblRxuFl5J0z6z9tOp5JefZal0aOv9nUL7ZNnEBC"
    "la5fI8fQSaSBJF8i6bh4KX2OhBcF7ON7jX28wOi4coQJGzlM9ovuNkrdcRJeGPDbRs2AFmZTTJI03Gks9ZsS5GLkeNmAcH7OE2KT"
    "Nhk5RseYRshwWjTV4O8RJHxGfA7UkOBlRQv3D+H84mCxlCe5GnkiEkn1UD7irW89nEwcX3j82I1MAiMHC6ZPm5b2kEczwfREYrTH"
    "5ypqZWLkLxmOpbR9XfgJMu0/jQsrkpGPO6/Q9nVTNrrR0vAycoRtrKz/uinMU5X1jzuZ5oY0cswaiOp0Flcxo9MUzIRrPnAs43fW"
    "BZ1EbyVxfFQZSxN6Nwkdt0wcQFrq6m8kpL+UhN8C1xTwPl60sf8VEqeRUyZ7lchRakXp+hdC71L7PyBJYLKc/s9CTC5GfiVJt6vL"
    "0TEYEYNjaCKT12R65nB6flGRtQUcZpLFUv7kYuSuaTORimQSb/4ZmSRGHvrgB0+6ORaL9bq74A34zIfVVRuNW0sa+fLlxpJIoBiN"
    "fE1oHpnyr8cdzyYPIzeaoVBXdcMtbtSsbFsbftJ4biE3ahqZjBx0Vdfeago3aWNVTaebLBekkaOKGt95Npf/cv9CfyJxNTMf0+B7"
    "8WbS10mylMy9sFEC5NImVgbk8Gz3GVX7fuQFG/lfSJhACdtoKlhDwksK9ne4fz/k/oVhoiSrf9/oKY9wrRmGYybJyZtQGscx3NdB"
    "EmoAOB4MGc17ptqGX5E0HAZQS4HtQlddtFjKg1yMnKKnDDcWiTx80YUXojSRkcli5H193VfHo9H1iXB4mXsIY8y/is995XyzeUux"
    "kQ+1t9w73Nby2nB786sjrUvTxqwHiZeRI2zbmimbxoVlUsBGTseXSXUfOOdcDIkznlvoFxdPfUin3VjZ8AvTud1TOXRVNvzcFEeL"
    "EuXzgqWNHE0UGJ+NY9LIoU0kwPsmniVxODqD7UPCdMV8bCWJ29shGFg2kI9fVZM0bOTfIX3e3cbYdsBGjjUT8JeNHDxBkr/vBSSE"
    "sdAezenzMXKQ1nmW4HgwcgbnkTL9nzkdaCdhG/cdpflsGjcjpcVSVvg18kQ02uYmQe/uM+ORyDVkjlmHZUwmI8dftyMf1kgHU2j/"
    "qcqpU43mLQUj33z90sYtHctGpdx8AieTkYMdq0Onjwv3UsBGPi5uVV3qu5MJZ5IYndZDbpIUm6rqHzbFY22sqsMY4XzQRo5tFoyc"
    "q7Ehbi/mfRN7k04jIS7WI4C5Ii5Kt5yOBUP3A+KiNC+r/bU4z9kkjVfVOoTfL/6iIx3+spGjE52pRM7pIMBGztxNwr6fqnVMjoPm"
    "ECmOj9pBeRzXkwlOB2DM2P6m+zebNpAslvLFj5GTmaV6+x6ycGF1RSLxQl9f195kjpfibyYN9m0eMR1n9fd3X9zbu+lwUxgLRm46"
    "zhro7b3CdFxqoL97h+k4q7+/Zz3+nn/+uYdi0RX346Kec3/cg0/tkXlOdhh5X9vH9zYZ+db2pTO3tDWjSBhYVV42Iwe/XB1a5Kck"
    "PNFG7h72RVd13Rad3iQ3ehqbqmsfNcXtrGwwVbX6RRo5SuIodaKmBW3iaINGdT3C0ZZM7yJO+zP2Tde4GwmzinE1NYQXxxUkVLnz"
    "MR4CBukSqQnEw/h8fG+9xPmZjByfC5+FtZ6EHu+Ij8/1S9LPXKGjK16KH3L3ES5BKZ2bCoA2clTxY5+HrGEbMhn5wSQOzyY0bWSC"
    "46HGgfsMNJIAXiqwj8l45rjbkMUyOfBj5PFoNNXhZmZFxcj3L/3WSUP9/e/u7928Bn8zaaCn+z7TcdZgT891g33dp5nCWDBy03HW"
    "YF/PDabjUoO9Pb81HWeRkf+Yt+tmzfpZ5bRpp7gfOZSMRv+3gu5Dv8HAWVy1PtzW/PeUkbc2YxIMh/b2xZHBDWctGOpoeXKkdcmD"
    "I60t+7lBeeHHyMHWpaHYttWR58fFlZpAI7+7qg7G4BtMMCPTe8mNPo6NVfUvpcWtqkXv7kJgI0etDz/gWTBP3kY7LqphZbgJGf4x"
    "El7u0MlNHkePchgTtmGW2UA8XAsMykuct8nI305Cj3dU+0MoafMLCqqpMWwNn49nc0NJGWHbnL108HlgiAgH2sixDfFskLxvMnLk"
    "hZ7zrENIHB+d9XAML1TYZyPXVfMMp0NJnrf5xfocEvYxHt0auWXy4cfI3aigMR6LYdiMw85Ytc4kYzFUeTL74j5c0DTPaOKQ7Ow2"
    "cuPShX3tZ3Mb4zhGbmmpGWlfuhVmP9zeMjy8YUnOq3L5NXJm+5opQ+PisybQyLGIinvYN11VDYMyD5PcqONYGQrFOqvqzuisqnmr"
    "e6hQ2MhR0v44CWOPYYY8wxlmN0NJHNsQJl7hbRNoE0d783QSjIPjogPWXe42+p5gbgMOu5aUCcSBEaOq30ucl8nI8eLAVecQ2vp5"
    "G+D7gW2YHODPK9upJWzkeBngHvUAxottOZ4f+5DJyCVYP4A7qXF+4NMk7LORo1c99nUtDKfD1MUYTiZHB3C+J5K0kbeScv4OWyxF"
    "JZuRJ8JhvK06uJO+pAxqZzbyRCRyEX12TFPpAGPH/TCZOCSN3C/DrUtOQsc4x9BbW362deVSPYmFJ7kaObh/TeSGcWmgPI28s7Ie"
    "E4aMgwz+Qaj/iMo/b1sXeneuuveLiaWcx8bq+qdM5940q+6MjVUNK710T1V9UJN4sJF/gaQXRUFbK2+jhAgTx7Y0AglmQmTjYaFq"
    "/SIS4GPfdvbGJiLhY4+RUjMpKjiOH5mMHFXvXyYhHKVsmBl6r6OHPkrOMv3JYhsv9SaTYyOXAteTsI0x4QyHexk58ucJbyDUPMgX"
    "X76f6HEP/oeEfdwvCafXyHH/6CinjVxuWyzlySlVVSu1eUtRFHy5wUwy8rQH985s5AQ6uqGa0WFqKHQI7se1Hj3Y8zFysOlHp9Vw"
    "VfxIR/OrIzefnZoxLxP5GDnYsT50yLh0BiPfOKvmvUYDlaqqQwcrI7gWX+3zHtq+eorz//IaftZVVX+O6bjUxqo6lKYKhY08H2l0"
    "z21UCzeT8D2Tpc03khg2WIh/i5IDSaial53lOkgAHcD4GKrGYXZo49cgHO3kGOPNL5MwTJRyOd/3u3/luHeIh9xJ2Mgxv4QUN0Vg"
    "/D3D+WgjRy0Cmipk8wWEvgQSOSWulB5/z8cZNBfgJYqPY1pZgCmb+RhqOfD3AZLFUl6gHXKornHNQF3Tq5fV7240cCgZiaRWtoqH"
    "w0P0S0yrAt7JjRxTz66hp9oidzdMxv7i2+ZUBWrkYEtry7fZzKEH2hejCjIj968NPzrOAH0YObhvbWj+/auFyRqMvKuqYchkjlpu"
    "9HHsWBPelnZtOQovAVtXhio8p2id1XCC8bgSpUdHrUJgI8f3BybmR4jvdW9QwyVXpoNxcnxo3PeQwO8O1fEStF1L84cwrAodxCSo"
    "oj+VJCdWuYzkBYancTz09IfZ8RS6MHtUwyMM22j/HiBp8PLhrH4o4CF2qMKX8Lm0keOlRZbs8ZLhVcWtawDwAqBnd+MwBvcU+3gZ"
    "1Su5ySGCkJw8x2IpPYO1874jDSiTkVN0roZD6RQdZtLY2Y2cqEpGo6kVnuhlph/3Rd4/ViFGDqSRj7Q1+yoB7FgX+sqOtZGXUwbo"
    "08jB6PJQeNua8ONOOmXkm6bXHmYyRZO6qhseWa7G7f6ZDDh1TQVo+9opV2eaEMbvuumUx4t95mk7/YB2UxihLEVmA/Ehv6DjYz6d"
    "H1HClzOdZQP/JwwfywauJVO7sFeHsmygVK5fUvle1Tp76aDHvtdyqbliusd6sReLpbzpmzNvGZXAX0s3oMZnGhOJc7SBs9ykeDU+"
    "nowcb8RpTJCRk3dGj2LR/pwSGjn6EGA4DTMX9+XGvfcQ93BMhRr5cEfLdmnm7uGsYBa57Wum/NIxvxyMnLlvzZROaeQwzo3VDTmt"
    "+43FSHqmVaYeijvWTrldm3K+ymTkGHdO4c+ZwrXyXDDFYrFYSk9fdf3CoZrGJ9KMp2be84M1Dc7CJ16d3ci4qRAzBpVETdVnIVM6"
    "34pGnV7FMPLDDj7wtHg0+pgxnqtkPJ72IDbF0cJ4cNJNFL3CYOSzdHz3eBqJSOQ78UjkJHfXOe8hs2ammThUsJG3t9wkjfyntzRz"
    "lb4vtq8O7bl15etLsubCLy+Nnb6puuGKrqqG9QWpsuFHm6rrv0ZGvj4oDZw4a7XpXO6lO9xdVX/sPZX1V5niSXVW12HKUYvFYpkc"
    "oB18sK6pLc1sqEQ+XNt4jRvFwcvIE+Ew5np2mDFt2igmVNEypfOrb397xe+Rx6FvOcjpDe5HhZz7km9e+JxMf8ftNzsrnEnJcKl5"
    "9fWpGbbI2O+dM238TG+FGvlI+9Kb04z85iV2xSWLxWLZVekk70VHNmk0ZOrPUJFz3BzEXkZOQakZpahUi/Gu4zCl8y0qkUcikROM"
    "YR5yT+tgCs8i9H6V+CqRg2QslkpL9+triKtXRSu4RO4OQ2ONdLSgN7LFYrFYdjUGahq/qtvCB2rnYTEEIxmM3IFM/BOxcPgj7m4a"
    "HznttJvI5E6RisdiTocwKR0HouTVOp4TNxrFUovoEQsisVjszacuPskJc4856HR0CONda5KYtCYSeR+d41kdJx6NyrHFvo1cToIT"
    "pRcQxL21vjEwI29fvjguTRxygywWi8WyKzFcu/uwNJfB2sYXh2rnZeyZmc3IycQw77NxljJTZ7dkPL7WKy+NjpcIh3/uBqVh6uym"
    "07qHJTN0HPqsWPSC8W3kiUgEQ2l4nKlz7ssb02d5K8TIqTR+vTTxobbmR9wgi8VisewqDNbMe1EaC+QGZcRk5GTGqTZhKiFjdScj"
    "QRs5lZjljE8p8jTy8S8KeRo5lfAXJ6JRzBjlgLiL90pfRKVAI0+rVh9uXWbbxy0Wi2VXYqim6W9pplLb9OyW0O5+Vk0yGjkdu8QN"
    "RjhWMjIStJFDZJo/dINTBGbkkQhPfQl8GzmxIBaLpYbRIe6iutmBGPlI+9J/SBMf6Wi+zw2yWCwWy67AUF3T49JQBmsbsy3nl4aH"
    "kS9xgx3TcjfHUaiRoypdx4Uoj5cpDAtUONNF5mPk8VhsKEucXIwcNROpiWE4vrzv+Rg5lcSvliYObb1zaYUbbLFYLJadHTLtx9LM"
    "pK5J98z2wyIyqeUsGBSVXLlqN5bJ4Ao1cqIiGYu9ouNLUX7XDfT1jMvDEBed7Pop/jZ13NE7jjxCl3RzMnJZ7U/X/BriD9Y1LmcN"
    "j61m5ZstbcsukAaO6vW+G5eaFrSwWCwWy87IcG3jF6SJQ5unT8c8yYVQD4OSRi5LopoAjDx03cofXlARjz+j00hNSyRG42Kxh/b2"
    "9rgpnpcOOmDRZXStD/T09OzLuuSSS5ze51IyXKsiFkvVdCTi8V8gvrubM8PtS86SJu4a+XvdYIvFYrHs7NxeXT1dm/hAzbz3ucGF"
    "kGbk++yzT7xm9uwn+vu7LzCpr693kz623377/VKaI6TjSA3092zs79/87TcvXLiGSrrP67RSHR2tZMhj6UzhWg21tU+/fp7ex3gb"
    "2rBh/cU6vgzXmppIYF1lh0KMfKSj5bxxJt7akpo5bgJBn4mNJLmylsUfPE83y2s50VKBKY6PH9v0BNe829hmycBc684wUVcAc1vI"
    "Y+PmutgFwT3Aoi5TnL3Sgrnx5f8H8tX/ypKFgbqmO6WJ99c2/sYNypnR0dCU0fbFERYMqohV66a51vf3qm6Px2LDbpxxVetIY0pH"
    "x7AMI641rylaGVm1LuJjhSZWVkbaWvrSDLyt5bXumz5uWixiIugi4ZpZxVjRCSuHZVp8A6tMnUnyemDhgfYu0hBJrhimwXz4PPdA"
    "PuDhlAl53yDjMEmXA0j7k/J9CGNRE9T+4DyetWEuWHNbXlemphkZD8Iynn7BZ/GrTJxBktcA8NuXx/JdkGWygxk35X2AfC1pPMGc"
    "QNLX9QlSKcm6tsakQJo41Ddn973doJz5SXvzR6W5wKDikQhWfHLIZHATZOQOZJzn6nwobyyp6KDD3MNY4upQHUYl6B2FGnkyGsUy"
    "kA46nZvWs7PbA+1n7zbS0fyEvM8jbc0vDKxfUqyHFkwb16g1kT9IlP75PFfigAJv+hx+Cw4YWEXiOFia0gQW8+E4ucxPj06FWHKU"
    "19s+jOQF58/KZORYJZDjbSNhzXG/6CVNoX1IXlxAknH/TDLBa4lL+Xr5dNFpM8m0PjkTpJFjXfKT8xCX+DG/RhAKqpYD3xN5H6Df"
    "kUpNuRk5Xm5xDVjoqREHJiUjlbvvl2bkdU0FrepkNPJ4/KtuMDp2Yc1jIxNp5CARiYyrpqfDzlu/4XiKZDh8vg4//b9P1etS52Lk"
    "TXQt97rbORn5UFvzh+T9hYbbW1I1C0UAy3c+T8I1Sj1KmiguIunzQfL/jMVscAwdNHfHAQ9kepR0JXgo89rRT+KAT2DaMl+WV7Wu"
    "judl5OjwiM+j47+b5BesKS7TZlq1D1XVME4ZX1f7w7D1//+DpFyQabNJGvl/K2FoqYyLYzAFeexskk5nApM0yXR+hXsGTGH5CEYX"
    "BFjwyJR/qSknI/8VSV8LnjWTj/6axoulkQ/WzrvRDcoLk5GTeaMa1oFKohM2IQzF3dFzT9fnvYw8HosNeuXldZyhEv0TWeL4NnIy"
    "8WNJeHA46HRu2jQjx/KiW9pa/iXvLarSh9ubP+xGKRZcTSuVbXTDp0ioIs4XvC3rc7JQVQ54H6aIlzN5Xy4UYqP+tzgGgcUkzgcm"
    "2kyaQ/IDXmQ4LcvroaDjeRk5XoB13FQtUg54pZfHg1YmQzLF95I0clN4PjJRzkY+SDLFLZayNcnkQrkYOWpE9XVI5VLDVHqGaufd"
    "lG7kjee4QXnhYeR4g3dIxGK/oD/G6qNCjZzDpyWTd8XSF/1PkhFvkHlAdCxVitRh7mHJAh0nGYnIL7hvI4+Hw+fS9aWMTadz06aM"
    "fKR96VfkPYWG25c+NHz7x3IaohYAXyDh2rQOIZmYRZI/mFNJ+aKrUVlYgOdBd5u/Z3eQsI8XDDQTyfheQk0DbyNPlKZfcPeNMwQq"
    "MMKD00uZ0HG8jFzHgzJV2UtkZzpMi4yXFZTkjyatJuHzmfIPSn6N/P+R0GFSSoZbI7dGPlF8gKSvhYUX3tSKnWVP38yGA6SRD9Q1"
    "rXCD8kIb+WEHLEgzNSqJflO2mUuCMnK/wlSpblI/Ro4FXzp1vEgk8nY32LeR04tNr7sZisVi++p0btp5W1qbD9/S3vK8vJ9UAn96"
    "pLXluLHURQWdw3BdWqnJfhQoKZviZ+sNnQn0bsXMgJzX70n4scn8pdA5DpjCtGCmpuOQ31EAaC7RadtIGh3HZOR4odbx8GLhF522"
    "2PJr5HjRQMfCY4VkuJeR4yX8RyTZQQ/7G8Q+al1wDM1gfAwygfuNqaRZfyfJNJAMZzmTTBE6br6yRl5cZpDQuVVfEwtNU5ODtNXN"
    "CuixDrSRX/KF92pTq6WS7Bp3O41iGjmZ+NVuMgcd7h7WOL3uPeL6NnIZNjUa/bRON6MiOTq4ofkZeR+HO5pfHWltRntfKUBPcVyz"
    "1o9JmfAyx0LHuMPMUdpGKVq36bJ0dT/iegk9/U15QKmV6nxiykNX0+lwk5G/SNLxckGnNQk1JtnQaYJA5gcjRy2BPCblZeSodQF3"
    "k/gYwIOZ97lD6ZdIfIzjZQMdw2QavwUcvDjIdKgtkuC7IMOhbJSrkR9FMsUvhlCrFCS3kUzngfC8yTaCovQM1s27VJbKO1+vLsoZ"
    "beTd689yzImME9UYDjN32+3Zgf7un/T39f5Gio79TR97x9FHPaWNTsdhfeB9J6TFM6lq5szRq6+8fFweOp4OZ33l/POe03EPfctB"
    "T9x5+80P6+Om9FBDfd3j7q1A6byH4y/co2H0pu9/OHXvWCNtLSva2xeXqs0GRsc9saX6SX4wtalDXtXxfsA1oTMPwEsB+nWglkeW"
    "xmQHrExGDQGU8H5AwvwJMizX3wJKaTI9pGshdLg28tNIOg6apHJBp9eSC+ng5d0UJ1ehCt8PMk2+Ro4XHZSa5QsP9tFJkfeRFse4"
    "XwTLDzI+5HdYZ7GM/A1K6Lip42AImoyDGiodR4azdJxdwciB/u1L4Xvmt79M6eivm/dTNvLB2qa8q1K0kQ+3tYxWJBKjiWgUQ3Mc"
    "qET+sLuZhqlErunv604tNmKCe63HYrFFUyOR97Pi8fhCN0pooK9HPhzGMdTXl3VcIV1rpt6/ob6+7rQSPxMLh5fqlc+OPHjv0d4b"
    "lqSZ95a25peH21vkoiylAIYpH4wsmJVf8CaLKnCdB4SHeFDIBxnauDGUCqVyDAvzY+SMbF9H88CdJOP31QNTk8IzJIkOl0aOqlq0"
    "z+k4GF6XC/i+s3D9Mq9vkiTlZOS4XhnuZeSFKBvoe6LTcBV6Nopl5JrLSDoOTFmCAoSOY0LH2VWMHKCvC36vpnNyp9jypr9u9242"
    "84G6xh3u4ZzQRg4t3LPOKXG6URwzI53i7qYI0sjdXSOlNHJ3/Hhi68qlsS3tyy7X92rgpqWjRx6yD+5VzoumBAw6Q8kxzKxchmVJ"
    "0F6p84KCGPuOFw7OD7UHaEvndi8ec45jXmLQS53zQce8aWLfuIa+B5wGtRHIQ8PhLFPVOn4fGKqJF4qv4ECeaBPgKmmJNnK/YEy6"
    "TBeEkQMZ7mXkuC8Iw18ZF9Jx9ItRNtCEJeOnplP2QamM3PTCrbFG7h/dtFXMIb6FMzi7YcFATdM/HDOvaXxkc2UlV2H6wmTkyz/5"
    "njQjJ6YmYjFUeaWxCxj51KMOXfDSSEfLg/oeXf31xaML5temquUpbimNHDOTwUTkFxlC720M62Kh3ZDVKYR2ZRYeApDpIQKlRjRk"
    "4RESes1r0CtdPsxN8lMibyGZwlhoi/ULZpfLNLGHzttk5AxKh/m2z60l+TmPNnL+n2UT/icyXTGNfCLbyPG9lfHHLYWcgVIY+fkk"
    "HW6a/MWvkZ+r5NV7e7IauXxusTQoHHDhw9RhdXKwZcaMqsGaxnX9dY3/whSupmU1++vmvmewrnH7YF3Tde4ho5FDMCcqjd7lRsMw"
    "NIwNTpvKcmc18uENLUcOtTbfpe9Jx5Wnv7b43QelzFuKkpXKyFGdL38wxRC+C5nMCjO1cVz03H4nifkJSebFktX56FmPh5iXgEwr"
    "Jc3KC9ODIZNk/hCuwRQvk+Q90GDmvb+Q9Hm01pNAsarWjyS9hyTTLCPBLHhfh+O3imOYeU0ex/8dx/FywsewjxEGvI97gGOYPpaP"
    "QdmQcSG8HPhlIow8E6ju1flB6P2vwfdMxysEk5GnmjA9yLfXuk5TiJHrvCAvss2rgueW1yRD5cdIZe1+Q7Xzbhuqa1qxPBQK98yZ"
    "txdXw0ODtY3O0BgvIz9g4fzUPOUuNfFoNG1+5p3FyFFtPtR1w/rh9mV/kvfAmcClo/m5wbZln02GQk0mA2dRNqUycjkVajH1M5IJ"
    "r2FsqB1A9T9WsUNHNUwbqukgfXRs02kr9xLAgwFL05pmTcN32+9wqmIpNVuiAXwmUxot1GSAYlWtbyfJ+LkI/x/T8XyUCf0iwffI"
    "L8UwcuTxXySdDyu1IJMCU+7quIVQzkaOJjOUqk3ovKBcwW8MzwtOb2pCK3+Ga+efnGbk7tSuXkb+wwtPcgwqEongC+jglspTnUgm"
    "s5FvaV1y0Ehby+3D7S3/pz/7UFvzyJknHnRlTfWM1ItLMhr9nTZvKYpSKiP3mtqxGDKN19bVolKo+vLiIyR08sL8yX6q1g90/2pu"
    "IPF4dC9MeU60Mhk58BotIIXPBrSR4775kZ7NbmcwclPPbi+ZmiomysiPIaF0iBdYnV4KvwmvjpEPkHR8VMHjc2jhuvE/zvQbK2cj"
    "59kgcf3onCs7qum8oFzA/0KnxxTRk4++qrm7SyPvr2lyjM3LyCEYVDIeT7WJYjIVKpXji+8wWYx8qOOsfYfuXvnoUEfzXcMdLS/K"
    "zzjS0fLKcMeynw3fsWLrwMZrDnKTwLhlz+UqbdxaFKeUbeR4KdNf1EzCmz6MA98BtOehp3craSXpG6TPkVD9hB8xSnEoRT9E0vlc"
    "TzKBt13TQwhVzP/pbqPUjPNi+zMk7sV7LUkaOYYi4XplZxaAhxa2kScfx0smb/udv71YymbkqIlA7Qr6FeD+Q3qOdO5oWKyqdWnk"
    "eMDi+5JJMm88uPH/DUJeNJDkObMJhqeZKCPHuXQ6LdyzTKDvhildNnlRzkau4/eRGB0G5QKq000jSyYvQ3W7/3igrvHz7m5GI19z"
    "ycmOScUjEUzL6JCIRv+6YsWK6X19fbsNDPR8FX8zaaCnh/6YwyAy6S9t3rx5gSnsp52Xz+gkDfRufsUUPjy8ajrCB7s3fWtr+3kz"
    "h2/6WMNQ25KPDbcvGTZ9HjLxV7e0/8/Lw23n3DJ8+/KDZV79vZuv7e/vfzO2pyYSFyViMRiaA33mO7Rxa1G0Uho5xp9iEoTLSTyX"
    "edDAJPFChc+Kv34+LwyaO7bBkAF36IIRc/soSi1YSQrbkDRy7s8hjQLwNl6++Bx4KPFiLN8leYEmo1zE52LhfKZ4mYQOTrmgH6By"
    "zYNSVK0P4UAWZN6ozcLEREHIa24AWVXqR2zkprBC5IUpLoQXNF6WF9919LCWkusO8G8uF3kxmYz8OyRGh0G5YmqCPJ20c5DJyEfa"
    "W0Znz5yOdcBTbTgHHnjgwdWzZj032Nf3mf7+nh/jbyYN9HT/1nScNdDbe8dQX8/XTGHQ8OaOzwx13/zKyK3Lv7vlls93kRE/PNLa"
    "8orpeodQ2qZwxBu55fxVg3dcfN5w50onj8He7kdN+bMG+nvoMnouuuPWm780LZmUX5SpJuPWonilNPJigeltsTSnHAKWDZgHHlzc"
    "OY4fTCh5ynm6AW9LI8eUnqjVeVockyUxtH1xBzr8MNFmzmFBwfmxTCW7IMEKZvqccilYbeSYataPUNqU6XIxctT6/COLZN5ByrRw"
    "k985+aWKbeS6Shc99vF7kGDNcRkH+iKJwRrzXh1EveTFZDLyI0iMDoNyBdMK6zz0fBGTl0xGDl325fc7RkWl0tTiLLTdHguHT95Z"
    "OrsB9Frv6enZKxmN/p6KnigdOsSj0T9q0zaJou4KRl4o0rj3IuGFgPcB2sYOJWVrI+cHG2ohAK9JjmEnPEY9yB8pn5c1kUaOHtd6"
    "TCzr6yRQrKp1jIfHUC4901om4beKNFifwBSej0xGLudsl7qCJJFhxTZyvLx+kpRpSHA2Iw+ScjVyjI7Q8SU6TIf7xTTPBgoFk59s"
    "Rg411c9BWznaGFIlMTLzp2/paEst7enFZDLyRfvue1lyypRN7iE4wttMpm0SRS+1kWMctP6SToQKBUNq8F1i0M6ue6ti//AMAjBq"
    "rhrDwxIldkyVClJ9HQJC34OJMvIqkj6XrlpFNT2axlDaM92bXIQhYgDNJvht84gATaZlabVwfSDf9l2TTEZuigeVk5H7odRGfjAJ"
    "LxpeOpmk0+D7Z4orpdNkMnI9fwIk0WE63C9o6tP5TI7Z37Lhx8jvuu5Mx6yotIqSAFM9u3JW1hs6WYx81bU/vI5K33jLZ4wLrniJ"
    "4lsj9w9KAXiAodSWr9AZxnR8ItD3YCKM3LSWOZRpCkqUlGFyWC0Mc7ub7gfuE8JZmHQFQm0GJPND6cuENnIs3iIlw9jI0RNbx8tX"
    "pnHhXtMI+zFyLEnM2kKScXAfZTheCmU4JMMhL77nQ6tIOn/0RzDFlcq1zwUwGXmxlMnITXMoSHSYDveL6QUj37zKCz9GDn32Y+90"
    "DIvM7lNu0tCe8+efkYhE0GbqOTnIJDHyRDIWe+GYww5Dla5DMhLZrs06kyiJNXJvUCWs1+XWHa+CkheYwhVtlPlInwMGaIrnR28j"
    "aUzjhfGdRzswwPj7oKrTM8kLbeToUIiXCB4ZIMPYyBnTDHO5yOvZ4DXM0Y+RS7SRYy4DSSHjyHW6IIV7kyvlauR6VkpM1yyRYax8"
    "MeWFl+XJjV8jh/aeV8OmlZrOMhoOn0Mm2OXujmMSGHmMrh+9kFNziMcikSu0UWcTJbNG7g2nxUOTq9HfREJbcKGS1wZ5gUVZdNxS"
    "yLS2P6q0uec9hI5lqd+YACsSmqbiDUIYReBFpqp1Pc+5NnIZlo/mk0xglkmEYxijjJ+rkeuSPfdDYKyRByMvIzcteKOnWNXhUL6Y"
    "qtczjXCZHORi5EOtLaO7JRM841vqQROPRK5LRqOmxR3K3sgxyU1irJewQy7t4lKUtByNHGPFMUQnX+n8oFzhBy5LP+gLwfSZvShn"
    "IweYHxvh+J/h4ZYJNEtg2dfbSdrIchVK+vhfm6YIZbSRm6YOZRXLyAHCUfUu4+dq5LheGQcTE0mskQcjLyPH3P06LtZRkOhwKF8w"
    "nFHnJZtUJye5GDl06w9Od4wrGY/jAYIvuQOVYq8kM8dYvTTK2Min0wvJ07FYjMdzosfPIm3QfkXJy9HI0QmsEHR+UK7wuG6WnI4S"
    "PddlWBDyotyNHCx1/wYB/vf63PmijRzcQ8L2r92/rGxGng0dP5ORYz1qIOPnauQyHMLkR5JCjFwuRuQlnTeEdvps8YIyckzQhCYc"
    "L+E7qdOg1sIUV0qn8TJyzH2h4y4iSXQ45Acs/2taQEdPtOQ3v/IlVyOHWi8/zTEvKs2iLSPVPn7IAQdcNbOi4rWezZtGB/t7g9YL"
    "3up+2Xz8dQ309b7K2+tWX/cKXf+rxx577B7upYMGacy5itJbIzej068hMWi31uGFygt0DsLLZz7S50Cve1M8P3ovSYLJTnT+pZIX"
    "JiMHmPRFX382I8f3NJN0/ExGzsj4uRg5nl0yHNIUYuTZQC2Iztsrfx3HZOTZ2npNRl7q4Wc6HqTxE8fEbSSOj4IcP6NNL0bSCyYf"
    "+Rg5tHaFO+tbNAozT80VTBsLqaSLNx7nC1JuJfJEJHIpXTNWyJLzG8+la4a5jzNov6I8rJGPxzQeHNfJoOQhw1BlK3tY56OJQF4j"
    "ZCrZ5ctkMHKv9cHRnCaPQ8WsWmdk/FyMHIYkwyHNRBq5qWTo9d3S8UxGjuNYzAjNDSbQFwNV2VJe87wz+Ro5RhpIoUrbhM4b0viJ"
    "YwLT+8o0qD0CnyXJ45Bp3YjJQ75GDl399Q84JubOx57qLEYkk5HI/WSO13Rv7ioLI7+lvfVX8VjscTJyLPuZAhPbaFPOR5SVNfLx"
    "oBpdps32kMfMcW8NQJhUJkj0de5qRi7joA2fq9VNKrWR4yUdnW9ZMkz/37SRmjr8TYSRY9y+10x4qZEzCh1PG7lp5rIgSpn5Grkf"
    "TGPUf0XS6DiQH/SMeEMkwPM1oH8I+ppMfgoxcujuVWeOViQSbGb7j+U6RiIcPpPCXo2OTT5hpAhGHo5HIlfvNnUqevumQSXzddqQ"
    "8xVlZ408HSycotN+i8TgLV2HB6UnSUGi8w/SyFEigjlmkjy3KdwkPUbcT1ovdD5SesEebeScN8YK43eMONiW54XwP0MY4qAqn49n"
    "WvyGkefPJPl/w33X4SipaYI28jkknR9rB8kLHVcbuWkyIa+XglyYSCM/nqS/p6j+18hwlh/0+HRez3/no1Ajh+5Zd9bonMqZjqEl"
    "otFb3KwdmpqakmSkP0hQaZh+EShxpTGRRk7nvDgZj79Ev1isWSypoOv8szbjQkR5lqORbyChN3S+0vlBfvkySadNjQ4gLiXp8KCE"
    "CU+CROcfpJFnA6UIeW58NowrzwZe4mQ6KF9kHljMgrexwp1+YdNGDjBpioxjWsse39VscbyQ6TJJ/t9MM8+ZSrBBGjmGVem8pDL9"
    "X3VcbeSm3t9BMJFGzuBl7WYS8jbNLqjPD/lBp2km7ZwEYeSs4w5f6JgaGeiT6AHunoJJOMPUYrHnqSSMsXzOdK9BG3kiFNobJW06"
    "z7NyfngmGo0u0yYchCjrcjTyiZBfsqXFPP0whSCkz7OMFCQ6/2IZ+SkkfW4IVcIogWUiKCPH8qoyD3TQwoxxstOeDDcZOdBxYJAS"
    "GQ6hycEvOq2X5P/NFG6iUCNHezXa7XUeWnoxFY2cZ4CFFw+YIKSXY4WCoBhGng19fugNJC8wVwWWZdZpUBuycxKkkUNrLjl1dEbF"
    "VMfcEvE4xqeOe8OKhcOnkNn/Fab+nuOOu+3ss89OLVJiIouRx9atXn1pMhJZjQ5r9BelBNM43PnafIMU5W+N/HWw7K1OF7S5MvhB"
    "63MFjc6/mCXyOpLXevM8uQ7aXGF8EJfqMPRGx88H9LSXeZh6RstwLyNHr2UZD3N8M2inlGG6w1o2ZNp2kqnfBMTPmeUkmQbyGvqX"
    "j5Hj+eN3RAbuF6YOzYapY1wmYbKkICgHI+cmmUK18xK0kUMDG5pHTzruIMfgsNgKlYxvpVPpN3BQsff8+UdXxOMDMGEqSf+RDP7n"
    "sUjka4lI5O1x9y2VjTwWix2UCIc/Tn+voPD74rHYX3CO+Q0Nt1Jc9JI3nWMWnf830nQnQnQea+SvY5oH2091sAnU3GAsKCaJOIOE"
    "ua9ZmOlMP+D+TQoamT9UTCMH6PGrZ3SDwaKDE8AiGzLMS7mCyXx0SZBB1TdLhrORy2NByGtBFyDj+XkJ0L3w8aLkRa5GjuVidXwv"
    "oU3cqze3xjQfeSah/TkIysHIMW5dX0Ou8hr+tnMwEUbO6rtx6egRb9krZXZk1t1UdDjQPbUXc+ORyPFkvs1k6itIl82tq+12t1fg"
    "eDIaPZrioW3Ok2Q4fCq9GDwmzXYiRae0Rv46uioR61oXgp4PO5MmouSvz1FsIwfonIWXFJz/dyQujTP6GrUwz3uu9JBkHptJDIxC"
    "hrHwYgVMYYUoKCN/iiTjQ5kWIMmnRI5+DDqNFF7KsG5+LmClOlNeJiF/z/UvcqQcjBwv8161Un6EgmAuTTWTj4k0chamdv2PA/ca"
    "nZYc690OYSY4Or0cslYoSZTKc13sJCjR+cvRyEvZax0PQBgO0mSa/tMPfl9Sgu7kxujzlMLIAcx8eGxzHBhDr6+ThWrWbG3qXsgS"
    "pq5VkeeAUHrHmvNAhxWqTEaeK3L8O3rIZyIfIwemqnAMx3wHKV/QJIAaD52vFNbcDvJZVA5GzqD2Rzf1ZBIMfKLmligvimHkrKHW"
    "5tFrLvzA6JwZ09NMkErYf0hEIm0krLHsl90S4fCSeCw2QiX1v8r8SiG6HmvkZvwMH8qGaQYuKfSL8BziGAD6fKUy8kygzVleI5Y+"
    "hWFhtbVCS2cYbYJaEQ161GOiJdwPdGDlqn6AqU6DVFAlTAad9XCfsrVP52vkcppS/A5nk4IA9wH9JjACRN4fnA9NIUFTTkbO4FmH"
    "e4CCoJcQZ9ehmEau9b0vnzh6/Nv3HZ0za4bRHCeT6FaW2sgtFktu+OlkZrGUP6U0cpNu/O5po5/86LtGjztq/9E3v6H+RSqt/45l"
    "MtByEd1Ka+QWi8ViKT7lZuRSIx1LeW5cB5OBlovo8qyRWywWi6X4WCMPRnR51sgtFovFUnyskQcjujxr5BaLxWKxWCwWi8VisVgs"
    "FovFYrFYLBaLxaIJhf4/sejhcs84eEUAAAAASUVORK5CYII="
)

def _ppt_step_to_int(step_str):
    nums = re.findall(r"\d+", str(step_str))
    return int(nums[0]) if nums else 1

def _ppt_extract_lot_label(wid):
    s = str(wid).strip()
    m = re.search(r"lot\s*(\d+)", s, re.IGNORECASE)
    if m:
        return f"Lot {m.group(1)}"
    return s.split("-")[0].strip() if "-" in s else ""

def _ppt_parse_dt(raw_val):
    s = str(raw_val).strip()
    if not s or s.upper() in ["NAN", "NONE", "BANK", "HOLD", "INPR", "SCRP", "SKIP"]:
        return None
    # 若為 ISO 8601 UTC 字串 (例如 2026-12-10T08:11:00.000Z)，自動轉為台灣時區 (UTC+8)
    if re.search(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?Z$", s, flags=re.IGNORECASE):
        try:
            dt_utc = pd.to_datetime(s, utc=True)
            if pd.notna(dt_utc):
                tw_tz_iso = datetime.timezone(datetime.timedelta(hours=8))
                return dt_utc.tz_convert(tw_tz_iso).to_pydatetime().replace(tzinfo=None)
        except Exception:
            pass
    is_pm = any(tok in s for tok in ["下午", "晚上", "PM", "pm"])
    is_am = any(tok in s for tok in ["上午", "凌晨", "AM", "am"])
    s_clean = s.replace("年", "-").replace("月", "-").replace("日", " ")
    for tok in ["上午", "下午", "中午", "凌晨", "晚上"]:
        s_clean = s_clean.replace(tok, " ")
    s_clean = re.sub(r"\s+", " ", s_clean).strip()

    m_zh = re.match(
        r"^(\d{4})[-/\.](\d{1,2})[-/\.](\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$",
        s_clean,
    )
    if m_zh:
        yr, mo, dy = int(m_zh.group(1)), int(m_zh.group(2)), int(m_zh.group(3))
        hr, mn, sc = int(m_zh.group(4) or 0), int(m_zh.group(5) or 0), int(m_zh.group(6) or 0)
        if is_pm and hr < 12:
            hr += 12
        elif is_am and hr == 12:
            hr = 0
        try:
            return datetime.datetime(yr, mo, dy, hr, mn, sc)
        except Exception:
            pass

    m_rev = re.match(
        r"^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s+(\d{4})[-/\.](\d{1,2})[-/\.](\d{1,2})$",
        s_clean,
    )
    if m_rev:
        hr, mn, sc = int(m_rev.group(1)), int(m_rev.group(2)), int(m_rev.group(3) or 0)
        yr, mo, dy = int(m_rev.group(4)), int(m_rev.group(5)), int(m_rev.group(6))
        if is_pm and hr < 12:
            hr += 12
        elif is_am and hr == 12:
            hr = 0
        try:
            return datetime.datetime(yr, mo, dy, hr, mn, sc)
        except Exception:
            pass

    try:
        dt = pd.to_datetime(s_clean)
        if pd.notna(dt):
            res_dt = dt.to_pydatetime().replace(tzinfo=None)
            if is_pm and res_dt.hour < 12 and "pm" not in s.lower():
                res_dt += datetime.timedelta(hours=12)
            elif is_am and res_dt.hour == 12 and "am" not in s.lower():
                res_dt -= datetime.timedelta(hours=12)
            return res_dt
    except Exception:
        pass
    return None

def format_spc_time_str(raw_val):
    """將任意時間字串統一格式化為 YYYY/MM/DD HH:MM"""
    dt = _ppt_parse_dt(raw_val)
    if dt is not None:
        return dt.strftime("%Y/%m/%d %H:%M")
    return str(raw_val or "").strip()

def build_spc_group_specs_and_records(df_route, df_spc):
    """彙整母表 (route_template) 與 SPC Viewer 工作表之所有 SPC Group 規格、前一站製程機台/Recipe 與量測紀錄"""
    group_specs = {}
    wafer_prev_proc_map = {}

    if df_route is not None and not df_route.empty:
        w_col = next((c for c in df_route.columns if str(c).strip().lower() in ("wafer id", "id", "wafer")), None)
        sg_col = next((c for c in df_route.columns if str(c).strip().lower() in ("spc group", "spc_group")), None)
        tgt_col = next((c for c in df_route.columns if str(c).strip().lower() == "target"), None)
        ucl_col = next((c for c in df_route.columns if str(c).strip().lower() == "ucl"), None)
        lcl_col = next((c for c in df_route.columns if str(c).strip().lower() == "lcl"), None)
        mod_col = next((c for c in df_route.columns if "module" in str(c).lower()), None)
        tool_col = next((c for c in df_route.columns if "tool" in str(c).lower()), None)
        rec_col = next((c for c in df_route.columns if "recipe" in str(c).lower()), None)
        desc_col = next((c for c in df_route.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), None)
        fco_col = next((c for c in df_route.columns if "check out" in str(c).lower()), None)

        if sg_col:
            rows_list = df_route.to_dict("records")
            for idx_r, r in enumerate(rows_list):
                g_name = str(r.get(sg_col, "")).strip()
                if not g_name or g_name.lower() in ("nan", "none"):
                    continue
                info = group_specs.setdefault(
                    g_name,
                    {
                        "target": None,
                        "ucl": None,
                        "lcl": None,
                        "module": "",
                        "tool": "",
                        "recipe": "",
                        "desc": "",
                        "prev_tool": "",
                        "prev_recipe": "",
                        "prev_tools_list": [],
                        "prev_recipes_list": [],
                    },
                )
                for k_sp, col_sp in (("target", tgt_col), ("ucl", ucl_col), ("lcl", lcl_col)):
                    if col_sp and info[k_sp] is None:
                        raw_num = str(r.get(col_sp, "")).strip().replace(",", "")
                        if raw_num:
                            try:
                                info[k_sp] = float(raw_num)
                            except ValueError:
                                pass
                for k_meta, col_meta in (("module", mod_col), ("tool", tool_col), ("recipe", rec_col), ("desc", desc_col)):
                    if col_meta and not info[k_meta]:
                        mv = str(r.get(col_meta, "")).strip()
                        if mv and mv.lower() not in ("nan", "none"):
                            info[k_meta] = mv

                # 向上回溯同一片 Wafer 的前一個非量測製程站點 (Process Tool & Recipe)
                cur_wid = str(r.get(w_col, "")).strip() if w_col else ""
                found_prev_t, found_prev_r = "", ""
                for back_i in range(idx_r - 1, -1, -1):
                    pr = rows_list[back_i]
                    if w_col and str(pr.get(w_col, "")).strip().upper() != cur_wid.upper():
                        break
                    if fco_col and str(pr.get(fco_col, "")).strip().upper() == "SKIP":
                        continue
                    pm = str(pr.get(mod_col, "")).strip() if mod_col else ""
                    pt_raw = str(pr.get(tool_col, "")).strip() if tool_col else ""
                    pt_canon = _match_route_tool_to_canonical(pt_raw) if pt_raw else ""
                    if is_me_measurement_step(pm, pt_canon):
                        continue
                    found_prev_t = re.sub(r"\s+", " ", pt_raw).strip()
                    found_prev_r = re.sub(r"\s+", " ", str(pr.get(rec_col, "")).strip()) if rec_col else ""
                    break

                # 若前幾站皆為 ME 而未抓到非 ME 站，退而取緊鄰的上一站 (Step - 1)
                if not found_prev_t and idx_r > 0:
                    pr_imm = rows_list[idx_r - 1]
                    if not w_col or str(pr_imm.get(w_col, "")).strip().upper() == cur_wid.upper():
                        found_prev_t = re.sub(r"\s+", " ", str(pr_imm.get(tool_col, "")).strip()) if tool_col else ""
                        found_prev_r = re.sub(r"\s+", " ", str(pr_imm.get(rec_col, "")).strip()) if rec_col else ""

                if found_prev_t and found_prev_t not in info["prev_tools_list"]:
                    info["prev_tools_list"].append(found_prev_t)
                if found_prev_r and found_prev_r not in info["prev_recipes_list"]:
                    info["prev_recipes_list"].append(found_prev_r)
                if cur_wid and (found_prev_t or found_prev_r):
                    wafer_prev_proc_map[(g_name.upper(), cur_wid.upper())] = (found_prev_t, found_prev_r)

    for _, inf in group_specs.items():
        if inf["prev_tools_list"]:
            inf["prev_tool"] = " / ".join(inf["prev_tools_list"][-3:])
        if inf["prev_recipes_list"]:
            inf["prev_recipe"] = " / ".join(inf["prev_recipes_list"][-2:])

    if df_spc is not None and not df_spc.empty:
        g_col_s = next((c for c in df_spc.columns if str(c).strip().lower() == "group"), "Group")
        if g_col_s in df_spc.columns:
            for gv in df_spc[g_col_s].tolist():
                gs = str(gv).strip()
                if gs and gs.lower() not in ("nan", "none"):
                    group_specs.setdefault(
                        gs,
                        {
                            "target": None,
                            "ucl": None,
                            "lcl": None,
                            "module": "",
                            "tool": "",
                            "recipe": "",
                            "desc": "",
                            "prev_tool": "",
                            "prev_recipe": "",
                            "prev_tools_list": [],
                            "prev_recipes_list": [],
                        },
                    )

    records_by_group = {gk: [] for gk in group_specs}
    group_canonical_name = {gk.upper(): gk for gk in group_specs}

    if df_spc is not None and not df_spc.empty:
        g_col_s = next((c for c in df_spc.columns if str(c).strip().lower() == "group"), "Group")
        t_col_s = next((c for c in df_spc.columns if str(c).strip().lower() == "time"), "Time")
        w_col_s = next((c for c in df_spc.columns if str(c).strip().lower() in ("wafer_id", "wafer id")), "Wafer_ID")
        r_col_s = next((c for c in df_spc.columns if str(c).strip().lower() == "recipe"), "Recipe")
        avg_col_s = next((c for c in df_spc.columns if str(c).strip().lower() == "avg"), "Avg")
        unif_col_s = next((c for c in df_spc.columns if str(c).strip().lower() == "unif"), "Unif")

        if g_col_s in df_spc.columns and w_col_s in df_spc.columns:
            for row_order, (_, row) in enumerate(df_spc.iterrows()):
                g_raw = str(row.get(g_col_s, "")).strip()
                wid_v = str(row.get(w_col_s, "")).strip()
                if not g_raw or not wid_v:
                    continue
                g_canon = group_canonical_name.get(g_raw.upper(), g_raw)
                spec_inf = group_specs.setdefault(
                    g_canon,
                    {
                        "target": None,
                        "ucl": None,
                        "lcl": None,
                        "module": "",
                        "tool": "",
                        "recipe": "",
                        "desc": "",
                        "prev_tool": "",
                        "prev_recipe": "",
                        "prev_tools_list": [],
                        "prev_recipes_list": [],
                    },
                )
                pts_v = []
                for i in range(1, 6):
                    pt_raw = str(row.get(f"Pt_{i}", "")).strip().replace(",", "")
                    try:
                        pts_v.append(float(pt_raw))
                    except ValueError:
                        pts_v.append(None)
                valid_pts = [p for p in pts_v if p is not None]
                raw_avg_str = str(row.get(avg_col_s, "")).strip().replace(",", "")
                try:
                    avg_v = float(raw_avg_str) if raw_avg_str != "" else None
                except ValueError:
                    avg_v = None
                if avg_v is None and valid_pts:
                    avg_v = sum(valid_pts) / len(valid_pts)
                # 若 5 點皆未填寫且 Avg 為空或 0 (空白預留列)，視為尚未量測，不納入計算與進點
                if avg_v is None or (len(valid_pts) == 0 and abs(avg_v) < 1e-12):
                    continue
                raw_unif = str(row.get(unif_col_s, "")).strip().replace("%", "").replace(",", "")
                try:
                    unif_v = float(raw_unif)
                except ValueError:
                    unif_v = (
                        ((max(valid_pts) - min(valid_pts)) / (2.0 * abs(avg_v)) * 100.0)
                        if (len(valid_pts) == 5 and abs(avg_v) > 1e-12)
                        else 0.0
                    )

                if len(valid_pts) >= 2:
                    range_v = max(valid_pts) - min(valid_pts)
                elif unif_v > 0 and avg_v is not None:
                    range_v = 2.0 * abs(avg_v) * (unif_v / 100.0)
                else:
                    range_v = 0.0

                tm_raw = str(row.get(t_col_s, "")).strip()
                dt_parsed = _ppt_parse_dt(tm_raw)
                tm_fmt = dt_parsed.strftime("%Y/%m/%d %H:%M") if dt_parsed else tm_raw
                sort_ts = dt_parsed.timestamp() if dt_parsed else 0.0

                prev_t_w, prev_r_w = wafer_prev_proc_map.get((g_canon.upper(), wid_v.upper()), ("", ""))
                canon_prev_t = _match_route_tool_to_canonical(prev_t_w) if prev_t_w else ""
                sheet_rec_val = str(row.get(r_col_s, "")).strip()
                me_rec_default = spec_inf.get("recipe", "")
                eff_prev_recipe = prev_r_w if prev_r_w else (sheet_rec_val if (sheet_rec_val and sheet_rec_val != me_rec_default) else "")
                rec_str = sheet_rec_val or me_rec_default or eff_prev_recipe

                records_by_group.setdefault(g_canon, []).append({
                    "wafer_id": wid_v,
                    "time": tm_fmt,
                    "dt_obj": dt_parsed,
                    "sort_ts": sort_ts,
                    "row_order": row_order,
                    "pts": [round(p, 3) if p is not None else round(avg_v, 3) for p in pts_v],
                    "has_5pts": (len(valid_pts) == 5),
                    "avg": round(avg_v, 2),
                    "range": round(range_v, 2),
                    "unif": round(unif_v, 2),
                    "recipe": rec_str,
                    "prev_tool": canon_prev_t or prev_t_w,
                    "prev_recipe": eff_prev_recipe,
                })

    for gk, r_list in records_by_group.items():
        r_list.sort(key=lambda r: (0 if r["sort_ts"] > 0 else 1, r["sort_ts"], r["row_order"]))
        if not group_specs[gk].get("prev_recipe"):
            distinct_r = []
            for r_it in r_list:
                rv = r_it.get("recipe", "")
                if rv and rv != group_specs[gk].get("recipe", "") and rv not in distinct_r:
                    distinct_r.append(rv)
            if distinct_r:
                group_specs[gk]["prev_recipe"] = " / ".join(distinct_r[-2:])

    return group_specs, records_by_group

SPC_BIAS_CONFIG_MAP = {
    "BSTSV_ET3AEI": {
        "minuend": "BSTSV_CVD2",
        "subtrahend": "BSTSV_ET3AEI",
        "minuend_short": "CVD2",
        "subtrahend_short": "ET3AEI",
        "formula_full": "(BSTSV_CVD2) - (BSTSV_ET3AEI)",
        "formula_short": "CVD2 - ET3AEI",
        "primary_group": "BSTSV_ET3AEI",
    },
    "BSTSV_CVD2": {
        "minuend": "BSTSV_CVD2",
        "subtrahend": "BSTSV_CVD1",
        "minuend_short": "CVD2",
        "subtrahend_short": "CVD1",
        "formula_full": "(BSTSV_CVD2) - (BSTSV_CVD1)",
        "formula_short": "CVD2 - CVD1",
        "primary_group": "BSTSV_CVD2",
    },
}

def get_spc_bias_config(group_name):
    """回傳指定 SPC Group 的 Bias 計算設定；若該群組不支援 Bias Chart 則回傳 None"""
    g_up = str(group_name or "").strip().upper()
    if g_up in SPC_BIAS_CONFIG_MAP:
        return dict(SPC_BIAS_CONFIG_MAP[g_up])
    if g_up == "CVD2":
        return {
            "minuend": "CVD2",
            "subtrahend": "CVD1",
            "minuend_short": "CVD2",
            "subtrahend_short": "CVD1",
            "formula_full": "(CVD2) - (CVD1)",
            "formula_short": "CVD2 - CVD1",
            "primary_group": "CVD2",
        }
    return None

def _find_matching_spc_group_key(records_by_group, target_name):
    """不分大小寫尋找對應的 SPC Group 名稱（自動相容有無 BSTSV_ 前綴，例如 BSTSV_CVD1 / CVD1）"""
    if not records_by_group or not target_name:
        return None
    t_up = str(target_name).strip().upper()
    exact = next((k for k in records_by_group.keys() if k.strip().upper() == t_up), None)
    if exact:
        return exact
    stripped = t_up.replace("BSTSV_", "")
    alt_candidates = {stripped, f"BSTSV_{stripped}"}
    for k in records_by_group.keys():
        if k.strip().upper() in alt_candidates:
            return k
    for k in records_by_group.keys():
        ku = k.strip().upper()
        if ku.endswith(f"_{stripped}"):
            return k
    return None

def build_spc_bias_records(records_by_group, group_name):
    """
    通用 SPC Bias & Bias Range 計算引擎：Bias = (minuend) - (subtrahend)
    - BSTSV_ET3AEI: (BSTSV_CVD2) - (BSTSV_ET3AEI)
    - BSTSV_CVD2  : (BSTSV_CVD2) - (BSTSV_CVD1)
    若某片 Wafer 在任一邊沒有量測紀錄，則不做計算亦不進點。
    """
    cfg = get_spc_bias_config(group_name)
    if not cfg or not records_by_group:
        return []

    min_key = _find_matching_spc_group_key(records_by_group, cfg["minuend"])
    sub_key = _find_matching_spc_group_key(records_by_group, cfg["subtrahend"])
    prim_key = _find_matching_spc_group_key(records_by_group, cfg["primary_group"]) or min_key
    if not min_key or not sub_key:
        return []

    min_list = records_by_group.get(min_key, [])
    sub_list = records_by_group.get(sub_key, [])
    prim_list = records_by_group.get(prim_key, [])
    if not min_list or not sub_list or not prim_list:
        return []

    other_is_minuend = (prim_key.strip().upper() != min_key.strip().upper())
    other_list = min_list if other_is_minuend else sub_list
    other_map = {}
    for ro in other_list:
        w_u = str(ro.get("wafer_id", "")).strip().upper()
        if w_u and ro.get("avg") is not None:
            other_map[w_u] = ro

    bias_records = []
    for row_idx, rp_item in enumerate(prim_list):
        w_raw = str(rp_item.get("wafer_id", "")).strip()
        w_u = w_raw.upper()
        if not w_u or rp_item.get("avg") is None:
            continue
        ro_item = other_map.get(w_u)
        if ro_item is None or ro_item.get("avg") is None:
            # 任一站沒有量測則跳過，不做計算也不進點
            continue

        r_min = ro_item if other_is_minuend else rp_item
        r_sub = rp_item if other_is_minuend else ro_item

        min_avg = float(r_min["avg"])
        sub_avg = float(r_sub["avg"])
        bias_avg = round(min_avg - sub_avg, 2)

        both_5pts = bool(r_min.get("has_5pts") and r_sub.get("has_5pts"))
        if both_5pts and len(r_min.get("pts", [])) == 5 and len(r_sub.get("pts", [])) == 5:
            bias_pts = [round(float(pm) - float(ps), 3) for pm, ps in zip(r_min["pts"], r_sub["pts"])]
            bias_range = round(max(bias_pts) - min(bias_pts), 2)
            bias_unif = (
                round(((max(bias_pts) - min(bias_pts)) / (2.0 * abs(bias_avg)) * 100.0), 2)
                if abs(bias_avg) > 1e-12
                else 0.0
            )
        else:
            bias_pts = [round(bias_avg, 3)] * 5
            bias_range = 0.0
            bias_unif = 0.0

        dt_prim = rp_item.get("dt_obj")
        dt_other = ro_item.get("dt_obj")
        valid_dts = [d for d in (dt_prim, dt_other) if d is not None]
        pair_latest_dt = max(valid_dts) if valid_dts else None
        disp_dt = dt_prim if dt_prim is not None else dt_other
        tm_disp = rp_item.get("time") or ro_item.get("time") or ""
        sort_ts = disp_dt.timestamp() if disp_dt is not None else 0.0

        bias_records.append({
            "wafer_id": w_raw,
            "time": tm_disp,
            "dt_obj": pair_latest_dt,
            "sort_ts": sort_ts,
            "row_order": row_idx,
            "pts": bias_pts,
            "has_5pts": both_5pts,
            "avg": bias_avg,
            "range": bias_range,
            "unif": bias_unif,
            "minuend_name": min_key,
            "subtrahend_name": sub_key,
            "minuend_short": cfg["minuend_short"],
            "subtrahend_short": cfg["subtrahend_short"],
            "minuend_avg": round(min_avg, 2),
            "subtrahend_avg": round(sub_avg, 2),
            "recipe": rp_item.get("recipe", ""),
            "prev_tool": rp_item.get("prev_tool", ""),
            "prev_recipe": rp_item.get("prev_recipe", ""),
        })

    bias_records.sort(key=lambda r: (0 if r["sort_ts"] > 0 else 1, r["sort_ts"], r["row_order"]))
    return bias_records

def build_et3aei_bias_records(records_by_group):
    return build_spc_bias_records(records_by_group, "BSTSV_ET3AEI")

def _ppt_format_tech_label(tech_str, is_15):
    cat = normalize_tech_category(tech_str, is_15)
    if cat == "TSV1.5+TSV2.0":
        return "TSV1.5 + TSV2.0"
    return cat

def _ppt_add_arrow_ends(line_format, head=False, tail=True):
    ln = line_format._get_or_add_ln()
    for tag in ["a:headEnd", "a:tailEnd"]:
        old = ln.find(qn(tag))
        if old is not None:
            ln.remove(old)
    if head:
        he = OxmlElement("a:headEnd")
        he.set("type", "triangle")
        he.set("w", "med")
        he.set("len", "med")
        ln.append(he)
    if tail:
        te = OxmlElement("a:tailEnd")
        te.set("type", "triangle")
        te.set("w", "med")
        te.set("len", "med")
        ln.append(te)

def _ppt_set_cell_border(cell, border_color="DEE2E6", border_width="12700"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(qn(f"a:{edge}"))
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", str(border_width))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", border_color)
        sf.append(srgb)
        ln.append(sf)
        tcPr.append(ln)

PPT_DEFAULT_FONT = "Microsoft JhengHei"

def _ppt_set_run_font(run, font_size=10, bold=False, color=(33, 37, 41), typeface=PPT_DEFAULT_FONT):
    run.font.name = typeface
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*color)
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", typeface)

def _ppt_apply_default_jhenghei_theme(prs):
    """將整份 PPTX 佈景主題預設字型 (Major / Minor / Latin / 東亞正體與簡體中文) 全面設為微軟正黑體"""
    try:
        from lxml import etree
        ns_a = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for master in prs.slide_masters:
            theme_part = master.part.part_related_by(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
            )
            theme_xml = etree.fromstring(theme_part.blob)
            for tag_group in ("a:majorFont", "a:minorFont"):
                fg = theme_xml.find(f".//{tag_group}", namespaces=ns_a)
                if fg is not None:
                    for child_tag in ("a:latin", "a:ea", "a:cs"):
                        el = fg.find(child_tag, namespaces=ns_a)
                        if el is not None:
                            el.set("typeface", PPT_DEFAULT_FONT)
                    for f_el in fg.findall("a:font", namespaces=ns_a):
                        if f_el.get("script") in ("Hant", "Hans"):
                            f_el.set("typeface", PPT_DEFAULT_FONT)
            theme_part._blob = etree.tostring(theme_xml, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        pass

def _ppt_set_cell_text(cell, text, font_size=8.5, bold=False, color=(33, 37, 41), align=None):
    if align is None:
        align = PP_ALIGN.LEFT
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.06)
    cell.margin_right = Inches(0.05)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    lines = str(text).split("\n")
    for idx, ln_txt in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = ln_txt
        _ppt_set_run_font(run, font_size=font_size, bold=bold, color=color)

def _ppt_set_status_cell(cell, dot_rgb, status_text, bold=False, text_color=(33, 37, 41)):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.06)
    cell.margin_right = Inches(0.05)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT

    r_dot = p.add_run()
    r_dot.text = "● "
    _ppt_set_run_font(r_dot, font_size=8.5, bold=False, color=dot_rgb)

    r_txt = p.add_run()
    r_txt.text = str(status_text)
    _ppt_set_run_font(r_txt, font_size=8.5, bold=bold, color=text_color)

def _ppt_add_tsri_logo(slide):
    try:
        logo_bytes = base64.b64decode(TSRI_LOGO_B64)
        slide.shapes.add_picture(
            BytesIO(logo_bytes),
            Inches(10.18),
            Inches(0.08),
            width=Inches(3.00),
        )
    except Exception:
        pass

def _ppt_add_bullet_header(tf, is_first, title_text, font_size=13.5):
    p = tf.paragraphs[0] if is_first else tf.add_paragraph()
    p.space_before = Pt(2 if is_first else 8)
    p.space_after = Pt(2)
    r_b = p.add_run()
    r_b.text = "•   "
    _ppt_set_run_font(r_b, font_size=font_size, bold=True, color=(0, 0, 0))

    r_t = p.add_run()
    r_t.text = title_text
    _ppt_set_run_font(r_t, font_size=font_size, bold=True, color=(0, 0, 0))
    return p

def _ppt_add_sub_line(tf, text, color=(0, 0, 0), bold=False, font_size=12.5):
    p = tf.add_paragraph()
    p.space_before = Pt(1)
    p.space_after = Pt(2)
    r = p.add_run()
    r.text = f"      {text}"
    _ppt_set_run_font(r, font_size=font_size, bold=bold, color=color)
    return p

_PPT_S_POS = {
    "fs_s": 0.0,
    "w2w_s": 12.5,
    "etch_s": 32.0,
    "ecp_s": 48.5,
    "tpad_s": 61.5,
    "bump_s": 76.0,
    "dice_s": 88.5,
    "end": 100.0,
}

def _ppt_step_to_x_pos(step_str, is_15):
    if "." in str(step_str):
        parts = str(step_str).split(".")
        s_val = max(1, min(_ppt_step_to_int(parts[1]), 24))
        return _PPT_S_POS["tpad_s"] + (s_val / 25.0) * (_PPT_S_POS["bump_s"] - _PPT_S_POS["tpad_s"])
    m_val = _ppt_step_to_int(step_str)
    if is_15:
        m_val = max(1, min(m_val, 116))
        if m_val <= 18:
            return _PPT_S_POS["fs_s"] + ((m_val - 1) / 18.0) * (_PPT_S_POS["w2w_s"] - _PPT_S_POS["fs_s"])
        if m_val <= 36:
            return _PPT_S_POS["w2w_s"] + ((m_val - 19) / 18.0) * (_PPT_S_POS["etch_s"] - _PPT_S_POS["w2w_s"])
        if m_val <= 61:
            return _PPT_S_POS["etch_s"] + ((m_val - 37) / 25.0) * (_PPT_S_POS["ecp_s"] - _PPT_S_POS["etch_s"])
        if m_val <= 68:
            return _PPT_S_POS["ecp_s"] + ((m_val - 62) / 7.0) * (_PPT_S_POS["tpad_s"] - _PPT_S_POS["ecp_s"])
        if m_val <= 92:
            return _PPT_S_POS["tpad_s"] + ((m_val - 69) / 24.0) * (_PPT_S_POS["bump_s"] - _PPT_S_POS["tpad_s"])
        if m_val <= 106:
            return _PPT_S_POS["bump_s"] + ((m_val - 93) / 14.0) * (_PPT_S_POS["dice_s"] - _PPT_S_POS["bump_s"])
        return _PPT_S_POS["dice_s"] + ((m_val - 107) / 9.0) * (_PPT_S_POS["end"] - _PPT_S_POS["dice_s"])
    else:
        m_val = max(1, min(m_val, 92))
        if m_val <= 18:
            return _PPT_S_POS["fs_s"] + ((m_val - 1) / 18.0) * (_PPT_S_POS["w2w_s"] - _PPT_S_POS["fs_s"])
        if m_val <= 36:
            return _PPT_S_POS["w2w_s"] + ((m_val - 19) / 18.0) * (_PPT_S_POS["etch_s"] - _PPT_S_POS["w2w_s"])
        if m_val <= 61:
            return _PPT_S_POS["etch_s"] + ((m_val - 37) / 25.0) * (_PPT_S_POS["ecp_s"] - _PPT_S_POS["etch_s"])
        if m_val <= 68:
            return _PPT_S_POS["ecp_s"] + ((m_val - 62) / 6.0) * (_PPT_S_POS["tpad_s"] - _PPT_S_POS["ecp_s"])
        if m_val <= 82:
            return _PPT_S_POS["bump_s"] + ((m_val - 69) / 14.0) * (_PPT_S_POS["dice_s"] - _PPT_S_POS["bump_s"])
        return _PPT_S_POS["dice_s"] + ((m_val - 83) / 9.0) * (_PPT_S_POS["end"] - _PPT_S_POS["dice_s"])

def _ppt_get_section_name(step_str, is_15):
    if "." in str(step_str):
        return "T-Pad Process"
    m_val = _ppt_step_to_int(step_str)
    if is_15:
        if m_val <= 18:
            return "Frontside Process"
        if m_val <= 36:
            return "W2W Bonding & Grinding"
        if m_val <= 61:
            return "TSV Etch Process"
        if m_val <= 68:
            return "TSV Cu ECP Process"
        if m_val <= 92:
            return "T-Pad Process"
        if m_val <= 106:
            return "Bump Process"
        return "Dicing Process"
    else:
        if m_val <= 18:
            return "Frontside Process"
        if m_val <= 36:
            return "W2W Bonding & Grinding"
        if m_val <= 61:
            return "TSV Etch Process"
        if m_val <= 68:
            return "TSV Cu ECP Process"
        if m_val <= 82:
            return "Bump Process"
        return "Dicing Process"

def _ppt_reconstruct_prev_step(w_group, df_logs, wid, step_col, fco_col, cutoff_dt):
    raw_steps = [clean_step(s) for s in w_group[step_col].tolist()]
    non_empty_steps = [s for s in raw_steps if s]
    if not non_empty_steps:
        return ("1", False)

    total_r = len(w_group)
    curr_wip_idx = total_r
    for idx_r, r_item in w_group.iterrows():
        fv_u = str(r_item.get(fco_col, "")).strip().upper()
        if fv_u == "SCRP" or fv_u in ["", "NAN", "INPR", "HOLD", "BANK"]:
            curr_wip_idx = idx_r
            break

    past_route = []
    recent_route_before_wip = []
    any_recent_route = []
    for idx_r, r_item in w_group.iterrows():
        rdt = _ppt_parse_dt(r_item.get(fco_col, ""))
        if rdt is None:
            continue
        st_s = raw_steps[idx_r] or str(idx_r + 1)
        if rdt <= cutoff_dt:
            past_route.append((idx_r, st_s, rdt))
        else:
            any_recent_route.append((idx_r, st_s, rdt))
            if idx_r < curr_wip_idx:
                recent_route_before_wip.append((idx_r, st_s, rdt))

    past_non_bank_logs = []
    recent_ko_logs = []
    recent_adv_logs = []
    if df_logs is not None and not df_logs.empty:
        lw_cols = [c for c in df_logs.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
        ls_col = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
        lt_col = next(
            (c for c in df_logs.columns if "check out" in str(c).lower() or "time" in str(c).lower() or "時間" in str(c)),
            "Check out Time",
        )
        la_col = next((c for c in df_logs.columns if str(c).strip().lower() == "action"), "Action")
        if lw_cols and ls_col in df_logs.columns and lt_col in df_logs.columns:
            sub = df_logs[df_logs[lw_cols[0]].astype(str).str.strip().str.upper() == str(wid).strip().upper()]
            for _, lrow in sub.iterrows():
                ldt = _ppt_parse_dt(lrow.get(lt_col, ""))
                if ldt is None:
                    continue
                ls_v = clean_step(lrow.get(ls_col, ""))
                la_v = str(lrow.get(la_col, "")).strip().upper()
                if ldt <= cutoff_dt:
                    if la_v != "BANK":
                        past_non_bank_logs.append((ldt, ls_v, la_v))
                else:
                    if la_v == "KICK OFF":
                        recent_ko_logs.append((ldt, ls_v, la_v))
                    elif la_v in ("CHECK OUT", "SKIP"):
                        recent_adv_logs.append((ldt, ls_v, la_v))

    was_active_before_cutoff = bool(past_route) or bool(past_non_bank_logs)
    if not was_active_before_cutoff and (any_recent_route or recent_ko_logs or recent_adv_logs):
        return (non_empty_steps[0], True)

    # 若基準日之後母表與歷史紀錄皆無任何新過站 (Check out / Skip)，代表本週未前進，直接回傳目前停留站點
    if not recent_route_before_wip and not recent_adv_logs:
        if curr_wip_idx < total_r:
            return (raw_steps[curr_wip_idx] or str(curr_wip_idx + 1), False)
        return (non_empty_steps[-1], False)

    # 本週有推進：找出基準日之後最早推進的起始站點作為上週位置
    cand_indices = []
    if recent_route_before_wip:
        cand_indices.append(min(x[0] for x in recent_route_before_wip))
    for _, ls_ev, _ in recent_adv_logs:
        if ls_ev and ls_ev in raw_steps:
            idx_ev = raw_steps.index(ls_ev)
            if idx_ev < curr_wip_idx:
                cand_indices.append(idx_ev)

    if cand_indices:
        first_idx = min(cand_indices)
        return (raw_steps[first_idx] or str(first_idx + 1), False)

    if past_route:
        probe = max(x[0] for x in past_route) + 1
        while probe < curr_wip_idx and str(w_group.iloc[probe].get(fco_col, "")).strip().upper() == "SKIP":
            probe += 1
        final_i = min(probe, total_r - 1)
        return (raw_steps[final_i] or str(final_i + 1), False)

    return (non_empty_steps[0], False)

def generate_weekly_pptx_bytes(df_route, df_logs, df_case=None, df_spc=None, cutoff_date=None, only_leading_wafer=False):
    tw_tz = datetime.timezone(datetime.timedelta(hours=8))
    now_tw = datetime.datetime.now(tw_tz).replace(tzinfo=None)
    today_date = now_tw.date()

    if cutoff_date is None:
        cutoff_dt = now_tw - datetime.timedelta(days=7)
    else:
        cutoff_dt = datetime.datetime.combine(cutoff_date, datetime.time(23, 59, 59))

    # 解析 Case Center 機況紀錄 (共用機台編號如 SE-003 Ti/Al 與 Cu 共用同一機況，以最新更新時間為準，並彙整有效最後一行紀錄)
    case_down_map = {}
    if df_case is not None and not df_case.empty:
        tid_c = next((c for c in df_case.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        tname_c_col = next((c for c in df_case.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")
        down_c = next((c for c in df_case.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        rec_c = next((c for c in df_case.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        st_c = next((c for c in df_case.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        upd_c = next((c for c in df_case.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")
        grouped_case_entries = {}
        for _, cr in df_case.iterrows():
            raw_tk = str(cr.get(tid_c, "")).strip().upper()
            if not raw_tk or is_abnormal_case_db_key(raw_tk) or is_tool_history_db_key(raw_tk):
                continue
            phys_tk = map_case_db_key_to_physical_tid(raw_tk).upper()
            tname_v = str(cr.get(tname_c_col, "")).strip()
            hd = str(cr.get(down_c, "")).strip().upper() in ["TRUE", "1", "YES", "Y", "DOWN"]
            exp_st = str(cr.get(st_c, "")).strip() if st_c else ""
            upd_v = str(cr.get(upd_c, "")).strip()
            t_state_p, raw_no_prefix = extract_tool_state_and_record(cr.get(rec_c, ""), exp_st, hd)
            last_ln_txt = extract_case_last_line(raw_no_prefix)
            grouped_case_entries.setdefault(phys_tk, []).append({
                "raw_tk": raw_tk,
                "tname": tname_v,
                "state": t_state_p,
                "had_downtime": hd,
                "note": last_ln_txt,
                "updated_at": upd_v,
            })

        sev_order_ppt = {"DACT": 2, "PM": 1, "UP": 0}
        for phys_tk, entries in grouped_case_entries.items():
            worst_entry = max(entries, key=lambda e: (sev_order_ppt.get(e["state"], 0), e["updated_at"]))
            shared_st = worst_entry["state"]
            shared_hd = any(bool(e["had_downtime"]) for e in entries)
            if len(entries) == 1:
                agg_note = entries[0]["note"]
            else:
                # 若只有其中一個腔體有填寫紀錄則直接使用，若兩個腔體皆有填寫紀錄則一併呈現最後一行
                non_empty_entries = [e for e in entries if e["note"]]
                if len(non_empty_entries) == 1:
                    agg_note = non_empty_entries[0]["note"]
                else:
                    active_notes = []
                    for e in non_empty_entries:
                        nt_s = e["note"]
                        if phys_tk == "SE-003":
                            tn_u = e["tname"].upper()
                            if e["raw_tk"] == "SE-003-CU" or ("CU" in tn_u and "TI" not in tn_u):
                                if "cu" not in nt_s.lower():
                                    nt_s = f"[Cu] {nt_s}"
                            elif "TI" in tn_u:
                                if "ti" not in nt_s.lower() and "al" not in nt_s.lower():
                                    nt_s = f"[Ti/Al] {nt_s}"
                        if nt_s not in active_notes:
                            active_notes.append(nt_s)
                    agg_note = " / ".join(active_notes)
            case_down_map[phys_tk] = {"state": shared_st, "had_downtime": shared_hd, "note": agg_note}

    log_hold_map = build_log_hold_note_map(df_logs) if (df_logs is not None and not df_logs.empty) else {}

    wafer_col = next((c for c in df_route.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
    step_col = next((c for c in df_route.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
    shuttle_col = next((c for c in df_route.columns if "shuttle" in str(c).lower()), "Shuttle Name")
    owner_col = next((c for c in df_route.columns if "owner" in str(c).lower()), "Stage Owner")
    team_col = next((c for c in df_route.columns if "customer" in str(c).lower()), "Customer")
    fco_col = next((c for c in df_route.columns if "check out" in str(c).lower()), "Check out Time")
    desc_col = next((c for c in df_route.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
    tool_col = next((c for c in df_route.columns if "tool" in str(c).lower()), "Process Tool")
    mod_col = next((c for c in df_route.columns if "module" in str(c).lower()), "Module")
    hold_note_col = find_mother_record_col(df_route.columns) or "Hold Note"

    me_tools_upper = {tid.upper() for mod_k, tid, _ in CASE_CENTER_TOOLS if mod_k.upper() == "ME"} | {
        "SE-044", "MUTI-METER", "MULTIMETER"
    }

    def _is_me_station(row_obj, canon_tool_name):
        if str(row_obj.get(mod_col, "")).strip().upper() == "ME":
            return True
        return str(canon_tool_name).strip().upper() in me_tools_upper
    est_ship_col = find_est_ship_col(df_route.columns)
    tech_col = find_tech_col(df_route.columns)

    df_work = df_route.copy()
    df_work["_lot_n"] = df_work[wafer_col].apply(
        lambda w: int(re.search(r"lot(\d+)", str(w).lower()).group(1)) if re.search(r"lot(\d+)", str(w).lower()) else 999999
    )
    df_work = df_work.sort_values(by=["_lot_n", wafer_col])

    valid_shuttles = {}
    team_map_per_shuttle = {}
    ksr_wip_list = []
    this_week_shipped_list = []
    this_week_kickoff_list = []
    stalled_wafers_list = []
    overdue_wafers_list = []
    next_tool_watch = {}

    for wid, w_grp in df_work.groupby(wafer_col, sort=False):
        wid_s = str(wid).strip()
        if not wid_s:
            continue
        w_grp = w_grp.reset_index(drop=True)

        shuttle = extract_first_non_empty(w_grp, shuttle_col)
        if not shuttle:
            continue

        owner, team = "", ""
        step1_fco_raw = ""
        for _, r in w_grp.iterrows():
            if clean_step(r.get(step_col, "")) == "1":
                owner = str(r.get(owner_col, "")).strip()
                team = str(r.get(team_col, "")).strip()
                step1_fco_raw = str(r.get(fco_col, "")).strip()
                break
        if not owner:
            owner = extract_first_non_empty(w_grp, owner_col)
        if not team:
            team = extract_first_non_empty(w_grp, team_col)
        if not step1_fco_raw and not w_grp.empty:
            step1_fco_raw = str(w_grp.iloc[0].get(fco_col, "")).strip()

        kickoff_date_str = normalize_date_str(step1_fco_raw, allow_fallback_text=False)
        tech_raw = extract_wafer_tech(w_grp, tech_col)
        is_15 = is_tsv15_wafer(tech_raw, w_grp, step_col)
        tech_disp_label = _ppt_format_tech_label(tech_raw, is_15)
        denom = get_total_target_steps(tech_raw, w_grp, step_col)

        total_rows = len(w_grp)
        has_scrap, is_banked, wip_idx = False, False, total_rows
        for idx, r in w_grp.iterrows():
            if str(r.get(fco_col, "")).strip().upper() == "SCRP":
                has_scrap, wip_idx = True, idx
                break
        if not has_scrap:
            for idx, r in w_grp.iterrows():
                fv = str(r.get(fco_col, "")).strip().upper()
                if fv in ["", "NAN", "INPR", "HOLD", "BANK"]:
                    wip_idx = idx
                    if fv == "BANK":
                        is_banked = True
                    break

        if is_banked:
            continue

        is_shipped = (wip_idx == total_rows and not has_scrap)
        last_row = w_grp.iloc[-1]
        raw_est_val = str(last_row.get(est_ship_col, "")).strip() if est_ship_col else ""
        est_ship_str = normalize_date_str(raw_est_val, allow_fallback_text=True)

        actual_ship_dt = None
        for rev_i in range(total_rows - 1, -1, -1):
            dt_cand = _ppt_parse_dt(w_grp.iloc[rev_i].get(fco_col, ""))
            if dt_cand is not None:
                actual_ship_dt = dt_cand
                break

        # 判斷本週出貨 (比較基準日之後完成出貨)
        shipped_this_week = bool(is_shipped and actual_ship_dt is not None and actual_ship_dt > cutoff_dt)

        prev_step_str, is_new_ko = _ppt_reconstruct_prev_step(w_grp, df_logs, wid_s, step_col, fco_col, cutoff_dt)
        prev_num = _ppt_step_to_int(prev_step_str)

        # 判斷本週新下線 Kick-off
        ko_dt = _ppt_parse_dt(step1_fco_raw)
        if is_new_ko or (ko_dt is not None and ko_dt > cutoff_dt):
            this_week_kickoff_list.append({"wid": wid_s, "shuttle": shuttle, "tech": tech_disp_label})

        if is_shipped:
            if shuttle not in valid_shuttles:
                valid_shuttles[shuttle] = {"owner": owner, "teams": []}
                team_map_per_shuttle[shuttle] = {}
            if team not in team_map_per_shuttle[shuttle]:
                t_obj = {"team_name": team, "wafers": [], "shipped_cnt": 0}
                valid_shuttles[shuttle]["teams"].append(t_obj)
                team_map_per_shuttle[shuttle][team] = t_obj
            team_map_per_shuttle[shuttle][team]["shipped_cnt"] += 1

            if shipped_this_week:
                sub_steps_sh = [clean_step(x) for x in w_grp[step_col] if "." in clean_step(x)]
                is_15_eff_sh = is_15 and (len(sub_steps_sh) == 0)
                this_week_shipped_list.append({
                    "shuttle": shuttle,
                    "wid": wid_s,
                    "tech": tech_disp_label,
                    "prev_step": prev_step_str,
                    "curr_step": str(denom),
                    "delta": max(0, denom - prev_num),
                    "x_prev": _ppt_step_to_x_pos("1" if is_new_ko else prev_step_str, is_15_eff_sh),
                    "ship_mmdd": f"{actual_ship_dt.month}/{actual_ship_dt.day}" if actual_ship_dt else "",
                })
            continue

        # 在製中 (WIP) 或 Scrap 晶圓
        act_row = w_grp.iloc[wip_idx]
        curr_step_str = clean_step(act_row.get(step_col, "")) or str(wip_idx + 1)
        curr_num = _ppt_step_to_int(curr_step_str)
        fco_state = str(act_row.get(fco_col, "")).strip().upper()
        desc_s = str(act_row.get(desc_col, "")).strip()

        if fco_state == "SCRP":
            dot_rgb = (220, 53, 69)
            status_disp = f"SCRAPPED: {desc_s}"
        elif fco_state == "HOLD":
            dot_rgb = (255, 193, 7)
            status_disp = f"HOLD: {desc_s}"
        else:
            dot_rgb = (25, 135, 84)
            status_disp = f"INPR: {desc_s}"

        sub_steps_w = [clean_step(x) for x in w_grp[step_col] if "." in clean_step(x)]
        has_sub_route = len(sub_steps_w) > 0
        if "." in curr_step_str:
            parts = curr_step_str.split(".")
            cm_val = _ppt_step_to_int(parts[0])
            cs_val = _ppt_step_to_int(parts[1])
            sub_tot = sum(1 for s in w_grp[step_col] if str(s).strip().startswith(f"{cm_val}.")) or 24
            pct = min(int((cm_val / 92.0) * 100), 99)
            step_disp = f"{cm_val}/92 ({cs_val}/{sub_tot})"
        elif has_sub_route:
            pct = min(int((curr_num / 92.0) * 100), 99)
            step_disp = f"{curr_num}/92"
        else:
            pct = min(int((curr_num / float(denom)) * 100), 99)
            step_disp = f"{curr_num}/{denom}"

        is_due_soon = False
        is_overdue = False
        delay_days = 0
        if est_ship_str:
            est_dt_obj = _ppt_parse_dt(est_ship_str)
            if est_dt_obj:
                days_left_ppt = (est_dt_obj.date() - today_date).days
                if days_left_ppt < 0:
                    is_overdue = True
                    is_due_soon = True
                    delay_days = abs(days_left_ppt)
                elif days_left_ppt < 7:
                    is_due_soon = True

        delta_steps = max(0, curr_num - prev_num)
        hold_reason = str(act_row.get(hold_note_col, "")).strip()
        if not hold_reason:
            hold_reason = log_hold_map.get((wid_s.upper(), curr_step_str), "")

        # 超過一週未前進 (非本週新下線且步數前進為 0，且非報廢)
        if not has_scrap and not is_new_ko and delta_steps == 0:
            stalled_wafers_list.append({
                "wid": wid_s,
                "shuttle": shuttle,
                "step": curr_step_str,
                "reason": hold_reason if hold_reason else ("HOLD 待處理" if fco_state == "HOLD" else "原因自行填寫"),
                "has_reason": bool(hold_reason),
            })

        is_15_eff = is_15 and (not has_sub_route)
        curr_sec_name = _ppt_get_section_name(curr_step_str, is_15_eff)

        # 逾期未出貨清單 (預計出貨日早於今日且尚未出貨、非報廢)
        if not has_scrap and is_overdue:
            overdue_wafers_list.append({
                "wid": wid_s,
                "delay_days": delay_days,
                "section": curr_sec_name,
                "reason": hold_reason if hold_reason else ("HOLD 待處理" if fco_state == "HOLD" else "原因自行填寫"),
                "has_reason": bool(hold_reason),
                "new_ship_date": "自行填寫",
            })
        upcoming_flags_ppt = []

        # 擷取目前站點與下一站機台 (供 UP 機況列表)，並同步掃描同一製程 Section 內 (扣除量測站點與 SKIP) 之 DACT / PM 插旗與受影響 Wafer
        if not has_scrap:
            raw_curr_tool = _match_route_tool_to_canonical(act_row.get(tool_col, ""))
            curr_is_me = _is_me_station(act_row, raw_curr_tool)
            curr_tool_canon = "" if curr_is_me else raw_curr_tool

            next_tool_canon = ""
            for nxt_i in range(wip_idx + 1, total_rows):
                nxt_row = w_grp.iloc[nxt_i]
                cand_fco = str(nxt_row.get(fco_col, "")).strip().upper()
                if cand_fco == "SKIP":
                    continue
                nt = _match_route_tool_to_canonical(nxt_row.get(tool_col, ""))
                if not nt or _is_me_station(nxt_row, nt):
                    continue
                if nt != curr_tool_canon:
                    next_tool_canon = nt
                    break

            for watch_t, role_lbl in [(curr_tool_canon, "當站"), (next_tool_canon, "下一站")]:
                if not watch_t:
                    continue
                c_info = case_down_map.get(watch_t.upper(), {})
                st_code = c_info.get("state") or ("DACT" if c_info.get("had_downtime") else "UP")
                if watch_t not in next_tool_watch:
                    next_tool_watch[watch_t] = {
                        "tool": watch_t,
                        "state": st_code,
                        "note": c_info.get("note", ""),
                        "wafers": [],
                        "roles": set(),
                    }
                if wid_s not in next_tool_watch[watch_t]["wafers"]:
                    next_tool_watch[watch_t]["wafers"].append(wid_s)
                next_tool_watch[watch_t]["roles"].add(role_lbl)

            # 只要停機/保養機台 (DACT / PM) 位於目前有貨站點的同一個製程 Section 即插旗
            # 優先標示當站及同 Section 後續未過站點；若該機台僅位於同 Section 前段已過站點亦一併插旗
            seen_fl_tools_ppt = set()
            same_sec_indices_ppt = list(range(wip_idx, total_rows)) + list(range(wip_idx - 1, -1, -1))
            for look_i in same_sec_indices_ppt:
                r_look = w_grp.iloc[look_i]
                fco_look = str(r_look.get(fco_col, "")).strip().upper()
                if look_i != wip_idx and fco_look == "SKIP":
                    continue
                raw_look_step = clean_step(r_look.get(step_col, "")) or str(look_i + 1)
                if _ppt_get_section_name(raw_look_step, is_15_eff) != curr_sec_name:
                    continue
                canon_t = _match_route_tool_to_canonical(r_look.get(tool_col, ""))
                if not canon_t or _is_me_station(r_look, canon_t):
                    continue
                c_info_fl = case_down_map.get(canon_t.upper(), {})
                st_fl = c_info_fl.get("state") or ("DACT" if c_info_fl.get("had_downtime") else "UP")
                if st_fl in ("DACT", "PM") and canon_t.upper() not in seen_fl_tools_ppt:
                    seen_fl_tools_ppt.add(canon_t.upper())
                    upcoming_flags_ppt.append({
                        "tool_id": canon_t,
                        "tool_state": st_fl,
                        "flag_step": raw_look_step,
                        "flag_x_pos": _ppt_step_to_x_pos(raw_look_step, is_15_eff),
                        "section": curr_sec_name,
                    })
                    if look_i >= wip_idx:
                        if canon_t not in next_tool_watch:
                            next_tool_watch[canon_t] = {
                                "tool": canon_t,
                                "state": st_fl,
                                "note": c_info_fl.get("note", ""),
                                "wafers": [],
                                "roles": set(),
                            }
                        if wid_s not in next_tool_watch[canon_t]["wafers"]:
                            next_tool_watch[canon_t]["wafers"].append(wid_s)
                        next_tool_watch[canon_t]["roles"].add("同區間受影響")

        w_rec = {
            "wid": wid_s,
            "shuttle": shuttle,
            "tech": tech_disp_label,
            "kickoff_date": kickoff_date_str,
            "est_ship_date": est_ship_str,
            "step_disp": step_disp,
            "curr_step": curr_step_str,
            "curr_num": curr_num,
            "prev_step": prev_step_str,
            "prev_num": prev_num,
            "delta": delta_steps,
            "is_new_ko": is_new_ko,
            "status_disp": status_disp,
            "dot_rgb": dot_rgb,
            "pct": pct,
            "is_due_soon": is_due_soon,
            "is_overdue": is_overdue,
            "delay_days": delay_days,
            "is_hold": (fco_state == "HOLD"),
            "is_scrap": (fco_state == "SCRP"),
            "is_15": is_15_eff,
            "section": _ppt_get_section_name(curr_step_str, is_15_eff),
            "x_curr": _ppt_step_to_x_pos(curr_step_str, is_15_eff),
            "x_prev": _ppt_step_to_x_pos("1" if is_new_ko else prev_step_str, is_15_eff),
            "upcoming_flags": upcoming_flags_ppt,
        }

        if shuttle not in valid_shuttles:
            valid_shuttles[shuttle] = {"owner": owner, "teams": []}
            team_map_per_shuttle[shuttle] = {}
        elif not valid_shuttles[shuttle]["owner"] and owner:
            valid_shuttles[shuttle]["owner"] = owner

        if team not in team_map_per_shuttle[shuttle]:
            t_obj = {"team_name": team, "wafers": [], "shipped_cnt": 0}
            valid_shuttles[shuttle]["teams"].append(t_obj)
            team_map_per_shuttle[shuttle][team] = t_obj

        if not has_scrap:
            team_map_per_shuttle[shuttle][team]["wafers"].append(w_rec)
            ksr_wip_list.append(w_rec)

    prs = Presentation()
    _ppt_apply_default_jhenghei_theme(prs)
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # =====================================================================
    # Slide 1: CMOS Active Interposer Status (完全對齊 Overview 11 欄表格與下方雙欄重點摘要)
    # =====================================================================
    s1 = prs.slides.add_slide(blank_layout)
    _ppt_add_tsri_logo(s1)

    leg1 = s1.shapes.add_textbox(Inches(0.08), Inches(0.06), Inches(2.2), Inches(0.92))
    tf_l1 = leg1.text_frame
    tf_l1.margin_left = tf_l1.margin_top = 0
    for idx, (l_txt, l_col) in enumerate([
        ("綠: Normal Run", (0, 153, 68)),
        ("紫: Hold Wafer", (146, 39, 143)),
        ("紅: Super Hot Run", (220, 0, 0)),
    ]):
        p = tf_l1.paragraphs[0] if idx == 0 else tf_l1.add_paragraph()
        p.space_after = Pt(2)
        r = p.add_run()
        r.text = l_txt
        _ppt_set_run_font(r, font_size=11, bold=True, color=l_col)

    tb_t1 = s1.shapes.add_textbox(Inches(2.80), Inches(0.20), Inches(7.73), Inches(0.65))
    p_t1 = tb_t1.text_frame.paragraphs[0]
    p_t1.alignment = PP_ALIGN.CENTER
    r_t1 = p_t1.add_run()
    r_t1.text = "CMOS Active Interposer Status"
    _ppt_set_run_font(r_t1, font_size=28, bold=True, color=(192, 0, 0))

    # 整理 Slide 1 欲顯示的 Shuttle / Team / Wafers 階層結構
    s1_shuttle_blocks = []
    for sh_name, s_data in valid_shuttles.items():
        team_blocks = []
        for t_data in s_data["teams"]:
            w_list_t = t_data["wafers"]
            if not w_list_t:
                continue
            if only_leading_wafer:
                w_sorted = sorted(w_list_t, key=lambda x: x["curr_num"], reverse=True)
                chosen_w = [w_sorted[0]]
            else:
                chosen_w = w_list_t
            team_blocks.append({
                "team_name": t_data["team_name"],
                "shipped_cnt": t_data["shipped_cnt"],
                "wafers": chosen_w,
            })
        if team_blocks:
            s1_shuttle_blocks.append({
                "shuttle": sh_name,
                "owner": s_data["owner"],
                "teams": team_blocks,
                "row_count": sum(len(tb["wafers"]) for tb in team_blocks),
            })

    total_data_rows = sum(b["row_count"] for b in s1_shuttle_blocks)
    n_rows = 1 + max(total_data_rows, 1)
    n_cols = 11

    # 11 欄真實比例寬度 (總寬 13.14 吋，左右留白 0.10 吋)
    col_widths = [1.12, 0.68, 2.55, 0.56, 1.00, 1.15, 0.96, 0.96, 0.72, 2.22, 1.22]
    tbl_left = 0.10
    tbl_top = 1.10
    max_tbl_h = 3.15
    row_h = min(0.35, max(0.24, max_tbl_h / float(n_rows)))

    tbl_shape = s1.shapes.add_table(
        n_rows,
        n_cols,
        Inches(tbl_left),
        Inches(tbl_top),
        Inches(sum(col_widths)),
        Inches(row_h * n_rows),
    )
    table = tbl_shape.table

    tbl_pr = table._tbl.tblPr
    style_id_el = tbl_pr.find(qn("a:tableStyleId"))
    if style_id_el is not None:
        tbl_pr.remove(style_id_el)

    for c_i, w_in in enumerate(col_widths):
        table.columns[c_i].width = Inches(w_in)
    for r_i in range(n_rows):
        table.rows[r_i].height = Inches(row_h)

    headers_s1 = [
        "Shuttle Name",
        "Owner",
        "團隊",
        "已出貨",
        "ID (Wafer)",
        "Tech.",
        "下線日期",
        "預計出貨日",
        "Step",
        "Status",
        "進度條",
    ]
    for c_i, h_txt in enumerate(headers_s1):
        c_obj = table.cell(0, c_i)
        c_obj.fill.solid()
        c_obj.fill.fore_color.rgb = RGBColor(248, 249, 250)
        _ppt_set_cell_border(c_obj, "DEE2E6")
        h_align = PP_ALIGN.CENTER if c_i == 3 else PP_ALIGN.LEFT
        _ppt_set_cell_text(c_obj, h_txt, font_size=8.5, bold=True, color=(73, 80, 87), align=h_align)

    prog_col_left = tbl_left + sum(col_widths[:10])
    prog_col_w = col_widths[10]
    progress_bars_to_draw = []

    if not s1_shuttle_blocks:
        for cc in range(n_cols):
            table.cell(1, cc).fill.solid()
            table.cell(1, cc).fill.fore_color.rgb = RGBColor(255, 255, 255)
            _ppt_set_cell_border(table.cell(1, cc), "DEE2E6")
        table.cell(1, 0).merge(table.cell(1, n_cols - 1))
        _ppt_set_cell_text(table.cell(1, 0), "目前產線上無在製中 (INPR) 的晶圓", font_size=10, align=PP_ALIGN.CENTER)
    else:
        curr_r = 1
        for sh_blk in s1_shuttle_blocks:
            sh_span = sh_blk["row_count"]
            sh_start_r = curr_r

            for tb in sh_blk["teams"]:
                t_span = len(tb["wafers"])
                t_start_r = curr_r

                for w_rec in tb["wafers"]:
                    rr = curr_r
                    is_due = w_rec.get("is_due_soon", False)
                    is_ovd = w_rec.get("is_overdue", False)
                    is_hld = w_rec.get("is_hold", False)
                    row_bg = (255, 243, 205) if (is_due or is_ovd) else ((248, 215, 218) if is_hld else (255, 255, 255))
                    row_txt_col = (204, 0, 0) if is_ovd else (33, 37, 41)
                    is_row_bold = bool(is_due or is_ovd)

                    for cc in range(n_cols):
                        c_cell = table.cell(rr, cc)
                        c_cell.fill.solid()
                        if cc <= 3 or cc == 10:
                            c_cell.fill.fore_color.rgb = RGBColor(255, 255, 255)
                        else:
                            c_cell.fill.fore_color.rgb = RGBColor(*row_bg)
                        _ppt_set_cell_border(c_cell, "DEE2E6")

                    _ppt_set_cell_text(table.cell(rr, 4), w_rec["wid"], font_size=8.2, bold=is_row_bold, color=row_txt_col)
                    _ppt_set_cell_text(table.cell(rr, 5), w_rec["tech"], font_size=8.2, bold=is_row_bold, color=row_txt_col)
                    _ppt_set_cell_text(table.cell(rr, 6), w_rec["kickoff_date"], font_size=8.2, bold=is_row_bold, color=row_txt_col)
                    _ppt_set_cell_text(table.cell(rr, 7), w_rec["est_ship_date"], font_size=8.2, bold=is_row_bold, color=row_txt_col)
                    _ppt_set_cell_text(table.cell(rr, 8), w_rec["step_disp"], font_size=8.2, bold=is_row_bold, color=row_txt_col)
                    _ppt_set_status_cell(
                        table.cell(rr, 9),
                        w_rec["dot_rgb"],
                        w_rec["status_disp"],
                        bold=(is_row_bold or is_hld),
                        text_color=row_txt_col,
                    )
                    _ppt_set_cell_text(
                        table.cell(rr, 10),
                        f"{w_rec['pct']}%",
                        font_size=8.0,
                        bold=False,
                        color=(33, 37, 41),
                        align=PP_ALIGN.RIGHT,
                    )
                    progress_bars_to_draw.append((rr, w_rec["pct"]))
                    curr_r += 1

                if t_span > 1:
                    table.cell(t_start_r, 2).merge(table.cell(t_start_r + t_span - 1, 2))
                    table.cell(t_start_r, 3).merge(table.cell(t_start_r + t_span - 1, 3))

                _ppt_set_cell_text(table.cell(t_start_r, 2), tb["team_name"], font_size=8.2, align=PP_ALIGN.CENTER)
                _ppt_set_cell_text(
                    table.cell(t_start_r, 3),
                    str(tb["shipped_cnt"]),
                    font_size=8.5,
                    bold=True,
                    color=(13, 110, 253),
                    align=PP_ALIGN.CENTER,
                )

            if sh_span > 1:
                table.cell(sh_start_r, 0).merge(table.cell(sh_start_r + sh_span - 1, 0))
                table.cell(sh_start_r, 1).merge(table.cell(sh_start_r + sh_span - 1, 1))

            _ppt_set_cell_text(
                table.cell(sh_start_r, 0),
                sh_blk["shuttle"],
                font_size=8.5,
                bold=True,
                color=(13, 110, 253),
                align=PP_ALIGN.CENTER,
            )
            _ppt_set_cell_text(
                table.cell(sh_start_r, 1),
                sh_blk["owner"],
                font_size=8.5,
                align=PP_ALIGN.CENTER,
            )

    # 在「進度條」欄位疊加圓角向量進度條 (與網頁版 Wafer Overview 視覺一致且可自由編輯)
    bar_track_w = max(0.55, prog_col_w - 0.46)
    bar_track_h = min(0.12, row_h * 0.42)
    bar_x0 = prog_col_left + 0.06
    for rr_idx, pct_val in progress_bars_to_draw:
        row_center_y = tbl_top + (rr_idx + 0.5) * row_h
        bar_y0 = row_center_y - bar_track_h / 2.0

        bg_bar = s1.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(bar_x0),
            Inches(bar_y0),
            Inches(bar_track_w),
            Inches(bar_track_h),
        )
        bg_bar.adjustments[0] = 0.25
        bg_bar.fill.solid()
        bg_bar.fill.fore_color.rgb = RGBColor(233, 236, 239)
        bg_bar.line.fill.background()

        if pct_val > 0:
            fg_w = max(0.05, bar_track_w * (pct_val / 100.0))
            fg_bar = s1.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(bar_x0),
                Inches(bar_y0),
                Inches(fg_w),
                Inches(bar_track_h),
            )
            fg_bar.adjustments[0] = 0.25
            fg_bar.fill.solid()
            fg_bar.fill.fore_color.rgb = RGBColor(40, 167, 69)
            fg_bar.line.fill.background()

    # Slide 1 下方雙欄文字摘要區 (左欄: Ship / Kick-off / Next Week；右欄: 超過一週未前進)
    bottom_y_s1 = max(4.35, min(5.45, tbl_top + row_h * n_rows + 0.18))

    # 左下文字框 (Ship & Kick-off 僅列 Wafer ID，不列 Shuttle Name)
    tb_s1_left = s1.shapes.add_textbox(Inches(0.12), Inches(bottom_y_s1), Inches(5.45), Inches(7.35 - bottom_y_s1))
    tf_s1_l = tb_s1_left.text_frame
    tf_s1_l.word_wrap = True

    _ppt_add_bullet_header(tf_s1_l, True, "Ship:")
    ship_by_tech = {"TSV1.5": [], "TSV1.5 + TSV2.0": []}
    for sw in this_week_shipped_list:
        t_list_s = ship_by_tech.setdefault(sw["tech"], [])
        if sw["wid"] not in t_list_s:
            t_list_s.append(sw["wid"])
    for t_cat in ["TSV1.5", "TSV1.5 + TSV2.0"]:
        items_s = ship_by_tech.get(t_cat, [])
        val_s = "、".join(items_s) if items_s else "NA"
        _ppt_add_sub_line(tf_s1_l, f"{t_cat}  ➔  {val_s}", color=(0, 0, 0))
    for extra_t, extra_items in ship_by_tech.items():
        if extra_t not in ["TSV1.5", "TSV1.5 + TSV2.0"] and extra_items:
            _ppt_add_sub_line(tf_s1_l, f"{extra_t}  ➔  {'、'.join(extra_items)}", color=(0, 0, 0))

    _ppt_add_bullet_header(tf_s1_l, False, "Kick-off:")
    ko_by_tech = {}
    for kw in this_week_kickoff_list:
        t_list_k = ko_by_tech.setdefault(kw["tech"], [])
        if kw["wid"] not in t_list_k:
            t_list_k.append(kw["wid"])
    if ko_by_tech:
        for kt, k_items in ko_by_tech.items():
            _ppt_add_sub_line(tf_s1_l, f"{kt}  ➔  {'、'.join(k_items)}", color=(0, 0, 0))
    else:
        _ppt_add_sub_line(tf_s1_l, "TSV1.5 + TSV2.0  ➔  NA", color=(0, 0, 0))

    _ppt_add_bullet_header(tf_s1_l, False, "Next Week:")
    _ppt_add_sub_line(tf_s1_l, "自行填寫", color=(150, 150, 150))

    # 右下上方: 超過一週未前進
    max_stalled_show = 4 if len(overdue_wafers_list) >= 4 else 5
    stalled_show = stalled_wafers_list[:max_stalled_show]
    n_stalled_ln = max(1, len(stalled_show))
    stalled_f_sz = 12.0 if n_stalled_ln <= 3 else 10.8
    stalled_ln_h = 0.24 if n_stalled_ln <= 3 else 0.20
    stalled_box_h = 0.30 + n_stalled_ln * stalled_ln_h

    tb_s1_right = s1.shapes.add_textbox(Inches(5.75), Inches(bottom_y_s1), Inches(7.48), Inches(stalled_box_h))
    tf_s1_r = tb_s1_right.text_frame
    tf_s1_r.word_wrap = True
    _ppt_add_bullet_header(tf_s1_r, True, "超過一週未前進:")
    if stalled_show:
        for st_w in stalled_show:
            c_rgb = (146, 39, 143) if st_w["has_reason"] else (80, 80, 80)
            _ppt_add_sub_line(
                tf_s1_r,
                f"{st_w['wid']} (Step {st_w['step']}) — {st_w['reason']}",
                color=c_rgb,
                font_size=stalled_f_sz,
            )
    else:
        _ppt_add_sub_line(tf_s1_r, "NA", color=(150, 150, 150), font_size=stalled_f_sz)

    # 右下下方: 逾期未出貨&原因 標題 + 5 欄原生表格 (Wafer ID / Delay天數 / 目前Section / 原因 / 新出貨日期)
    ovd_hdr_y = bottom_y_s1 + stalled_box_h + 0.08
    tb_s1_ovd = s1.shapes.add_textbox(Inches(5.75), Inches(ovd_hdr_y), Inches(7.48), Inches(0.30))
    _ppt_add_bullet_header(tb_s1_ovd.text_frame, True, "逾期未出貨&原因:")

    ovd_tbl_y = ovd_hdr_y + 0.32
    avail_ovd_h = max(0.50, 7.36 - ovd_tbl_y)
    ovd_show = overdue_wafers_list[:8]
    n_ovd_r = 1 + max(len(ovd_show), 1)
    ovd_col_ws = [1.16, 0.92, 1.70, 2.45, 1.25]
    n_ovd_c = len(ovd_col_ws)
    ovd_r_h = min(0.28, max(0.19, avail_ovd_h / float(n_ovd_r)))
    ovd_f_sz = 8.5 if n_ovd_r <= 6 else 7.8

    ovd_t_sh = s1.shapes.add_table(
        n_ovd_r,
        n_ovd_c,
        Inches(5.75),
        Inches(ovd_tbl_y),
        Inches(sum(ovd_col_ws)),
        Inches(ovd_r_h * n_ovd_r),
    )
    ovd_tbl = ovd_t_sh.table
    ovd_pr = ovd_tbl._tbl.tblPr
    ovd_st_el = ovd_pr.find(qn("a:tableStyleId"))
    if ovd_st_el is not None:
        ovd_pr.remove(ovd_st_el)

    for ci, cw in enumerate(ovd_col_ws):
        ovd_tbl.columns[ci].width = Inches(cw)
    for ri in range(n_ovd_r):
        ovd_tbl.rows[ri].height = Inches(ovd_r_h)

    ovd_headers = ["Wafer ID", "Delay天數", "目前Section", "原因", "新出貨日期"]
    for ci, h_str in enumerate(ovd_headers):
        hc = ovd_tbl.cell(0, ci)
        hc.fill.solid()
        hc.fill.fore_color.rgb = RGBColor(242, 244, 246)
        _ppt_set_cell_border(hc, "495057", border_width="9525")
        _ppt_set_cell_text(hc, h_str, font_size=8.5, bold=True, color=(52, 58, 64), align=PP_ALIGN.CENTER)

    if not ovd_show:
        for ci in range(n_ovd_c):
            ec = ovd_tbl.cell(1, ci)
            ec.fill.solid()
            ec.fill.fore_color.rgb = RGBColor(255, 255, 255)
            _ppt_set_cell_border(ec, "495057", border_width="9525")
        ovd_tbl.cell(1, 0).merge(ovd_tbl.cell(1, n_ovd_c - 1))
        _ppt_set_cell_text(ovd_tbl.cell(1, 0), "NA", font_size=8.5, color=(150, 150, 150), align=PP_ALIGN.CENTER)
    else:
        for ri_d, ov_w in enumerate(ovd_show, start=1):
            reason_col = (146, 39, 143) if ov_w["has_reason"] else (150, 150, 150)
            ovd_cells_spec = [
                (ov_w["wid"], True, (204, 0, 0), PP_ALIGN.CENTER),
                (f"{ov_w['delay_days']} 天", True, (204, 0, 0), PP_ALIGN.CENTER),
                (ov_w["section"], False, (33, 37, 41), PP_ALIGN.CENTER),
                (ov_w["reason"], False, reason_col, PP_ALIGN.LEFT),
                (ov_w["new_ship_date"], False, (150, 150, 150), PP_ALIGN.CENTER),
            ]
            for ci, (c_txt, c_bold, c_col, c_aln) in enumerate(ovd_cells_spec):
                dc = ovd_tbl.cell(ri_d, ci)
                dc.fill.solid()
                dc.fill.fore_color.rgb = RGBColor(255, 255, 255)
                _ppt_set_cell_border(dc, "495057", border_width="9525")
                _ppt_set_cell_text(dc, c_txt, font_size=ovd_f_sz, bold=c_bold, color=c_col, align=c_aln)

    # =====================================================================
    # Slide 2: Wafer in Process by Stage (智慧防重疊推進軌跡 + 下方雙欄原生表格)
    # =====================================================================
    s2 = prs.slides.add_slide(blank_layout)
    _ppt_add_tsri_logo(s2)

    leg2 = s2.shapes.add_textbox(Inches(0.08), Inches(0.04), Inches(3.3), Inches(1.00))
    tf_l2 = leg2.text_frame
    tf_l2.margin_left = tf_l2.margin_top = 0
    for idx, (l_txt, l_col) in enumerate([
        ("綠: Normal Run", (0, 153, 68)),
        ("紫: Hold Wafer", (146, 39, 143)),
        ("藍: Action Wafer", (0, 0, 238)),
        ("紅: DACT Tool & Impact區間 or 報廢", (220, 0, 0)),
    ]):
        p = tf_l2.paragraphs[0] if idx == 0 else tf_l2.add_paragraph()
        p.space_after = Pt(1.5)
        r = p.add_run()
        r.text = l_txt
        _ppt_set_run_font(r, font_size=10, bold=True, color=l_col)

    tb_t2 = s2.shapes.add_textbox(Inches(2.80), Inches(0.20), Inches(7.73), Inches(0.65))
    p_t2 = tb_t2.text_frame.paragraphs[0]
    p_t2.alignment = PP_ALIGN.CENTER
    r_t2 = p_t2.add_run()
    r_t2.text = "Wafer in Process by Stage"
    _ppt_set_run_font(r_t2, font_size=28, bold=True, color=(192, 0, 0))

    div2 = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.0), Inches(1.04), Inches(13.333), Inches(1.04))
    div2.line.color.rgb = RGBColor(184, 134, 11)
    div2.line.width = Pt(2.8)

    c_left = 0.40
    c_right = 12.42
    c_span = c_right - c_left
    ship_bar_x = c_right + 0.13

    def to_in_x(vx):
        return c_left + (vx / 100.0) * c_span

    sections_meta = [
        ("Frontside Process", _PPT_S_POS["fs_s"], _PPT_S_POS["w2w_s"]),
        ("W2W Bonding & Grinding", _PPT_S_POS["w2w_s"], _PPT_S_POS["etch_s"]),
        ("TSV Etch Process", _PPT_S_POS["etch_s"], _PPT_S_POS["ecp_s"]),
        ("TSV Cu ECP Process", _PPT_S_POS["ecp_s"], _PPT_S_POS["tpad_s"]),
        ("T-Pad Process", _PPT_S_POS["tpad_s"], _PPT_S_POS["bump_s"]),
        ("Bump Process", _PPT_S_POS["bump_s"], _PPT_S_POS["dice_s"]),
        ("Dicing Process", _PPT_S_POS["dice_s"], _PPT_S_POS["end"]),
    ]

    any_10 = any(not w.get("is_15", True) for w in ksr_wip_list)
    any_15 = any(w.get("is_15", True) for w in ksr_wip_list) or (not ksr_wip_list)
    if any_15 and not any_10:
        b_ticks = [("1", 0.0), ("19", 12.5), ("37", 32.0), ("62", 48.5), ("69", 61.5), ("93", 76.0), ("107", 88.5), ("116", 100.0)]
    elif any_10 and not any_15:
        b_ticks = [("1", 0.0), ("19", 12.5), ("37", 32.0), ("62", 48.5), ("68", 61.5), ("69", 76.0), ("83", 88.5), ("92", 100.0)]
    else:
        b_ticks = [("1", 0.0), ("19", 12.5), ("37", 32.0), ("62", 48.5), ("69", 61.5), ("69/93", 76.0), ("83/107", 88.5), ("92/116", 100.0)]

    step_groups = {}
    for w in ksr_wip_list:
        k = (w["curr_step"], w["section"])
        if k not in step_groups:
            step_groups[k] = {"step": w["curr_step"], "section": w["section"], "x_pos": w["x_curr"], "items": []}
        step_groups[k]["items"].append(w)

    sorted_bars = sorted(step_groups.values(), key=lambda g: g["x_pos"])
    for b in sorted_bars:
        b["draw_x"] = to_in_x(b["x_pos"])
    for idx_b in range(1, len(sorted_bars)):
        if sorted_bars[idx_b]["draw_x"] - sorted_bars[idx_b - 1]["draw_x"] < 0.18:
            sorted_bars[idx_b]["draw_x"] = sorted_bars[idx_b - 1]["draw_x"] + 0.18

    step_draw_x_map = {b["step"]: b["draw_x"] for b in sorted_bars}
    step_sec_draw_x_map = {(b["step"], b["section"]): b["draw_x"] for b in sorted_bars}

    # 彙整線上 WIP 晶圓同製程 Section 內 (扣除量測站點) DACT / PM 機台插旗點與防重疊分層
    ppt_flag_map = {}
    for w in ksr_wip_list:
        for fl in w.get("upcoming_flags", []):
            fl_sec = fl.get("section") or w.get("section", "")
            fk = (fl["flag_step"], fl_sec, fl["tool_id"], fl["tool_state"])
            if fk not in ppt_flag_map:
                fx_in = step_sec_draw_x_map.get(
                    (fl["flag_step"], fl_sec),
                    step_draw_x_map.get(fl["flag_step"], to_in_x(fl["flag_x_pos"])),
                )
                ppt_flag_map[fk] = {
                    "step": fl["flag_step"],
                    "section": fl_sec,
                    "tool_id": fl["tool_id"],
                    "state": fl["tool_state"],
                    "draw_x": fx_in,
                    "wafers": [],
                }
            if w["wid"] not in ppt_flag_map[fk]["wafers"]:
                ppt_flag_map[fk]["wafers"].append(w["wid"])

    ppt_sorted_flags = sorted(
        ppt_flag_map.values(),
        key=lambda x: (x["draw_x"], 0 if x["state"] == "DACT" else 1),
    )
    flag_tier_last_x = [-99.0, -99.0, -99.0]
    max_ppt_flag_tier = -1
    for fl_obj in ppt_sorted_flags:
        lbl_s = f"{fl_obj['state']} {fl_obj['tool_id']}"
        fl_obj["label"] = lbl_s
        box_w_in = max(0.88, len(lbl_s) * 0.082 + 0.16)
        fl_obj["box_w"] = box_w_in
        assigned_t = 0
        for t_i in range(3):
            if (fl_obj["draw_x"] - box_w_in / 2.0) - flag_tier_last_x[t_i] >= 0.08:
                assigned_t = t_i
                flag_tier_last_x[t_i] = fl_obj["draw_x"] + box_w_in / 2.0
                break
        else:
            assigned_t = 0
            flag_tier_last_x[0] = fl_obj["draw_x"] + box_w_in / 2.0
        fl_obj["tier"] = assigned_t
        if assigned_t > max_ppt_flag_tier:
            max_ppt_flag_tier = assigned_t

    if max_ppt_flag_tier >= 0:
        flag_badge_h = 0.20 if max_ppt_flag_tier == 0 else 0.18
        flag_tier_step = 0.21 if max_ppt_flag_tier == 0 else 0.195
        flag_area_bot = 1.09 + (max_ppt_flag_tier + 1) * flag_tier_step
        vline_top_y = flag_area_bot + 0.03
        sec_y = flag_area_bot + 0.29
        first_lane_y = sec_y + 0.28
        axis_y = 3.98
    else:
        flag_badge_h = 0.20
        flag_tier_step = 0.21
        vline_top_y = 1.18
        sec_y = 1.44
        first_lane_y = 1.74
        axis_y = 3.96

    # 先進行前後週比較軌跡之「水平區間防碰撞分層 (Interval Lane Packing)」，以動態計算長條圖安全高度
    prog_tracks = {}
    for w in ksr_wip_list:
        if w.get("delta", 0) > 0 or w.get("is_new_ko"):
            tk = ("WIP", w["prev_step"] if not w["is_new_ko"] else "New", w["curr_step"])
            if tk not in prog_tracks:
                prog_tracks[tk] = {
                    "x1": to_in_x(w["x_prev"]),
                    "x2": step_draw_x_map.get(w["curr_step"], to_in_x(w["x_curr"])),
                    "p_lbl": "Kick-off" if w["is_new_ko"] else f"S{w['prev_step']}",
                    "c_lbl": f"S{w['curr_step']}",
                    "wids": [],
                    "is_ship": False,
                }
            if w["wid"] not in prog_tracks[tk]["wids"]:
                prog_tracks[tk]["wids"].append(w["wid"])

    for sw in this_week_shipped_list:
        tk = ("SHIP", sw["prev_step"], "Ship")
        if tk not in prog_tracks:
            prog_tracks[tk] = {
                "x1": to_in_x(sw["x_prev"]),
                "x2": ship_bar_x,
                "p_lbl": f"S{sw['prev_step']}",
                "c_lbl": "Ship",
                "wids": [],
                "is_ship": True,
            }
        if sw["wid"] not in prog_tracks[tk]["wids"]:
            prog_tracks[tk]["wids"].append(sw["wid"])

    track_list = list(prog_tracks.values())
    for tr in track_list:
        wids_join = "/".join(tr["wids"][:2]) + (".." if len(tr["wids"]) > 2 else "")
        lbl_t = f"{wids_join}: {tr['p_lbl']} ➔ {tr['c_lbl']}"
        tr["lbl_t"] = lbl_t

        x1_d = tr["x1"]
        x2_d = tr["x2"]
        if x2_d - x1_d < 0.24:
            x1_d = max(c_left, x2_d - 0.24)
            if x2_d - x1_d < 0.24:
                x2_d = x1_d + 0.24
        tr["x1_draw"] = x1_d
        tr["x2_draw"] = x2_d

        est_w = max(1.10, len(lbl_t) * 0.072 + 0.18)
        mid_x = (x1_d + x2_d) / 2.0
        lbl_l = max(0.12, min(13.20 - est_w, mid_x - est_w / 2.0))
        tr["lbl_l"] = lbl_l
        tr["lbl_w"] = est_w
        tr["occ_l"] = min(x1_d - 0.06, lbl_l)
        tr["occ_r"] = max(x2_d + 0.06, lbl_l + est_w)

    track_list.sort(key=lambda t: (round(t["x1_draw"], 1), -(t["x2_draw"] - t["x1_draw"])))
    packed_lanes = []
    for tr in track_list:
        placed_lane = None
        for l_idx, ivs in enumerate(packed_lanes):
            if all(tr["occ_r"] + 0.14 < iv_l or tr["occ_l"] - 0.14 > iv_r for iv_l, iv_r in ivs):
                placed_lane = l_idx
                ivs.append((tr["occ_l"], tr["occ_r"]))
                break
        if placed_lane is None:
            placed_lane = len(packed_lanes)
            packed_lanes.append([(tr["occ_l"], tr["occ_r"])])
        tr["lane"] = placed_lane

    num_lanes = len(packed_lanes)
    lane_step = (0.24 if max_ppt_flag_tier >= 0 else 0.26) if num_lanes <= 4 else max(0.18, 0.82 / float(num_lanes - 1))
    lowest_lane_y = (first_lane_y + (num_lanes - 1) * lane_step) if num_lanes > 0 else (sec_y + 0.12)

    active_xs = [b["draw_x"] for b in sorted_bars]
    if this_week_shipped_list:
        active_xs.append(ship_bar_x)

    for b_lbl, b_vx in b_ticks:
        bx = to_in_x(b_vx)
        vline = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bx), Inches(vline_top_y), Inches(bx), Inches(4.36))
        vline.line.color.rgb = RGBColor(216, 220, 224)
        vline.line.width = Pt(1.2)
        vline.line.dash_style = MSO_LINE_DASH_STYLE.DASH

        if all(abs(bx - ax) > 0.25 for ax in active_xs):
            tick_b = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bx), Inches(axis_y - 0.06), Inches(bx), Inches(axis_y + 0.06))
            tick_b.line.color.rgb = RGBColor(150, 150, 150)
            tick_b.line.width = Pt(1.1)

            tb_b = s2.shapes.add_textbox(Inches(bx - 0.25), Inches(axis_y + 0.06), Inches(0.50), Inches(0.24))
            pb = tb_b.text_frame.paragraphs[0]
            pb.alignment = PP_ALIGN.CENTER
            rb = pb.add_run()
            rb.text = b_lbl
            _ppt_set_run_font(rb, font_size=9.5, bold=False, color=(150, 150, 150))

    # 先繪製 5 站內 DACT (淺紅色實線) / PM (黃色實線) 垂直旗桿線 (位於文字與長條下方，不遮擋數據)
    for fl_obj in ppt_sorted_flags:
        fx_in = fl_obj["draw_x"]
        is_dact_f = (fl_obj["state"] == "DACT")
        pole_rgb = (255, 135, 135) if is_dact_f else (252, 196, 25)
        b_top_y = 1.09 + fl_obj["tier"] * flag_tier_step
        f_pole = s2.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            Inches(fx_in),
            Inches(b_top_y + flag_badge_h),
            Inches(fx_in),
            Inches(axis_y),
        )
        f_pole.line.color.rgb = RGBColor(*pole_rgb)
        f_pole.line.width = Pt(2.2)

    for sec_name, sv1, sv2 in sections_meta:
        sx1 = to_in_x(sv1) + 0.05
        sx2 = to_in_x(sv2) - 0.05
        sline = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(sx1), Inches(sec_y), Inches(sx2), Inches(sec_y))
        sline.line.color.rgb = RGBColor(102, 102, 102)
        sline.line.width = Pt(1.3)
        _ppt_add_arrow_ends(sline.line, head=True, tail=True)

        tb_sec = s2.shapes.add_textbox(Inches(sx1), Inches(sec_y - 0.27), Inches(sx2 - sx1), Inches(0.24))
        ps = tb_sec.text_frame.paragraphs[0]
        ps.alignment = PP_ALIGN.CENTER
        rs = ps.add_run()
        rs.text = sec_name
        _ppt_set_run_font(rs, font_size=10.5, bold=False, color=(110, 110, 110))

    x_axis = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(c_left - 0.16), Inches(axis_y), Inches(c_right + 0.26), Inches(axis_y))
    x_axis.line.color.rgb = RGBColor(0, 0, 0)
    x_axis.line.width = Pt(1.8)
    _ppt_add_arrow_ends(x_axis.line, head=False, tail=True)

    for lbl_txt, dy in [("片數", -0.28), ("Step", 0.05)]:
        tb_ax = s2.shapes.add_textbox(Inches(c_right + 0.28), Inches(axis_y + dy), Inches(0.60), Inches(0.25))
        r_ax = tb_ax.text_frame.paragraphs[0].add_run()
        r_ax.text = lbl_txt
        _ppt_set_run_font(r_ax, font_size=10.5, bold=True, color=(0, 0, 0))

    # 繪製 5 站內 DACT / PM 旗座圓點與頂部膠囊標籤 (與系統 KSR 圖視覺一致)
    for fl_obj in ppt_sorted_flags:
        fx_in = fl_obj["draw_x"]
        is_dact_f = (fl_obj["state"] == "DACT")
        stroke_rgb = (250, 82, 82) if is_dact_f else (245, 159, 0)
        fill_rgb = (255, 227, 227) if is_dact_f else (255, 243, 191)
        txt_rgb = (201, 42, 42) if is_dact_f else (176, 121, 0)
        b_top_y = 1.09 + fl_obj["tier"] * flag_tier_step
        bw_in = fl_obj["box_w"]

        f_dot = s2.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(fx_in - 0.036),
            Inches(axis_y - 0.036),
            Inches(0.072),
            Inches(0.072),
        )
        f_dot.fill.solid()
        f_dot.fill.fore_color.rgb = RGBColor(*stroke_rgb)
        f_dot.line.fill.background()

        f_badge = s2.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(max(0.08, min(13.25 - bw_in, fx_in - bw_in / 2.0))),
            Inches(b_top_y),
            Inches(bw_in),
            Inches(flag_badge_h),
        )
        f_badge.adjustments[0] = 0.25
        f_badge.fill.solid()
        f_badge.fill.fore_color.rgb = RGBColor(*fill_rgb)
        f_badge.line.color.rgb = RGBColor(*stroke_rgb)
        f_badge.line.width = Pt(1.0)
        f_badge.text_frame.word_wrap = False
        f_badge.text_frame.margin_left = f_badge.text_frame.margin_right = 0
        f_badge.text_frame.margin_top = f_badge.text_frame.margin_bottom = 0
        f_badge.vertical_anchor = MSO_ANCHOR.MIDDLE
        pf_b = f_badge.text_frame.paragraphs[0]
        pf_b.alignment = PP_ALIGN.CENTER
        rf_b = pf_b.add_run()
        rf_b.text = fl_obj["label"]
        _ppt_set_run_font(rf_b, font_size=8.2, bold=True, color=txt_rgb)

    max_bar_cnt = max([len(b["items"]) for b in sorted_bars] + [len(this_week_shipped_list), 4])
    avail_bar_h = max(0.75, min(1.38, (axis_y - 0.24) - (lowest_lane_y + 0.12)))
    unit_bar_h = avail_bar_h / float(max_bar_cnt)
    bar_w_in = 0.12
    last_lbl_x = -99.0

    for b in sorted_bars:
        bx = b["draw_x"]
        items = b["items"]
        normal_cnt = sum(1 for it in items if not it.get("is_hold"))
        hold_cnt = sum(1 for it in items if it.get("is_hold"))

        curr_by = axis_y
        for cnt_seg, rgb_seg in [(normal_cnt, (0, 153, 68)), (hold_cnt, (146, 39, 143))]:
            if cnt_seg <= 0:
                continue
            sh_h = cnt_seg * unit_bar_h
            rect = s2.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(bx - bar_w_in / 2.0),
                Inches(curr_by - sh_h),
                Inches(bar_w_in),
                Inches(sh_h),
            )
            rect.fill.solid()
            rect.fill.fore_color.rgb = RGBColor(*rgb_seg)
            rect.line.color.rgb = RGBColor(0, 0, 0)
            rect.line.width = Pt(1.0)
            curr_by -= sh_h

        tb_cnt = s2.shapes.add_textbox(Inches(bx - 0.20), Inches(curr_by - 0.24), Inches(0.40), Inches(0.23))
        pc = tb_cnt.text_frame.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        rc = pc.add_run()
        rc.text = str(len(items))
        _ppt_set_run_font(rc, font_size=10.5, bold=True, color=(0, 0, 0))

        tier_dy = 0.06 if (bx - last_lbl_x >= 0.28) else 0.25
        if tier_dy == 0.06:
            last_lbl_x = bx
            tick = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bx), Inches(axis_y), Inches(bx), Inches(axis_y + 0.06))
            tick.line.color.rgb = RGBColor(0, 0, 0)
            tick.line.width = Pt(1.3)
        else:
            tick = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bx), Inches(axis_y), Inches(bx), Inches(axis_y + 0.22))
            tick.line.color.rgb = RGBColor(85, 85, 85)
            tick.line.width = Pt(1.0)
            dot_t = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(bx - 0.02), Inches(axis_y + 0.21), Inches(0.04), Inches(0.04))
            dot_t.fill.solid()
            dot_t.fill.fore_color.rgb = RGBColor(85, 85, 85)
            dot_t.line.fill.background()

        lbl_step_s = f"T{b['step'].split('.')[1]}" if "." in str(b["step"]) else str(b["step"])
        tb_st = s2.shapes.add_textbox(Inches(bx - 0.24), Inches(axis_y + tier_dy), Inches(0.48), Inches(0.23))
        pst = tb_st.text_frame.paragraphs[0]
        pst.alignment = PP_ALIGN.CENTER
        rst = pst.add_run()
        rst.text = lbl_step_s
        _ppt_set_run_font(rst, font_size=9.5, bold=True, color=(0, 0, 0))

    # 若本週有完成出貨晶圓，於數線最右端 (Step 116 右側) 畫出藍色長條圖
    if this_week_shipped_list:
        sh_cnt = len(this_week_shipped_list)
        sh_bar_h = sh_cnt * unit_bar_h
        sh_rect = s2.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(ship_bar_x - bar_w_in / 2.0),
            Inches(axis_y - sh_bar_h),
            Inches(bar_w_in),
            Inches(sh_bar_h),
        )
        sh_rect.fill.solid()
        sh_rect.fill.fore_color.rgb = RGBColor(0, 0, 238)
        sh_rect.line.color.rgb = RGBColor(0, 0, 0)
        sh_rect.line.width = Pt(1.0)

        tb_sh_c = s2.shapes.add_textbox(Inches(ship_bar_x - 0.24), Inches(axis_y - sh_bar_h - 0.24), Inches(0.48), Inches(0.23))
        psc = tb_sh_c.text_frame.paragraphs[0]
        psc.alignment = PP_ALIGN.CENTER
        rsc = psc.add_run()
        rsc.text = str(sh_cnt)
        _ppt_set_run_font(rsc, font_size=10.5, bold=True, color=(0, 0, 238))

        tb_sh_l = s2.shapes.add_textbox(Inches(ship_bar_x - 0.35), Inches(axis_y + 0.23), Inches(0.70), Inches(0.23))
        psl = tb_sh_l.text_frame.paragraphs[0]
        psl.alignment = PP_ALIGN.CENTER
        rsl = psl.add_run()
        rsl.text = "Ship"
        _ppt_set_run_font(rsl, font_size=9.5, bold=True, color=(0, 0, 238))

    # 依防碰撞分層結果繪製所有前後週推進軌跡箭頭 (絕不重疊)
    lbl_font_pt = 8.0 if num_lanes <= 4 else 7.2
    for tr in track_list:
        lane_y = first_lane_y + tr["lane"] * lane_step
        x1_in = tr["x1_draw"]
        x2_in = tr["x2_draw"]
        tr_rgb = (0, 0, 238) if tr["is_ship"] else (13, 110, 253)

        dot = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x1_in - 0.038), Inches(lane_y - 0.038), Inches(0.076), Inches(0.076))
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor(255, 255, 255)
        dot.line.color.rgb = RGBColor(*tr_rgb)
        dot.line.width = Pt(1.2)

        arr = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1_in + 0.042), Inches(lane_y), Inches(x2_in), Inches(lane_y))
        arr.line.color.rgb = RGBColor(*tr_rgb)
        arr.line.width = Pt(1.5)
        if tr["is_ship"]:
            arr.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        _ppt_add_arrow_ends(arr.line, head=False, tail=True)

        tb_tr = s2.shapes.add_textbox(Inches(tr["lbl_l"]), Inches(lane_y - 0.19), Inches(tr["lbl_w"]), Inches(0.18))
        tb_tr.text_frame.margin_left = tb_tr.text_frame.margin_right = 0
        tb_tr.text_frame.margin_top = tb_tr.text_frame.margin_bottom = 0
        tb_tr.text_frame.word_wrap = False
        ptr = tb_tr.text_frame.paragraphs[0]
        ptr.alignment = PP_ALIGN.CENTER
        rtr = ptr.add_run()
        rtr.text = tr["lbl_t"]
        _ppt_set_run_font(rtr, font_size=lbl_font_pt, bold=True, color=tr_rgb)

    # Slide 2 下方雙欄原生表格區 (左表: Processed Wafer；右表: 下週需注意機況，標題全置中)
    hdr_y_s2 = 4.44
    tbl_y_s2 = 4.76
    avail_tbl_h_s2 = 2.56

    def _build_s2_summary_table(left_in, col_ws, headers_list, data_rows):
        n_r = 1 + max(len(data_rows), 1)
        n_c = len(col_ws)
        r_h = min(0.28, max(0.19, avail_tbl_h_s2 / float(n_r)))
        f_sz = 8.5 if n_r <= 9 else 7.8

        t_sh = s2.shapes.add_table(
            n_r,
            n_c,
            Inches(left_in),
            Inches(tbl_y_s2),
            Inches(sum(col_ws)),
            Inches(r_h * n_r),
        )
        tbl_obj = t_sh.table
        t_pr = tbl_obj._tbl.tblPr
        st_el = t_pr.find(qn("a:tableStyleId"))
        if st_el is not None:
            t_pr.remove(st_el)

        for ci, cw in enumerate(col_ws):
            tbl_obj.columns[ci].width = Inches(cw)
        for ri in range(n_r):
            tbl_obj.rows[ri].height = Inches(r_h)

        for ci, h_str in enumerate(headers_list):
            hc = tbl_obj.cell(0, ci)
            hc.fill.solid()
            hc.fill.fore_color.rgb = RGBColor(242, 244, 246)
            _ppt_set_cell_border(hc, "495057", border_width="9525")
            _ppt_set_cell_text(hc, h_str, font_size=8.5, bold=True, color=(52, 58, 64), align=PP_ALIGN.CENTER)

        if not data_rows:
            for ci in range(n_c):
                ec = tbl_obj.cell(1, ci)
                ec.fill.solid()
                ec.fill.fore_color.rgb = RGBColor(255, 255, 255)
                _ppt_set_cell_border(ec, "495057", border_width="9525")
            tbl_obj.cell(1, 0).merge(tbl_obj.cell(1, n_c - 1))
            _ppt_set_cell_text(tbl_obj.cell(1, 0), "NA", font_size=9.0, color=(150, 150, 150), align=PP_ALIGN.CENTER)
        else:
            for ri_d, row_spec in enumerate(data_rows, start=1):
                row_bg = row_spec.get("bg", (255, 255, 255))
                cells_info = row_spec["cells"]
                for ci, c_inf in enumerate(cells_info):
                    dc = tbl_obj.cell(ri_d, ci)
                    dc.fill.solid()
                    dc.fill.fore_color.rgb = RGBColor(*row_bg)
                    _ppt_set_cell_border(dc, "495057", border_width="9525")
                    _ppt_set_cell_text(
                        dc,
                        c_inf["text"],
                        font_size=f_sz,
                        bold=c_inf.get("bold", False),
                        color=c_inf.get("color", (33, 37, 41)),
                        align=c_inf.get("align", PP_ALIGN.LEFT),
                    )

    # 左下: Processed Wafer 標題 + 3 欄原生表格 (標題皆置中，Wafer ID 與前進步數置中)
    tb_s2_lh = s2.shapes.add_textbox(Inches(0.16), Inches(hdr_y_s2), Inches(6.25), Inches(0.30))
    _ppt_add_bullet_header(tb_s2_lh.text_frame, True, "Processed Wafer:", font_size=13.0)

    proc_table_rows = []
    for w in ksr_wip_list:
        if w.get("is_new_ko"):
            proc_table_rows.append({
                "bg": (255, 255, 255),
                "cells": [
                    {"text": w["wid"], "bold": True, "align": PP_ALIGN.CENTER},
                    {"text": f"+{w['curr_num']} 步 (New Kick-off)", "align": PP_ALIGN.CENTER},
                    {"text": w["section"], "align": PP_ALIGN.LEFT},
                ],
            })
        elif w.get("delta", 0) > 0:
            proc_table_rows.append({
                "bg": (255, 255, 255),
                "cells": [
                    {"text": w["wid"], "bold": True, "align": PP_ALIGN.CENTER},
                    {"text": f"+{w['delta']} 步 (Step {w['prev_step']} ➔ {w['curr_step']})", "align": PP_ALIGN.CENTER},
                    {"text": w["section"], "align": PP_ALIGN.LEFT},
                ],
            })
    for sw in this_week_shipped_list:
        proc_table_rows.append({
            "bg": (240, 247, 255),
            "cells": [
                {"text": sw["wid"], "bold": True, "color": (13, 110, 253), "align": PP_ALIGN.CENTER},
                {"text": f"+{sw['delta']} 步 (Step {sw['prev_step']} ➔ Done)", "align": PP_ALIGN.CENTER, "color": (13, 110, 253)},
                {"text": f"Shipped ({sw['ship_mmdd']})", "bold": True, "color": (13, 110, 253), "align": PP_ALIGN.LEFT},
            ],
        })

    _build_s2_summary_table(
        0.16,
        [1.32, 2.53, 2.40],
        ["Wafer ID", "前進步數", "目前 Section"],
        proc_table_rows[:12],
    )

    # 右下: 下週需注意機況 標題 + 3 欄原生表格 (標題皆置中，機台與機台狀態置中)
    tb_s2_rh = s2.shapes.add_textbox(Inches(6.66), Inches(hdr_y_s2), Inches(6.48), Inches(0.30))
    _ppt_add_bullet_header(tb_s2_rh.text_frame, True, "下週需注意機況:", font_size=13.0)

    st_rank_map = {"DACT": 0, "PM": 1, "UP": 2}
    watch_items = sorted(
        next_tool_watch.values(),
        key=lambda x: (st_rank_map.get(x["state"], 9), _tool_numeric_sort_key(x["tool"])),
    )
    for tk_u, c_inf in case_down_map.items():
        st_c_val = c_inf.get("state") or ("DACT" if c_inf.get("had_downtime") else "UP")
        if st_c_val in ("DACT", "PM") and all(w_it["tool"].upper() != tk_u for w_it in watch_items):
            canon_t = next((tid for _, tid, _ in CASE_CENTER_TOOLS if tid.upper() == tk_u), tk_u)
            if canon_t.upper() not in me_tools_upper:
                watch_items.insert(0, {
                    "tool": canon_t,
                    "state": st_c_val,
                    "note": c_inf.get("note", ""),
                    "wafers": [],
                    "roles": set(),
                })
    watch_items.sort(key=lambda x: (st_rank_map.get(x["state"], 9), _tool_numeric_sort_key(x["tool"])))

    watch_table_rows = []
    for wi in watch_items[:12]:
        st_v = wi["state"]
        is_dact = (st_v == "DACT")
        is_pm = (st_v == "PM")
        w_str = ", ".join(wi["wafers"])
        note_str = wi.get("note", "") if (is_dact or is_pm) else ""
        if w_str and note_str:
            detail_txt = f"{w_str} ｜ {note_str}"
        elif note_str:
            detail_txt = note_str
        else:
            detail_txt = w_str

        row_bg_rgb = (255, 245, 245) if is_dact else ((255, 251, 230) if is_pm else (255, 255, 255))
        st_col_rgb = (192, 0, 0) if is_dact else ((180, 120, 0) if is_pm else (25, 135, 84))
        txt_col_rgb = (192, 0, 0) if is_dact else ((140, 95, 0) if is_pm else (33, 37, 41))

        watch_table_rows.append({
            "bg": row_bg_rgb,
            "cells": [
                {"text": wi["tool"], "bold": True, "color": txt_col_rgb, "align": PP_ALIGN.CENTER},
                {"text": st_v, "bold": True, "color": st_col_rgb, "align": PP_ALIGN.CENTER},
                {"text": detail_txt, "color": txt_col_rgb, "align": PP_ALIGN.LEFT},
            ],
        })

    _build_s2_summary_table(
        6.66,
        [1.28, 1.05, 4.15],
        ["機台", "機台狀態", "對應 Wafer / 備註"],
        watch_table_rows,
    )

    # =====================================================================
    # Slide 3+: 自動帶出本週有新進點 (Time > cutoff_dt) 的 SPC Group 專頁
    #           左側上下擺放 Mean Chart 與 Range Chart (Max-Min, 無上下限)；右側放置 Comment
    # =====================================================================
    if df_spc is not None and not df_spc.empty:
        spc_specs_map, spc_recs_map = build_spc_group_specs_and_records(df_route, df_spc)
        active_spc_groups = []
        for g_name in sorted(spc_recs_map.keys(), key=lambda x: x.upper()):
            g_recs = spc_recs_map.get(g_name, [])
            new_indices = [
                i_r for i_r, r_item in enumerate(g_recs)
                if r_item.get("dt_obj") is not None and r_item["dt_obj"] > cutoff_dt
            ]
            if new_indices:
                active_spc_groups.append((g_name, spc_specs_map.get(g_name, {}), g_recs, new_indices))

        def _draw_single_spc_chart_card(
            slide_obj,
            box_l,
            box_t,
            box_w,
            box_h,
            chart_title,
            title_rgb,
            categories_list,
            vals_tuple,
            adj_new_set,
            show_limits=False,
            tgt_v=None,
            ucl_v=None,
            lcl_v=None,
            clamp_zero=False,
            line_rgb=(0, 0, 238),
        ):
            card = slide_obj.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(box_l),
                Inches(box_t),
                Inches(box_w),
                Inches(box_h),
            )
            card.adjustments[0] = 0.03
            card.fill.solid()
            card.fill.fore_color.rgb = RGBColor(255, 255, 255)
            card.line.color.rgb = RGBColor(218, 222, 226)
            card.line.width = Pt(1.1)

            tb_hdr = slide_obj.shapes.add_textbox(
                Inches(box_l + 0.14),
                Inches(box_t + 0.05),
                Inches(box_w - 0.28),
                Inches(0.28),
            )
            tf_h = tb_hdr.text_frame
            tf_h.word_wrap = True
            tf_h.margin_left = tf_h.margin_right = tf_h.margin_top = tf_h.margin_bottom = 0
            p_h = tf_h.paragraphs[0]
            r_ct = p_h.add_run()
            r_ct.text = f"■ {chart_title}"
            _ppt_set_run_font(r_ct, font_size=11.0, bold=True, color=title_rgb)

            n_pts = len(categories_list)
            cd = CategoryChartData()
            cd.categories = categories_list
            cd.add_series(chart_title, vals_tuple)

            series_roles = ["main"]
            if show_limits:
                if tgt_v is not None:
                    cd.add_series("Target", tuple([float(tgt_v)] * n_pts))
                    series_roles.append("target")
                if ucl_v is not None:
                    cd.add_series("UCL", tuple([float(ucl_v)] * n_pts))
                    series_roles.append("ucl")
                if lcl_v is not None:
                    cd.add_series("LCL", tuple([float(lcl_v)] * n_pts))
                    series_roles.append("lcl")

            ch_top = box_t + 0.34
            ch_h = max(1.30, box_h - 0.40)
            ch_shape = slide_obj.shapes.add_chart(
                XL_CHART_TYPE.LINE_MARKERS,
                Inches(box_l + 0.08),
                Inches(ch_top),
                Inches(box_w - 0.16),
                Inches(ch_h),
                cd,
            )
            chart = ch_shape.chart
            chart.has_legend = False
            # 強制關閉單一數列時 PowerPoint 自動產生的圖內大標題，僅保留卡片左上角有色標題
            chart.has_title = False
            c_chart_xml = chart._chartSpace.find(qn("c:chart"))
            if c_chart_xml is not None:
                old_c_title = c_chart_xml.find(qn("c:title"))
                if old_c_title is not None:
                    c_chart_xml.remove(old_c_title)
                atd_el = c_chart_xml.find(qn("c:autoTitleDeleted"))
                if atd_el is None:
                    atd_el = OxmlElement("c:autoTitleDeleted")
                    c_chart_xml.insert(0, atd_el)
                atd_el.set("val", "1")

            for s_i, role in enumerate(series_roles):
                ser = chart.series[s_i]
                if role == "main":
                    ser.format.line.color.rgb = RGBColor(*line_rgb)
                    ser.format.line.width = Pt(1.8)
                    ser.marker.style = XL_MARKER_STYLE.CIRCLE
                    ser.marker.size = 5
                    ser.marker.format.fill.solid()
                    ser.marker.format.fill.fore_color.rgb = RGBColor(*line_rgb)
                    ser.marker.format.line.color.rgb = RGBColor(*line_rgb)
                    for pt_idx in range(n_pts):
                        val_p = vals_tuple[pt_idx]
                        is_oos = show_limits and (
                            (ucl_v is not None and val_p > ucl_v) or (lcl_v is not None and val_p < lcl_v)
                        )
                        is_new_pt = pt_idx in adj_new_set
                        if is_oos or is_new_pt:
                            pt_obj = ser.points[pt_idx]
                            # 本週新進點統一使用醒目橘色圓點 (CIRCLE) 表示
                            pt_obj.marker.style = XL_MARKER_STYLE.CIRCLE
                            pt_obj.marker.size = 8 if is_new_pt else 7
                            pt_rgb = (255, 140, 0) if is_new_pt else (220, 53, 69)
                            border_rgb = (220, 53, 69) if is_oos else ((217, 72, 15) if is_new_pt else line_rgb)
                            pt_obj.marker.format.fill.solid()
                            pt_obj.marker.format.fill.fore_color.rgb = RGBColor(*pt_rgb)
                            pt_obj.marker.format.line.color.rgb = RGBColor(*border_rgb)
                elif role == "target":
                    ser.format.line.color.rgb = RGBColor(25, 135, 84)
                    ser.format.line.width = Pt(1.5)
                    ser.marker.style = XL_MARKER_STYLE.NONE
                elif role in ("ucl", "lcl"):
                    ser.format.line.color.rgb = RGBColor(220, 0, 0)
                    ser.format.line.width = Pt(1.5)
                    ser.format.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
                    ser.marker.style = XL_MARKER_STYLE.NONE

            all_y_vals = list(vals_tuple)
            if show_limits:
                all_y_vals += [v for v in (tgt_v, ucl_v, lcl_v) if v is not None]
            y_mn, y_mx = min(all_y_vals), max(all_y_vals)
            y_pad = (y_mx - y_mn) * 0.15 if (y_mx > y_mn) else (abs(y_mx) * 0.15 or 10.0)
            min_scale = round(y_mn - y_pad, 2)
            if clamp_zero and y_mn >= 0:
                min_scale = max(0.0, min_scale)
            max_scale = round(y_mx + y_pad, 2)
            if max_scale <= min_scale:
                max_scale = min_scale + 10.0

            val_ax = chart.value_axis
            val_ax.minimum_scale = min_scale
            val_ax.maximum_scale = max_scale
            val_ax.tick_labels.font.size = Pt(8.0)
            val_ax.tick_labels.font.name = PPT_DEFAULT_FONT
            if val_ax.has_major_gridlines:
                val_ax.major_gridlines.format.line.color.rgb = RGBColor(233, 236, 239)
                val_ax.major_gridlines.format.line.width = Pt(0.75)

            cat_ax = chart.category_axis
            cat_ax.tick_labels.font.size = Pt(7.8)
            cat_ax.tick_labels.font.name = PPT_DEFAULT_FONT
            txPr = cat_ax._element.find(qn("c:txPr"))
            if txPr is None:
                txPr = OxmlElement("c:txPr")
                bPr = OxmlElement("a:bodyPr")
                bPr.set("rot", str(-45 * 60000))
                txPr.append(bPr)
                txPr.append(OxmlElement("a:lstStyle"))
                p_el = OxmlElement("a:p")
                pPr = OxmlElement("a:pPr")
                pPr.append(OxmlElement("a:defRPr"))
                p_el.append(pPr)
                txPr.append(p_el)
                cat_ax._element.append(txPr)
            else:
                bPr = txPr.find(qn("a:bodyPr"))
                if bPr is not None:
                    bPr.set("rot", str(-45 * 60000))

        for g_name, g_spec, g_recs, new_idxs in active_spc_groups:
            s_spc = prs.slides.add_slide(blank_layout)
            _ppt_add_tsri_logo(s_spc)

            # 左上角圖例
            leg_spc = s_spc.shapes.add_textbox(Inches(0.12), Inches(0.08), Inches(3.30), Inches(0.85))
            tf_ls = leg_spc.text_frame
            tf_ls.margin_left = tf_ls.margin_top = 0
            for l_i, (l_t, l_c) in enumerate([
                ("● 圓點: 歷史量測值 (Mean / Range)", (0, 0, 238)),
                ("● 橘色圓點: 本週新進點", (230, 119, 0)),
                ("― 綠線: Target  /  … 紅虛線: UCL & LCL", (25, 135, 84)),
            ]):
                pl = tf_ls.paragraphs[0] if l_i == 0 else tf_ls.add_paragraph()
                pl.space_after = Pt(1.5)
                rl = pl.add_run()
                rl.text = l_t
                _ppt_set_run_font(rl, font_size=9.5, bold=True, color=l_c)

            # 頁面主標題
            tb_ts = s_spc.shapes.add_textbox(Inches(2.90), Inches(0.18), Inches(7.53), Inches(0.65))
            p_ts = tb_ts.text_frame.paragraphs[0]
            p_ts.alignment = PP_ALIGN.CENTER
            r_ts = p_ts.add_run()
            r_ts.text = f"Weekly SPC Chart — {g_name}"
            _ppt_set_run_font(r_ts, font_size=26, bold=True, color=(192, 0, 0))

            div_s = s_spc.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.0), Inches(1.02), Inches(13.333), Inches(1.02))
            div_s.line.color.rgb = RGBColor(184, 134, 11)
            div_s.line.width = Pt(2.6)

            # 上方製程與量測規格摘要條
            info_bar = s_spc.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(0.18),
                Inches(1.10),
                Inches(12.97),
                Inches(0.36),
            )
            info_bar.adjustments[0] = 0.15
            info_bar.fill.solid()
            info_bar.fill.fore_color.rgb = RGBColor(248, 249, 250)
            info_bar.line.color.rgb = RGBColor(222, 226, 230)
            info_bar.line.width = Pt(1.0)
            info_bar.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf_ib = info_bar.text_frame
            tf_ib.word_wrap = True
            tf_ib.margin_left = Inches(0.12)
            tf_ib.margin_right = Inches(0.12)
            tf_ib.margin_top = tf_ib.margin_bottom = 0
            p_ib = tf_ib.paragraphs[0]

            latest_new_rec = g_recs[new_idxs[-1]]
            prev_t_s = latest_new_rec.get("prev_tool") or g_spec.get("prev_tool", "")
            prev_r_s = latest_new_rec.get("prev_recipe") or g_spec.get("prev_recipe", "")
            meta_segs = []
            if prev_t_s or prev_r_s:
                pr_disp = f"{prev_t_s} ({prev_r_s})" if (prev_t_s and prev_r_s) else (prev_t_s or prev_r_s)
                meta_segs.append((f"前一站製程: {pr_disp}", (11, 114, 133), True))
            if g_spec.get("tool"):
                me_disp = f"{g_spec['tool']}" + (f" ({g_spec['recipe']})" if g_spec.get("recipe") else "")
                meta_segs.append((f"量測站點: {me_disp}", (73, 80, 87), False))
            if g_spec.get("target") is not None:
                meta_segs.append((f"Target: {g_spec['target']:g}", (25, 135, 84), True))
            if g_spec.get("ucl") is not None:
                meta_segs.append((f"UCL: {g_spec['ucl']:g}", (204, 0, 0), True))
            if g_spec.get("lcl") is not None:
                meta_segs.append((f"LCL: {g_spec['lcl']:g}", (204, 0, 0), True))

            for s_idx, (seg_txt, seg_rgb, seg_b) in enumerate(meta_segs):
                if s_idx > 0:
                    r_sep = p_ib.add_run()
                    r_sep.text = "   ｜   "
                    _ppt_set_run_font(r_sep, font_size=9.0, bold=False, color=(173, 181, 189))
                r_seg = p_ib.add_run()
                r_seg.text = seg_txt
                _ppt_set_run_font(r_seg, font_size=9.0, bold=seg_b, color=seg_rgb)

            # 取最近 24 點以保持 X 軸清晰
            max_pts_show = 24
            if len(g_recs) > max_pts_show:
                offset_start = len(g_recs) - max_pts_show
                show_recs = g_recs[offset_start:]
                adj_new_set = {idx - offset_start for idx in new_idxs if idx >= offset_start}
            else:
                show_recs = g_recs
                adj_new_set = set(new_idxs)

            cats_list = [r["wafer_id"] for r in show_recs]
            mean_tuple = tuple(float(r["avg"]) for r in show_recs)
            range_tuple = tuple(float(r.get("range", 0.0)) for r in show_recs)

            # 左上：Mean Chart (含 Target / UCL / LCL)
            _draw_single_spc_chart_card(
                slide_obj=s_spc,
                box_l=0.18,
                box_t=1.54,
                box_w=8.62,
                box_h=2.82,
                chart_title="Mean Chart (Avg)",
                title_rgb=(0, 0, 200),
                categories_list=cats_list,
                vals_tuple=mean_tuple,
                adj_new_set=adj_new_set,
                show_limits=True,
                tgt_v=g_spec.get("target"),
                ucl_v=g_spec.get("ucl"),
                lcl_v=g_spec.get("lcl"),
                clamp_zero=False,
                line_rgb=(0, 0, 238),
            )

            # 左下：Range Chart (Max - Min，不設上下限)
            _draw_single_spc_chart_card(
                slide_obj=s_spc,
                box_l=0.18,
                box_t=4.48,
                box_w=8.62,
                box_h=2.82,
                chart_title="Range Chart (Max - Min)",
                title_rgb=(11, 114, 133),
                categories_list=cats_list,
                vals_tuple=range_tuple,
                adj_new_set=adj_new_set,
                show_limits=False,
                clamp_zero=True,
                line_rgb=(11, 114, 133),
            )

            # 右側：可編輯 Comment 區塊
            cmt_card = s_spc.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(8.94),
                Inches(1.54),
                Inches(4.21),
                Inches(5.76),
            )
            cmt_card.adjustments[0] = 0.03
            cmt_card.fill.solid()
            cmt_card.fill.fore_color.rgb = RGBColor(255, 255, 255)
            cmt_card.line.color.rgb = RGBColor(218, 222, 226)
            cmt_card.line.width = Pt(1.1)

            tb_cmt = s_spc.shapes.add_textbox(
                Inches(9.08),
                Inches(1.66),
                Inches(3.93),
                Inches(5.52),
            )
            tf_cmt = tb_cmt.text_frame
            tf_cmt.word_wrap = True
            tf_cmt.margin_left = tf_cmt.margin_right = tf_cmt.margin_top = tf_cmt.margin_bottom = 0

            _ppt_add_bullet_header(tf_cmt, True, "Comment:", font_size=13.5)

            _ppt_add_sub_line(
                tf_cmt,
                f"本週新進點 ({len(new_idxs)} 片)：",
                color=(13, 110, 253),
                bold=True,
                font_size=10.5,
            )
            for n_i in new_idxs[:8]:
                nr = g_recs[n_i]
                pt_tag = f" [{nr['prev_tool']}]" if nr.get("prev_tool") else ""
                _ppt_add_sub_line(
                    tf_cmt,
                    f"- {nr['wafer_id']}{pt_tag}: Mean={nr['avg']:g}, R={nr.get('range', 0.0):g}",
                    color=(33, 37, 41),
                    bold=False,
                    font_size=9.5,
                )

            p_sp = tf_cmt.add_paragraph()
            p_sp.space_before = Pt(8)
            r_nt_hdr = p_sp.add_run()
            r_nt_hdr.text = "      製程說明 / 備註："
            _ppt_set_run_font(r_nt_hdr, font_size=10.5, bold=True, color=(73, 80, 87))

            _ppt_add_sub_line(
                tf_cmt,
                "自行填寫",
                color=(150, 150, 150),
                bold=False,
                font_size=10.5,
            )

        # 若支援 Bias Chart 的群組 (如 BSTSV_CVD2、BSTSV_ET3AEI) 本週有新進配對點位，自動附加 Bias Chart + Bias Range Chart 專頁
        for bias_grp_target in ("BSTSV_CVD2", "BSTSV_ET3AEI"):
            b_cfg_ppt = get_spc_bias_config(bias_grp_target)
            if not b_cfg_ppt:
                continue
            bias_all_recs = build_spc_bias_records(spc_recs_map, bias_grp_target)
            bias_new_idxs = [
                i_b for i_b, rb in enumerate(bias_all_recs)
                if rb.get("dt_obj") is not None and rb["dt_obj"] > cutoff_dt
            ]
            if not (bias_all_recs and bias_new_idxs):
                continue

            matched_g_ppt = _find_matching_spc_group_key(spc_specs_map, bias_grp_target) or bias_grp_target
            b_spec_ppt = spc_specs_map.get(matched_g_ppt, {})
            min_act_nm = bias_all_recs[-1].get("minuend_name") or b_cfg_ppt["minuend"]
            sub_act_nm = bias_all_recs[-1].get("subtrahend_name") or b_cfg_ppt["subtrahend"]
            formula_full_ppt = f"({min_act_nm}) - ({sub_act_nm})"
            formula_short_ppt = b_cfg_ppt["formula_short"]

            s_bias = prs.slides.add_slide(blank_layout)
            _ppt_add_tsri_logo(s_bias)

            leg_b = s_bias.shapes.add_textbox(Inches(0.12), Inches(0.08), Inches(3.45), Inches(0.85))
            tf_lb = leg_b.text_frame
            tf_lb.margin_left = tf_lb.margin_top = 0
            for l_i, (l_t, l_c) in enumerate([
                (f"● 紫/青點: 歷史 Bias & Bias Range ({formula_short_ppt})", (112, 72, 232)),
                ("● 橘色圓點: 本週新進點", (230, 119, 0)),
                ("※ 僅計入兩站皆有量測之 Wafer", (73, 80, 87)),
            ]):
                pl = tf_lb.paragraphs[0] if l_i == 0 else tf_lb.add_paragraph()
                pl.space_after = Pt(1.5)
                rl = pl.add_run()
                rl.text = l_t
                _ppt_set_run_font(rl, font_size=9.5, bold=True, color=l_c)

            tb_tb = s_bias.shapes.add_textbox(Inches(2.90), Inches(0.18), Inches(7.53), Inches(0.65))
            p_tb = tb_tb.text_frame.paragraphs[0]
            p_tb.alignment = PP_ALIGN.CENTER
            r_tb = p_tb.add_run()
            r_tb.text = f"Weekly SPC Bias Chart — {matched_g_ppt}"
            _ppt_set_run_font(r_tb, font_size=26, bold=True, color=(192, 0, 0))

            div_b = s_bias.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.0), Inches(1.02), Inches(13.333), Inches(1.02))
            div_b.line.color.rgb = RGBColor(184, 134, 11)
            div_b.line.width = Pt(2.6)

            info_b = s_bias.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(0.18),
                Inches(1.10),
                Inches(12.97),
                Inches(0.36),
            )
            info_b.adjustments[0] = 0.15
            info_b.fill.solid()
            info_b.fill.fore_color.rgb = RGBColor(248, 249, 250)
            info_b.line.color.rgb = RGBColor(222, 226, 230)
            info_b.line.width = Pt(1.0)
            info_b.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf_ibb = info_b.text_frame
            tf_ibb.word_wrap = True
            tf_ibb.margin_left = Inches(0.12)
            tf_ibb.margin_right = Inches(0.12)
            tf_ibb.margin_top = tf_ibb.margin_bottom = 0
            p_ibb = tf_ibb.paragraphs[0]

            latest_b_rec = bias_all_recs[bias_new_idxs[-1]]
            b_prev_t = latest_b_rec.get("prev_tool") or b_spec_ppt.get("prev_tool", "")
            b_prev_r = latest_b_rec.get("prev_recipe") or b_spec_ppt.get("prev_recipe", "")
            b_segs = [(f"計算公式: {formula_full_ppt}", (112, 72, 232), True)]
            if b_prev_t or b_prev_r:
                b_pr_disp = f"{b_prev_t} ({b_prev_r})" if (b_prev_t and b_prev_r) else (b_prev_t or b_prev_r)
                b_segs.append((f"前一站製程: {b_pr_disp}", (11, 114, 133), True))
            if b_spec_ppt.get("tool"):
                b_me_disp = f"{b_spec_ppt['tool']}" + (f" ({b_spec_ppt['recipe']})" if b_spec_ppt.get("recipe") else "")
                b_segs.append((f"量測站點: {b_me_disp}", (73, 80, 87), False))

            for s_idx, (seg_txt, seg_rgb, seg_b) in enumerate(b_segs):
                if s_idx > 0:
                    r_sep = p_ibb.add_run()
                    r_sep.text = "   ｜   "
                    _ppt_set_run_font(r_sep, font_size=9.0, bold=False, color=(173, 181, 189))
                r_seg = p_ibb.add_run()
                r_seg.text = seg_txt
                _ppt_set_run_font(r_seg, font_size=9.0, bold=seg_b, color=seg_rgb)

            max_pts_b = 24
            if len(bias_all_recs) > max_pts_b:
                off_b = len(bias_all_recs) - max_pts_b
                show_b_recs = bias_all_recs[off_b:]
                adj_b_new = {idx - off_b for idx in bias_new_idxs if idx >= off_b}
            else:
                show_b_recs = bias_all_recs
                adj_b_new = set(bias_new_idxs)

            b_cats = [r["wafer_id"] for r in show_b_recs]
            b_mean_tuple = tuple(float(r["avg"]) for r in show_b_recs)
            b_range_tuple = tuple(float(r.get("range", 0.0)) for r in show_b_recs)

            _draw_single_spc_chart_card(
                slide_obj=s_bias,
                box_l=0.18,
                box_t=1.54,
                box_w=8.62,
                box_h=2.82,
                chart_title=f"Bias Chart ({min_act_nm} - {sub_act_nm})",
                title_rgb=(112, 72, 232),
                categories_list=b_cats,
                vals_tuple=b_mean_tuple,
                adj_new_set=adj_b_new,
                show_limits=False,
                clamp_zero=False,
                line_rgb=(112, 72, 232),
            )

            _draw_single_spc_chart_card(
                slide_obj=s_bias,
                box_l=0.18,
                box_t=4.48,
                box_w=8.62,
                box_h=2.82,
                chart_title="Bias Range Chart (Max - Min)",
                title_rgb=(11, 114, 133),
                categories_list=b_cats,
                vals_tuple=b_range_tuple,
                adj_new_set=adj_b_new,
                show_limits=False,
                clamp_zero=True,
                line_rgb=(11, 114, 133),
            )

            cmt_b = s_bias.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(8.94),
                Inches(1.54),
                Inches(4.21),
                Inches(5.76),
            )
            cmt_b.adjustments[0] = 0.03
            cmt_b.fill.solid()
            cmt_b.fill.fore_color.rgb = RGBColor(255, 255, 255)
            cmt_b.line.color.rgb = RGBColor(218, 222, 226)
            cmt_b.line.width = Pt(1.1)

            tb_cmtb = s_bias.shapes.add_textbox(
                Inches(9.08),
                Inches(1.66),
                Inches(3.93),
                Inches(5.52),
            )
            tf_cb = tb_cmtb.text_frame
            tf_cb.word_wrap = True
            tf_cb.margin_left = tf_cb.margin_right = tf_cb.margin_top = tf_cb.margin_bottom = 0

            _ppt_add_bullet_header(tf_cb, True, "Comment:", font_size=13.5)
            _ppt_add_sub_line(
                tf_cb,
                f"本週新進 Bias 點 ({len(bias_new_idxs)} 片)：",
                color=(112, 72, 232),
                bold=True,
                font_size=10.5,
            )
            for n_i in bias_new_idxs[:8]:
                nr = bias_all_recs[n_i]
                pt_tag = f" [{nr['prev_tool']}]" if nr.get("prev_tool") else ""
                _ppt_add_sub_line(
                    tf_cb,
                    f"- {nr['wafer_id']}{pt_tag}: Bias={nr['avg']:g}, R={nr.get('range', 0.0):g} ({nr['minuend_avg']:g} - {nr['subtrahend_avg']:g})",
                    color=(33, 37, 41),
                    bold=False,
                    font_size=9.0,
                )

            p_spb = tf_cb.add_paragraph()
            p_spb.space_before = Pt(8)
            r_nthb = p_spb.add_run()
            r_nthb.text = "      製程說明 / 備註："
            _ppt_set_run_font(r_nthb, font_size=10.5, bold=True, color=(73, 80, 87))
            _ppt_add_sub_line(
                tf_cb,
                "自行填寫",
                color=(150, 150, 150),
                bold=False,
                font_size=10.5,
            )

    out_buf = BytesIO()
    prs.save(out_buf)
    return out_buf.getvalue()

@st.dialog("Generate Weekly Progress Report (.pptx)", width="medium")
def show_weekly_report_dialog():
    if not HAS_PPTX_GEN:
        st.error("⚠️ 雲端環境尚未安裝 `python-pptx` 套件。請在 GitHub 的 `requirements.txt` 中加入一行 `python-pptx` 後重新部署即可使用！")
        return

    tw_tz_dlg = datetime.timezone(datetime.timedelta(hours=8))
    today_tw_dlg = datetime.datetime.now(tw_tz_dlg).date()
    default_cutoff = today_tw_dlg - datetime.timedelta(days=7)

    st.markdown("自動擷取雲端最新數據（含母表、歷史紀錄、Case Center 機況與本週新進點 SPC Chart），產出 **可編輯 PowerPoint 週報**（若本週有新進 SPC 量測點將自動貼於第 3 頁）。")

    cutoff_picked = st.date_input(
        "上週比較基準日 (以此日 23:59 前的紀錄回推上週站點、出貨、未前進晶圓與本週新進 SPC 點位)",
        value=default_cutoff,
        max_value=today_tw_dlg,
    )

    wafer_scope = st.radio(
        "第 1 頁表格顯示範圍",
        ["列出所有在製中 (WIP) Wafers (與 Overview 一致)", "僅列各組龍頭 Wafer"],
        index=0,
    )
    only_lead = wafer_scope.startswith("僅列")

    df_r_ppt, _ = fetch_route_data_via_csv("route_template")
    df_l_ppt, _ = fetch_route_data_via_csv("wafer_status")
    df_c_ppt, _ = fetch_route_data_via_csv("case_center")
    df_s_ppt, _ = fetch_route_data_via_csv("SPC Viewer")

    if df_r_ppt.empty:
        st.error("目前無法讀取雲端母表資料，請稍後再試。")
        return

    pptx_bytes = generate_weekly_pptx_bytes(
        df_r_ppt,
        df_l_ppt,
        df_case=df_c_ppt,
        df_spc=df_s_ppt,
        cutoff_date=cutoff_picked,
        only_leading_wafer=only_lead,
    )

    file_dt_str = today_tw_dlg.strftime("%Y%m%d")
    st.download_button(
        label="⬇️ 下載可編輯每週進度報告 (.pptx)",
        data=pptx_bytes,
        file_name=f"TSRI_Weekly_Progress_Report_{file_dt_str}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        type="primary",
        use_container_width=True,
    )

@optional_fragment
def render_overview_header_fragment(inpr_for_est_dialog, est_ship_col):
    ov_h1, ov_h2, ov_h3 = st.columns([4.9, 1.5, 1.6], vertical_alignment="center")
    with ov_h1:
        st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.2rem;'>Active Interposer Wafer Status</div>", unsafe_allow_html=True)
    with ov_h2:
        if st.button("📊 Weekly Report", use_container_width=True, key="open_weekly_ppt_btn"):
            show_weekly_report_dialog()
    with ov_h3:
        if inpr_for_est_dialog:
            if st.button("Set Est. Ship Date", use_container_width=True, key="open_est_ship_dialog_btn"):
                show_est_ship_edit_dialog(inpr_for_est_dialog, est_ship_col)

@optional_fragment
def render_shipped_wafers_fragment(all_shipped_data):
    shipped_filter_options = ["All Shuttles (全部)"]
    shipped_opt_to_shuttle = {}
    if all_shipped_data:
        df_sh_opt = pd.DataFrame(all_shipped_data).sort_values("_Lot_Sort")
        for sh_k, sh_grp in df_sh_opt.groupby("_Shuttle_Key", sort=False):
            lots_in_sh = []
            for lt in sh_grp["_Lot_Tag"]:
                if lt and lt not in lots_in_sh:
                    lots_in_sh.append(lt)
            opt_lbl = f"{sh_k} ({'/'.join(lots_in_sh)})" if lots_in_sh else sh_k
            shipped_filter_options.append(opt_lbl)
            shipped_opt_to_shuttle[opt_lbl] = sh_k

    sh_h1, sh_h2 = st.columns([6.4, 1.6], vertical_alignment="bottom")
    with sh_h1:
        st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.3rem;'>Shipped Wafers</div>", unsafe_allow_html=True)
    with sh_h2:
        st.markdown('<div class="ksr-compact-filter">', unsafe_allow_html=True)
        selected_shipped_opt = st.selectbox(
            "shipped_shuttle_filter",
            options=shipped_filter_options,
            index=0,
            label_visibility="collapsed"
        )
        st.markdown('</div>', unsafe_allow_html=True)

    if all_shipped_data:
        filtered_shipped_data = all_shipped_data
        if selected_shipped_opt in shipped_opt_to_shuttle:
            tgt_sh_key = shipped_opt_to_shuttle[selected_shipped_opt]
            filtered_shipped_data = [sd for sd in all_shipped_data if sd["_Shuttle_Key"] == tgt_sh_key]

        if filtered_shipped_data:
            df_raw_sh = pd.DataFrame(filtered_shipped_data)
            df_raw_sh["經過時間"] = pd.to_numeric(df_raw_sh["經過時間"], errors="coerce")

            # 依「下線時間 (下線日期)」由早到晚排序；若相同則依照 Lot 數字順序 (_Lot_Sort)，同 Lot 再依晶圓片號排序
            def _ko_date_sort_key(v):
                dt_v = pd.to_datetime(str(v).strip(), errors="coerce")
                return dt_v.strftime("%Y-%m-%d") if pd.notna(dt_v) else "9999-99-99"

            def _lot_num_sort_key(row_s):
                lv = row_s.get("_Lot_Sort")
                if pd.notna(lv):
                    try:
                        return int(lv)
                    except Exception:
                        pass
                m_l = re.search(r"lot\s*(\d+)", str(row_s.get("ID (Wafer)", "")), flags=re.IGNORECASE)
                return int(m_l.group(1)) if m_l else 999999

            def _wafer_seq_sort_key(wid_v):
                s_w = str(wid_v).strip()
                tail = s_w.split("-", 1)[1] if "-" in s_w else s_w
                m_n = re.match(r"(\d+)", tail)
                return int(m_n.group(1)) if m_n else 999999

            df_raw_sh["_KO_Sort"] = df_raw_sh["下線日期"].map(_ko_date_sort_key)
            df_raw_sh["_Lot_Num_Key"] = df_raw_sh.apply(_lot_num_sort_key, axis=1)
            df_raw_sh["_Wafer_Seq_Key"] = df_raw_sh["ID (Wafer)"].map(_wafer_seq_sort_key)

            df_sorted_sh = df_raw_sh.sort_values(
                by=["_KO_Sort", "_Lot_Num_Key", "_Wafer_Seq_Key", "ID (Wafer)"],
                ascending=[True, True, True, True],
                na_position="last",
            ).reset_index(drop=True)

            drop_internal_cols = [
                c for c in [
                    "_Shuttle_Key", "_Lot_Tag", "_Lot_Sort", "_Ship_TS",
                    "_KO_Sort", "_Lot_Num_Key", "_Wafer_Seq_Key"
                ]
                if c in df_sorted_sh.columns
            ]
            df_shipped = df_sorted_sh.drop(columns=drop_internal_cols)

            tw_tz_sh = datetime.timezone(datetime.timedelta(hours=8))
            today_tw_sh = datetime.datetime.now(tw_tz_sh).date()
            curr_iso_yr, curr_iso_wk, _ = today_tw_sh.isocalendar()

            def _is_shipped_this_week(d_val):
                s = str(d_val).strip()
                if not s:
                    return False
                try:
                    dt = pd.to_datetime(s).date()
                    iy, iw, _ = dt.isocalendar()
                    return (iy == curr_iso_yr) and (iw == curr_iso_wk)
                except Exception:
                    return False

            def _style_this_week_shipped(row):
                if _is_shipped_this_week(row.get("出貨日", "")):
                    return ["color: #0d6efd; font-weight: bold;"] * len(row)
                return [""] * len(row)

            styled_shipped = df_shipped.style.apply(_style_this_week_shipped, axis=1)

            # 左右並排：左側維持緊湊剛好包覆 8 欄的表格寬度，右側放置帶有圓點的折線圖 (依下線時間 + Lot 數字順序排序)
            panel_h = min(max(len(df_shipped) * 35 + 42, 310), 480)
            sh_tbl_col, sh_chart_col = st.columns([4.75, 5.25], gap="medium")

            with sh_tbl_col:
                st.dataframe(
                    styled_shipped,
                    hide_index=True,
                    use_container_width=True,
                    height=panel_h,
                    column_config={
                        "經過時間": st.column_config.NumberColumn(
                            "經過時間",
                            format="%d 天"
                        )
                    }
                )

            with sh_chart_col:
                chart_rows = []
                for _, r_sh in df_sorted_sh.iterrows():
                    el_val = r_sh.get("經過時間")
                    if pd.notna(el_val):
                        chart_rows.append({
                            "wid": str(r_sh.get("ID (Wafer)", "")).strip(),
                            "days": int(round(float(el_val))),
                            "shuttle": str(r_sh.get("Shuttle Name", "")).strip(),
                            "owner": str(r_sh.get("Owner", "")).strip(),
                            "team": str(r_sh.get("團隊", "")).strip(),
                            "tech": str(r_sh.get("Tech.", "")).strip(),
                            "ko": str(r_sh.get("下線日期", "")).strip(),
                            "ship": str(r_sh.get("出貨日", "")).strip(),
                            "this_wk": bool(_is_shipped_this_week(r_sh.get("出貨日", ""))),
                        })

                if chart_rows:
                    avg_days = round(sum(x["days"] for x in chart_rows) / len(chart_rows), 1)
                    chart_payload_json = json.dumps(
                        {"items": chart_rows, "avg": avg_days, "height": panel_h},
                        ensure_ascii=False,
                    )
                    shipped_chart_html = f"""
                    <!DOCTYPE html>
                    <html>
                    <head>
                    <meta charset="utf-8">
                    <script src="https://cdn.plot.ly/plotly-2.32.0.min.js"></script>
                    <style>
                        * {{ box-sizing: border-box; font-family: 'Microsoft JhengHei', sans-serif; }}
                        html, body {{ margin: 0; padding: 0; background: transparent; overflow: hidden; }}
                        .sh-chart-card {{
                            width: 100%;
                            height: {panel_h}px;
                            border: 1px solid #e6eaf1;
                            border-radius: 8px;
                            background: #ffffff;
                            padding: 8px 10px 4px 10px;
                            display: flex;
                            flex-direction: column;
                        }}
                        .sh-chart-hdr {{
                            display: flex;
                            justify-content: space-between;
                            align-items: center;
                            padding: 2px 6px 4px 6px;
                            font-size: 13px;
                            color: #495057;
                            flex-shrink: 0;
                        }}
                        #sh_plot_div {{
                            width: 100%;
                            flex: 1;
                            min-height: 0;
                        }}
                    </style>
                    </head>
                    <body>
                        <div class="sh-chart-card">
                            <div class="sh-chart-hdr">
                                <span style="font-weight: 700; color: #212529;">📈 Shipped Wafers 經過時間</span>
                                <span id="sh_stat_badge" style="font-size: 12px; color: #495057; background: #f8f9fa; border: 1px solid #e9ecef; border-radius: 12px; padding: 2px 10px;"></span>
                            </div>
                            <div id="sh_plot_div"></div>
                        </div>
                    <script>
                    const PAYLOAD = {chart_payload_json};
                    const ITEMS = PAYLOAD.items || [];
                    const AVG_V = PAYLOAD.avg || 0;
                    let shRenderedWidth = 0;

                    function esc(s) {{
                        return String(s || '')
                            .replace(/&/g, '&amp;')
                            .replace(/</g, '&lt;')
                            .replace(/>/g, '&gt;');
                    }}

                    document.getElementById('sh_stat_badge').innerHTML =
                        `共 <b>${{ITEMS.length}}</b> 片 ｜ 平均經過時間: <b style="color:#198754;">${{AVG_V}} 天</b>`;

                    function renderShippedPlot() {{
                        if (typeof Plotly === 'undefined') return;
                        const plotEl = document.getElementById('sh_plot_div');
                        if (!plotEl || plotEl.clientWidth <= 0) return;
                        shRenderedWidth = plotEl.clientWidth;

                        const xWids = ITEMS.map(d => d.wid);
                        const yDays = ITEMS.map(d => d.days);
                        const maxY = Math.max(...yDays, AVG_V, 10);

                        const ptColors = ITEMS.map(d => d.this_wk ? '#ff8c00' : '#0d6efd');
                        const ptBorders = ITEMS.map(d => d.this_wk ? '#d9480f' : '#0a58ca');
                        const ptSizes = ITEMS.map(d => d.this_wk ? 9.5 : 8);

                        const traceLine = {{
                            x: xWids,
                            y: yDays,
                            type: 'scatter',
                            mode: 'lines+markers',
                            line: {{ color: '#0d6efd', width: 2.2 }},
                            marker: {{
                                symbol: 'circle',
                                size: ptSizes,
                                color: ptColors,
                                line: {{ color: ptBorders, width: 1.4 }}
                            }},
                            hovertext: ITEMS.map(d =>
                                `<b>${{esc(d.wid)}}</b> (${{esc(d.shuttle)}})` +
                                `<br>Tech.: ${{esc(d.tech || '—')}} ｜ Owner: ${{esc(d.owner || '—')}}` +
                                `<br>團隊: ${{esc(d.team || '—')}}` +
                                `<br>下線日期: <b>${{esc(d.ko || '—')}}</b> ➔ 出貨日: ${{esc(d.ship || '—')}}` +
                                `<br>經過時間: <b>${{d.days}} 天</b>`
                            ),
                            hoverinfo: 'text',
                            name: '經過時間'
                        }};

                        const shapes = [];
                        if (ITEMS.length >= 2) {{
                            shapes.push({{
                                type: 'line',
                                xref: 'paper',
                                x0: 0,
                                x1: 1,
                                y0: AVG_V,
                                y1: AVG_V,
                                line: {{ color: '#198754', width: 1.5, dash: 'dash' }}
                            }});
                        }}

                        const layout = {{
                            margin: {{ l: 58, r: 22, t: 18, b: ITEMS.length > 5 ? 84 : 62 }},
                            xaxis: {{
                                title: {{ text: 'Wafer ID', standoff: 14, font: {{ size: 12.5 }} }},
                                type: 'category',
                                categoryorder: 'array',
                                categoryarray: xWids,
                                tickangle: ITEMS.length > 5 ? -35 : 0,
                                tickfont: {{ size: 11.5 }},
                                automargin: true,
                                gridcolor: '#f1f3f5'
                            }},
                            yaxis: {{
                                title: {{ text: '經過時間 (天)', standoff: 10, font: {{ size: 12.5 }} }},
                                range: [0, maxY * 1.16],
                                automargin: true,
                                gridcolor: '#eef0f2',
                                zeroline: true,
                                zerolinecolor: '#dee2e6'
                            }},
                            shapes: shapes,
                            showlegend: false,
                            hovermode: 'closest',
                            plot_bgcolor: '#ffffff',
                            paper_bgcolor: '#ffffff'
                        }};

                        Plotly.react(
                            plotEl,
                            [traceLine],
                            layout,
                            {{ responsive: true, displaylogo: false }}
                        );
                    }}

                    function initShippedObserver() {{
                        renderShippedPlot();
                        if (typeof ResizeObserver !== 'undefined') {{
                            const ro = new ResizeObserver(() => {{
                                const el = document.getElementById('sh_plot_div');
                                if (el && el.clientWidth > 0 && Math.abs(el.clientWidth - shRenderedWidth) > 2) {{
                                    renderShippedPlot();
                                }}
                            }});
                            ro.observe(document.body);
                        }}
                    }}

                    if (typeof Plotly !== 'undefined') {{
                        initShippedObserver();
                    }} else {{
                        window.addEventListener('load', initShippedObserver);
                    }}
                    </script>
                    </body>
                    </html>
                    """
                    components.html(shipped_chart_html, height=panel_h + 4, scrolling=False)
                else:
                    st.info("目前篩選的已出貨晶圓尚無可繪圖的經過時間數據。")
        else:
            st.info("目前所選的篩選條件下無已出貨的晶圓。")
    else:
        st.success("目前無已出貨的晶圓。")

@optional_fragment
def render_ksr_chart_fragment(ksr_records, has_wafer_col, S_POS, pf_svgs):
    tech_filter_options = ["All Tech.", "TSV1.0", "TSV1.5", "TSV1.5+TSV2.0", "TSV2.0"]
    if ksr_records:
        for r in ksr_records:
            tc_v = r.get("Tech_Cat", "")
            if tc_v and tc_v not in tech_filter_options:
                tech_filter_options.append(tc_v)

    h_col1, h_col2, h_col_tech, h_col_sh = st.columns([1.8, 3.6, 1.2, 1.5], vertical_alignment="bottom")
    with h_col1:
        st.markdown(
            '<div class="ksr-legend">'
            '<span style="color: #009944;">■ 綠: Normal Run</span>　'
            '<span style="color: #92278f;">■ 紫: Hold Wafer</span><br>'
            '<span style="color: #d9534f;">■ 紅: 報廢 (SCRP)</span>　'
            '<span style="color: #ff6b6b;">┃ 淺紅線: 同區間 DACT</span>　'
            '<span style="color: #e6a800;">┃ 黃線: 同區間 PM</span>'
            '</div>',
            unsafe_allow_html=True
        )
    with h_col2:
        st.markdown('<div class="ksr-title">Wafer in Process by Stage</div>', unsafe_allow_html=True)
    with h_col_tech:
        st.markdown('<div class="ksr-compact-filter">', unsafe_allow_html=True)
        selected_tech_opt = st.selectbox(
            "ksr_tech_filter",
            options=tech_filter_options,
            index=0,
            label_visibility="collapsed"
        )
        st.markdown('</div>', unsafe_allow_html=True)

    tech_filtered_records = ksr_records
    if selected_tech_opt != "All Tech.":
        tech_filtered_records = [r for r in ksr_records if r.get("Tech_Cat") == selected_tech_opt]

    filter_options = ["All Shuttles (全部)"]
    opt_to_shuttle = {}
    if tech_filtered_records:
        df_tmp_opt = pd.DataFrame(tech_filtered_records).sort_values("Lot_Sort")
        for sh_name, sh_grp in df_tmp_opt.groupby("Shuttle", sort=False):
            lots_in_sh = []
            for lt in sh_grp["Lot_Tag"]:
                if lt and lt not in lots_in_sh:
                    lots_in_sh.append(lt)
            opt_label = f"{sh_name} ({'/'.join(lots_in_sh)})" if lots_in_sh else sh_name
            filter_options.append(opt_label)
            opt_to_shuttle[opt_label] = sh_name

    with h_col_sh:
        st.markdown('<div class="ksr-compact-filter">', unsafe_allow_html=True)
        selected_ksr_opt = st.selectbox(
            "ksr_shuttle_filter",
            options=filter_options,
            index=0,
            label_visibility="collapsed"
        )
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="ksr-divider"></div>', unsafe_allow_html=True)

    if not has_wafer_col:
        st.warning("⚠️ 母表中找不到 Wafer ID 欄位。")
        return

    filtered_ksr_records = tech_filtered_records
    if selected_ksr_opt in opt_to_shuttle:
        target_sh = opt_to_shuttle[selected_ksr_opt]
        filtered_ksr_records = [r for r in tech_filtered_records if r["Shuttle"] == target_sh]

    if filtered_ksr_records:
        df_items = pd.DataFrame(filtered_ksr_records)
        step_totals = []
        for (step_s, step_lbl, x_p, sec_s), grp in df_items.groupby(["Step", "Step_Label", "x_pos", "Section"], sort=False):
            desc_sample = grp["Step Description"].iloc[0] if not grp.empty else ""
            display_full_step = f"{step_lbl} ({step_s})" if step_lbl != step_s else step_s
            step_totals.append({
                "Step": step_s,
                "Step_Label": step_lbl,
                "Display_Step": display_full_step,
                "Section": sec_s,
                "Total": len(grp),
                "Desc": desc_sample,
                "x_pos": x_p,
                "items": grp.to_dict("records")
            })
        df_totals = pd.DataFrame(step_totals).sort_values("x_pos")
        max_cnt = max(int(df_totals["Total"].max()), 5)
        raw_records = df_totals.to_dict("records")
    else:
        df_items = pd.DataFrame()
        max_cnt = 5
        raw_records = []

    svg_w = 1200.0
    pad_l = 35.0
    pad_r = 75.0

    def to_px_x(vx):
        return pad_l + (vx / 100.0) * (svg_w - pad_l - pad_r)

    sections_meta = [
        ("sec_frontside", "Frontside Process", S_POS["fs_s"], S_POS["w2w_s"]),
        ("sec_w2w", "W2W Bonding & Grinding", S_POS["w2w_s"], S_POS["etch_s"]),
        ("sec_etch", "TSV Etch Process", S_POS["etch_s"], S_POS["ecp_s"]),
        ("sec_cu_ecp", "TSV Cu ECP Process", S_POS["ecp_s"], S_POS["tpad_s"]),
        ("sec_cu_pad", "T-Pad Process", S_POS["tpad_s"], S_POS["bump_s"]),
        ("sec_bump", "Bump Process", S_POS["bump_s"], S_POS["dice_s"]),
        ("sec_dicing", "Dicing Process", S_POS["dice_s"], S_POS["end"]),
    ]
    sec_bounds_map = {s_name: (sx1, sx2) for _, s_name, sx1, sx2 in sections_meta}

    min_bar_gap = 14.0
    bar_w = 9.0

    for r in raw_records:
        r["draw_px"] = to_px_x(r["x_pos"])

    for sec_name, (sb1, sb2) in sec_bounds_map.items():
        grp_recs = [r for r in raw_records if r["Section"] == sec_name]
        if len(grp_recs) <= 1:
            continue
        left_lim = to_px_x(sb1) + bar_w / 2.0 + 2.0
        right_lim = to_px_x(sb2) - bar_w / 2.0 - 2.0
        for idx_g in range(1, len(grp_recs)):
            if grp_recs[idx_g]["draw_px"] - grp_recs[idx_g - 1]["draw_px"] < min_bar_gap:
                grp_recs[idx_g]["draw_px"] = grp_recs[idx_g - 1]["draw_px"] + min_bar_gap
        if grp_recs[-1]["draw_px"] > right_lim:
            grp_recs[-1]["draw_px"] = right_lim
            for idx_g in range(len(grp_recs) - 2, -1, -1):
                if grp_recs[idx_g + 1]["draw_px"] - grp_recs[idx_g]["draw_px"] < min_bar_gap:
                    grp_recs[idx_g]["draw_px"] = max(left_lim, grp_recs[idx_g + 1]["draw_px"] - min_bar_gap)

    bar_sec_px_map = {(r["Step"], r["Section"]): r["draw_px"] for r in raw_records}
    bar_step_px_map = {r["Step"]: r["draw_px"] for r in raw_records}

    # 彙整當前篩選條件下所有線上 WIP 晶圓同製程 Section 內 (扣除量測站點) 遇到的 DACT / PM 機台插旗點
    flag_map = {}
    for rec_item in filtered_ksr_records:
        for fl in rec_item.get("Upcoming_Flags", []):
            fl_sec = fl.get("section") or rec_item.get("Section", "")
            fk = (fl["flag_step"], fl_sec, fl["tool_id"], fl["tool_state"])
            if fk not in flag_map:
                snapped_px = bar_sec_px_map.get(
                    (fl["flag_step"], fl_sec),
                    bar_step_px_map.get(fl["flag_step"], to_px_x(fl["flag_x_pos"])),
                )
                flag_map[fk] = {
                    "step": fl["flag_step"],
                    "step_lbl": fl["flag_step_label"],
                    "section": fl_sec,
                    "tool_id": fl["tool_id"],
                    "state": fl["tool_state"],
                    "px": snapped_px,
                    "wafers": [],
                }
            w_tag = f"{rec_item['Wafer ID']} (目前 Step {rec_item['Step']})"
            if w_tag not in flag_map[fk]["wafers"]:
                flag_map[fk]["wafers"].append(w_tag)

    sorted_flags = sorted(flag_map.values(), key=lambda x: (x["px"], 0 if x["state"] == "DACT" else 1))
    flag_tier_last_px = [-999.0, -999.0, -999.0]
    max_flag_tier = -1
    for fl_obj in sorted_flags:
        lbl_str = f"{fl_obj['state']} {fl_obj['tool_id']}"
        fl_obj["label"] = lbl_str
        need_w = len(lbl_str) * 7.2 + 18.0
        assigned_tier = 0
        for t_idx in range(3):
            if fl_obj["px"] - flag_tier_last_px[t_idx] >= need_w:
                assigned_tier = t_idx
                flag_tier_last_px[t_idx] = fl_obj["px"]
                break
        else:
            assigned_tier = 0
            flag_tier_last_px[0] = fl_obj["px"]
        fl_obj["tier"] = assigned_tier
        if assigned_tier > max_flag_tier:
            max_flag_tier = assigned_tier

    # 若有插旗則自動在圖表上方保留專屬旗標註記區，絕不壓到區間標題或長條數字
    top_flag_offset = (max_flag_tier + 1) * 20.0 + 10.0 if sorted_flags else 0.0
    sec_y = 52.0 + top_flag_offset
    base_y = 260.0 + top_flag_offset
    svg_h = 355.0 + top_flag_offset
    max_bar_area_h = 160.0
    unit_h = max_bar_area_h / float(max_cnt)

    is_tsv10_only = (selected_tech_opt == "TSV1.0")
    if selected_tech_opt == "TSV1.0":
        boundaries = [
            ("1", S_POS["fs_s"]),
            ("19", S_POS["w2w_s"]),
            ("37", S_POS["etch_s"]),
            ("62", S_POS["ecp_s"]),
            ("68", S_POS["tpad_s"]),
            ("69", S_POS["bump_s"]),
            ("83", S_POS["dice_s"]),
            ("92", S_POS["end"]),
        ]
    elif selected_tech_opt in ["TSV1.5", "TSV1.5+TSV2.0", "TSV2.0"]:
        boundaries = [
            ("1", S_POS["fs_s"]),
            ("19", S_POS["w2w_s"]),
            ("37", S_POS["etch_s"]),
            ("62", S_POS["ecp_s"]),
            ("69", S_POS["tpad_s"]),
            ("93", S_POS["bump_s"]),
            ("107", S_POS["dice_s"]),
            ("116", S_POS["end"]),
        ]
    else:
        present_techs = set(df_items["Tech_Cat"].unique()) if not df_items.empty else set()
        if present_techs == {"TSV1.0"}:
            is_tsv10_only = True
            boundaries = [
                ("1", S_POS["fs_s"]),
                ("19", S_POS["w2w_s"]),
                ("37", S_POS["etch_s"]),
                ("62", S_POS["ecp_s"]),
                ("68", S_POS["tpad_s"]),
                ("69", S_POS["bump_s"]),
                ("83", S_POS["dice_s"]),
                ("92", S_POS["end"]),
            ]
        elif present_techs and ("TSV1.0" not in present_techs):
            boundaries = [
                ("1", S_POS["fs_s"]),
                ("19", S_POS["w2w_s"]),
                ("37", S_POS["etch_s"]),
                ("62", S_POS["ecp_s"]),
                ("69", S_POS["tpad_s"]),
                ("93", S_POS["bump_s"]),
                ("107", S_POS["dice_s"]),
                ("116", S_POS["end"]),
            ]
        else:
            boundaries = [
                ("1", S_POS["fs_s"]),
                ("19", S_POS["w2w_s"]),
                ("37", S_POS["etch_s"]),
                ("62", S_POS["ecp_s"]),
                ("69", S_POS["tpad_s"]),
                ("69/93", S_POS["bump_s"]),
                ("83/107", S_POS["dice_s"]),
                ("92/116", S_POS["end"]),
            ]

    last_tier_px = [-999.0, -999.0]
    for r in raw_records:
        px = r["draw_px"]
        lbl_min_dist = max(24.0, len(str(r["Step_Label"])) * 8.5 + 6.0)
        if px - last_tier_px[0] >= lbl_min_dist:
            r["lbl_tier"] = 0
            last_tier_px[0] = px
        else:
            r["lbl_tier"] = 1
            last_tier_px[1] = px

    svg_parts = []
    svg_parts.append(
        f'<svg viewBox="0 0 {svg_w} {svg_h}" style="width: 100%; height: auto; display: block; overflow: visible;">'
        '<defs>'
        '<marker id="ksr-arr-r" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto"><path d="M 0 1 L 10 5 L 0 9 z" fill="#666666"/></marker>'
        '<marker id="ksr-arr-l" viewBox="0 0 10 10" refX="2" refY="5" markerWidth="6" markerHeight="6" orient="auto"><path d="M 10 1 L 0 5 L 10 9 z" fill="#666666"/></marker>'
        '<marker id="ksr-arr-r-mute" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto"><path d="M 0 1 L 10 5 L 0 9 z" fill="#cccccc"/></marker>'
        '<marker id="ksr-arr-l-mute" viewBox="0 0 10 10" refX="2" refY="5" markerWidth="6" markerHeight="6" orient="auto"><path d="M 10 1 L 0 5 L 10 9 z" fill="#cccccc"/></marker>'
        '<marker id="ksr-axis-r" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto"><path d="M 0 1 L 10 5 L 0 9 z" fill="#000000"/></marker>'
        '</defs>'
    )

    lots_in_filtered = {
        str(r.get("Lot_Tag", "")).strip().upper()
        for r in filtered_ksr_records
        if str(r.get("Lot_Tag", "")).strip()
    }
    has_lot4_in_sel = ("LOT4" in lots_in_filtered) or bool(
        re.search(r"\blot\s*4\b", str(selected_ksr_opt), flags=re.IGNORECASE)
    )
    is_frontside_na = (selected_ksr_opt != "All Shuttles (全部)") and (not has_lot4_in_sel)

    if is_frontside_na:
        fs_x1 = to_px_x(S_POS["fs_s"])
        fs_x2 = to_px_x(S_POS["w2w_s"])
        svg_parts.append(
            f'<rect x="{fs_x1:.1f}" y="{sec_y - 32:.1f}" width="{fs_x2 - fs_x1:.1f}" height="{base_y - (sec_y - 32):.1f}" fill="#f8f9fa" />'
        )

    if is_tsv10_only:
        tp_x1 = to_px_x(S_POS["tpad_s"])
        tp_x2 = to_px_x(S_POS["bump_s"])
        svg_parts.append(
            f'<rect x="{tp_x1:.1f}" y="{sec_y - 32:.1f}" width="{tp_x2 - tp_x1:.1f}" height="{base_y - (sec_y - 32):.1f}" fill="#f8f9fa" />'
        )

    active_px_list = [r["draw_px"] for r in raw_records]
    for b_lbl, bx in boundaries:
        px = to_px_x(bx)
        svg_parts.append(f'<line x1="{px:.1f}" y1="{sec_y - 34:.1f}" x2="{px:.1f}" y2="{base_y + 52:.1f}" stroke="#dcdcdc" stroke-width="1.5" stroke-dasharray="5,4" />')
        if all(abs(px - apx) > 22.0 for apx in active_px_list):
            svg_parts.append(f'<line x1="{px:.1f}" y1="{base_y - 6:.1f}" x2="{px:.1f}" y2="{base_y + 6:.1f}" stroke="#999999" stroke-width="1.5" />')
            svg_parts.append(f'<text x="{px:.1f}" y="{base_y + 23:.1f}" text-anchor="middle" font-size="12.5" fill="#999999" font-family="sans-serif">{b_lbl}</text>')

    # 繪製同製程 Section 內 (扣除量測站點) DACT (淺紅色實線) / PM (黃色實線) 插旗與線上方註記
    for fl_obj in sorted_flags:
        f_px = fl_obj["px"]
        is_dact_fl = (fl_obj["state"] == "DACT")
        line_col = "#ff8787" if is_dact_fl else "#fcc419"
        badge_bg = "#ffe3e3" if is_dact_fl else "#fff3bf"
        badge_stroke = "#fa5252" if is_dact_fl else "#f59f00"
        txt_col = "#c92a2a" if is_dact_fl else "#b07900"

        lbl_y = 14.0 + fl_obj["tier"] * 20.0
        line_top_y = lbl_y + 8.5
        lbl_escaped = html_lib.escape(fl_obj["label"])
        sec_prefix = f"{fl_obj['section']} ｜ " if fl_obj.get("section") else ""
        tip_escaped = html_lib.escape(f"{sec_prefix}Step {fl_obj['step']} ({fl_obj['label']}) — 同區間在製晶圓: {', '.join(fl_obj['wafers'])}")
        box_w = max(72.0, len(fl_obj["label"]) * 7.2 + 16.0)

        svg_parts.append(
            f'<g>'
            f'<title>{tip_escaped}</title>'
            f'<line x1="{f_px:.1f}" y1="{line_top_y:.1f}" x2="{f_px:.1f}" y2="{base_y:.1f}" '
            f'stroke="{line_col}" stroke-width="2.6" />'
            f'<circle cx="{f_px:.1f}" cy="{base_y:.1f}" r="3.5" fill="{badge_stroke}" />'
            f'<rect x="{f_px - box_w / 2.0:.1f}" y="{lbl_y - 10.5:.1f}" width="{box_w:.1f}" height="18.0" '
            f'rx="4" fill="{badge_bg}" stroke="{badge_stroke}" stroke-width="1.1" />'
            f'<text x="{f_px:.1f}" y="{lbl_y + 2.5:.1f}" text-anchor="middle" font-size="11.5" '
            f'font-weight="bold" fill="{txt_col}" font-family="sans-serif">{lbl_escaped}</text>'
            f'</g>'
        )

    sec_hit_top_pct = ((sec_y - 26.0) / svg_h) * 100.0
    sec_hit_h_pct = (34.0 / svg_h) * 100.0
    sec_click_labels = []
    for s_id, s_name, sx1, sx2 in sections_meta:
        px1 = to_px_x(sx1) + 4.0
        px2 = to_px_x(sx2) - 4.0
        pmid = (px1 + px2) / 2.0
        if (is_tsv10_only and s_id == "sec_cu_pad") or (is_frontside_na and s_id == "sec_frontside"):
            na_font_sz = "11.5" if s_id == "sec_frontside" else "12.5"
            svg_parts.append(f'<line x1="{px1:.1f}" y1="{sec_y:.1f}" x2="{px2:.1f}" y2="{sec_y:.1f}" stroke="#d0d0d0" stroke-width="1.3" stroke-dasharray="4,3" marker-start="url(#ksr-arr-l-mute)" marker-end="url(#ksr-arr-r-mute)" />')
            svg_parts.append(f'<text x="{pmid:.1f}" y="{sec_y - 8:.1f}" text-anchor="middle" font-size="{na_font_sz}" fill="#c0c0c0" font-family="sans-serif">{html_lib.escape(s_name)} (N/A)</text>')
        else:
            svg_parts.append(f'<line x1="{px1:.1f}" y1="{sec_y:.1f}" x2="{px2:.1f}" y2="{sec_y:.1f}" stroke="#666666" stroke-width="1.5" marker-start="url(#ksr-arr-l)" marker-end="url(#ksr-arr-r)" />')
            svg_parts.append(f'<text class="sec-svg-txt-{s_id}" x="{pmid:.1f}" y="{sec_y - 8:.1f}" text-anchor="middle" font-size="12.5" fill="#666666" font-family="sans-serif">{html_lib.escape(s_name)}</text>')
            l_pct = (px1 / svg_w) * 100.0
            w_pct = ((px2 - px1) / svg_w) * 100.0
            sec_click_labels.append(
                f'<label for="pf_rad_{s_id}" class="ksr-sec-hit hit-open-{s_id}" title="點擊顯示 {html_lib.escape(s_name)} 剖面流程圖" '
                f'style="left: {l_pct:.2f}%; width: {w_pct:.2f}%; top: {sec_hit_top_pct:.2f}%; height: {sec_hit_h_pct:.2f}%;"></label>'
                f'<label for="pf_rad_none" class="ksr-sec-hit hit-close-{s_id}" title="點擊收合 Process Flow" '
                f'style="left: {l_pct:.2f}%; width: {w_pct:.2f}%; top: {sec_hit_top_pct:.2f}%; height: {sec_hit_h_pct:.2f}%;"></label>'
            )

    axis_end_x = svg_w - pad_r + 18.0
    svg_parts.append(f'<line x1="{pad_l - 15:.1f}" y1="{base_y:.1f}" x2="{axis_end_x:.1f}" y2="{base_y:.1f}" stroke="#000000" stroke-width="2" marker-end="url(#ksr-axis-r)" />')
    svg_parts.append(f'<text x="{axis_end_x + 8:.1f}" y="{base_y - 10:.1f}" text-anchor="start" font-size="14" font-weight="bold" fill="#000000" font-family="sans-serif">片數</text>')
    svg_parts.append(f'<text x="{axis_end_x + 8:.1f}" y="{base_y + 23:.1f}" text-anchor="start" font-size="14" font-weight="bold" fill="#000000" font-family="sans-serif">Step</text>')

    if not raw_records:
        svg_parts.append(
            f'<text x="{svg_w / 2.0:.1f}" y="{(sec_y + base_y) / 2.0 + 10:.1f}" text-anchor="middle" font-size="14.5" fill="#adb5bd" font-family="sans-serif">'
            '目前此篩選條件下無在製晶圓 (0 WIP Wafers)'
            '</text>'
        )

    overlay_divs = []
    status_order = {"Normal Run": 0, "Hold Wafer": 1, "Scrap (報廢)": 2}

    for idx_r, s_row in enumerate(raw_records):
        px = s_row["draw_px"]
        items_sorted = sorted(s_row["items"], key=lambda x: status_order.get(x["Status"], 9))
        curr_bottom_y = base_y
        for st_cat in ["Normal Run", "Hold Wafer", "Scrap (報廢)"]:
            sub_items = [it for it in items_sorted if it["Status"] == st_cat]
            if not sub_items:
                continue
            seg_h = len(sub_items) * unit_h
            rect_y = curr_bottom_y - seg_h
            color_hex = sub_items[0]["Color"]
            svg_parts.append(
                f'<rect x="{px - bar_w/2.0:.1f}" y="{rect_y:.1f}" width="{bar_w:.1f}" height="{seg_h:.1f}" '
                f'fill="{color_hex}" stroke="#000000" stroke-width="1.2" />'
            )
            curr_bottom_y = rect_y

        total_cnt = int(s_row["Total"])
        top_bar_y = base_y - total_cnt * unit_h
        svg_parts.append(f'<text x="{px:.1f}" y="{top_bar_y - 8:.1f}" text-anchor="middle" font-size="14" font-weight="bold" fill="#000000" font-family="sans-serif">{total_cnt}</text>')

        if s_row["lbl_tier"] == 0:
            svg_parts.append(f'<line x1="{px:.1f}" y1="{base_y:.1f}" x2="{px:.1f}" y2="{base_y + 7:.1f}" stroke="#000000" stroke-width="2" />')
            svg_parts.append(f'<text x="{px:.1f}" y="{base_y + 23:.1f}" text-anchor="middle" font-size="13" font-weight="bold" fill="#000000" font-family="sans-serif">{html_lib.escape(s_row["Step_Label"])}</text>')
            hit_bot_y = base_y + 30.0
        else:
            svg_parts.append(f'<line x1="{px:.1f}" y1="{base_y:.1f}" x2="{px:.1f}" y2="{base_y + 27:.1f}" stroke="#555555" stroke-width="1.3" />')
            svg_parts.append(f'<circle cx="{px:.1f}" cy="{base_y + 27:.1f}" r="2" fill="#555555" />')
            svg_parts.append(f'<text x="{px:.1f}" y="{base_y + 43:.1f}" text-anchor="middle" font-size="13" font-weight="bold" fill="#000000" font-family="sans-serif">{html_lib.escape(s_row["Step_Label"])}</text>')
            hit_bot_y = base_y + 48.0

        left_half = 13.0
        right_half = 13.0
        if idx_r > 0:
            left_half = min(left_half, (px - raw_records[idx_r - 1]["draw_px"]) / 2.0)
        if idx_r < len(raw_records) - 1:
            right_half = min(right_half, (raw_records[idx_r + 1]["draw_px"] - px) / 2.0)
        hit_left_pct = ((px - left_half) / svg_w) * 100.0
        hit_w_pct = ((left_half + right_half) / svg_w) * 100.0
        top_pct = ((top_bar_y - 18.0) / svg_h) * 100.0
        height_pct = ((hit_bot_y - (top_bar_y - 18.0)) / svg_h) * 100.0

        center_pct = (px / svg_w) * 100.0
        tip_pos_style = "right: 0; transform: translateX(0);" if center_pct > 80 else ("left: 0; transform: translateX(0);" if center_pct < 20 else "left: 50%; transform: translateX(-50%);")

        wafer_lines_list = []
        for it in items_sorted:
            tc_badge = f' [{html_lib.escape(it["Tech_Cat"])}]' if it.get("Tech_Cat") else ""
            line_str = f'<div style="margin-top: 4px;"><span style="color: {it["Color"]};">●</span> {html_lib.escape(it["Shuttle"])} <b>({html_lib.escape(it["Wafer ID"])})</b><span style="color: #adb5bd; font-size: 11px;">{tc_badge}</span>'
            if it["Status"] == "Hold Wafer":
                h_txt = html_lib.escape(it["Hold_Note"]) if it["Hold_Note"] else "無備註 (No Hold Note)"
                line_str += f'<div style="color: #e599f7; font-size: 11.5px; margin-left: 14px; white-space: normal;">↳ Hold Note: {h_txt}</div>'
            elif it["Status"] == "Scrap (報廢)" and it["Hold_Note"]:
                s_txt = html_lib.escape(it["Hold_Note"])
                line_str += f'<div style="color: #ffa8a8; font-size: 11.5px; margin-left: 14px; white-space: normal;">↳ Scrap Note: {s_txt}</div>'
            line_str += '</div>'
            wafer_lines_list.append(line_str)

        wafer_lines_html = "".join(wafer_lines_list)
        desc_txt = html_lib.escape(s_row["Desc"])

        overlay_divs.append(
            f'<div class="ksr-hit" tabindex="0" style="left: {hit_left_pct:.2f}%; width: {hit_w_pct:.2f}%; top: {top_pct:.2f}%; height: {height_pct:.2f}%;">'
            f'<div class="ksr-tip" style="{tip_pos_style}">'
            f'<div style="font-weight: bold; font-size: 13px; color: #ffd43b; border-bottom: 1px solid #495057; padding-bottom: 4px; margin-bottom: 4px;">'
            f'Step {html_lib.escape(s_row["Display_Step"])} ｜ {html_lib.escape(s_row["Section"])} ({total_cnt} 片)'
            f'</div>'
            f'<div style="font-size: 12px; color: #ced4da; margin-bottom: 4px;">{desc_txt}</div>'
            f'{wafer_lines_html}'
            f'</div></div>'
        )

    svg_parts.append('</svg>')

    hold_summary_html = ""
    if not df_items.empty:
        df_holds = df_items[df_items["Status"] == "Hold Wafer"]
        if not df_holds.empty:
            hold_cards = []
            for _, hrow in df_holds.iterrows():
                st_disp = f"{hrow['Step_Label']} ({hrow['Step']})" if hrow['Step_Label'] != hrow['Step'] else hrow['Step']
                h_note = html_lib.escape(hrow["Hold_Note"]) if hrow["Hold_Note"] else "無備註"
                hold_cards.append(
                    f'<div style="margin: 4px 0; font-size: 14px; line-height: 1.5;">'
                    f'<span style="color: #92278f; font-weight: bold;">● Step {html_lib.escape(st_disp)}</span> ｜ '
                    f'<b>{html_lib.escape(hrow["Shuttle"])} ({html_lib.escape(hrow["Wafer ID"])})</b> '
                    f'<span style="color: #6c757d; font-size: 12.5px;">[{html_lib.escape(hrow.get("Tech_Cat", ""))}]</span> — '
                    f'<span style="color: #c92a2a; font-weight: bold;">Hold Note: {h_note}</span>'
                    f'</div>'
                )
            hold_summary_html = (
                '<div style="background-color: #f8f0fc; border-left: 4px solid #92278f; padding: 10px 16px; border-radius: 4px; margin: 10px 0 14px 0;">'
                '<div style="font-weight: bold; color: #92278f; font-size: 15px; margin-bottom: 4px;">⚠️ Current Hold Lots (暫停在製清單)</div>'
                f'{"".join(hold_cards)}'
                '</div>'
            )

    chk_15_str = "" if is_tsv10_only else "checked"
    chk_10_str = "checked" if is_tsv10_only else ""

    if selected_tech_opt == "TSV1.0":
        bump_panel_inner = pf_svgs["bump_10"]
        dicing_panel_inner = pf_svgs["dicing_10"]
    elif selected_tech_opt != "All Tech.":
        bump_panel_inner = pf_svgs["bump_15"]
        dicing_panel_inner = pf_svgs["dicing_15"]
    else:
        bump_panel_inner = (
            f'<input type="radio" name="pf_bump_ver" id="pf_bump_v15" class="pf-rad" {chk_15_str}>'
            f'<input type="radio" name="pf_bump_ver" id="pf_bump_v10" class="pf-rad" {chk_10_str}>'
            '<div class="pf-ver-bar">'
            '<span style="font-size:13px; font-weight:bold; color:#495057;">選擇製程版本：</span>'
            '<label for="pf_bump_v15" class="pf-ver-lbl">TSV1.5 / TSV2.0 版本 (With T-Pad, Step 93~106)</label>'
            '<label for="pf_bump_v10" class="pf-ver-lbl">TSV1.0 版本 (Without T-Pad, Step 69~82)</label>'
            '</div>'
            f'<div class="pf-sub-svg pf-bump-svg-15">{pf_svgs["bump_15"]}</div>'
            f'<div class="pf-sub-svg pf-bump-svg-10">{pf_svgs["bump_10"]}</div>'
        )
        dicing_panel_inner = (
            f'<input type="radio" name="pf_dice_ver" id="pf_dice_v15" class="pf-rad" {chk_15_str}>'
            f'<input type="radio" name="pf_dice_ver" id="pf_dice_v10" class="pf-rad" {chk_10_str}>'
            '<div class="pf-ver-bar">'
            '<span style="font-size:13px; font-weight:bold; color:#495057;">選擇製程版本：</span>'
            '<label for="pf_dice_v15" class="pf-ver-lbl">TSV1.5 / TSV2.0 版本 (With T-Pad, Step 107~116)</label>'
            '<label for="pf_dice_v10" class="pf-ver-lbl">TSV1.0 版本 (Without T-Pad, Step 83~92)</label>'
            '</div>'
            f'<div class="pf-sub-svg pf-dice-svg-15">{pf_svgs["dicing_15"]}</div>'
            f'<div class="pf-sub-svg pf-dice-svg-10">{pf_svgs["dicing_10"]}</div>'
        )

    frontside_panel_html = "" if is_frontside_na else f'<div class="pf-flow-panel pf-panel-frontside">{pf_svgs["frontside"]}</div>'
    tpad_panel_html = "" if is_tsv10_only else f'<div class="pf-flow-panel pf-panel-cu_pad">{pf_svgs["cu_pad"]}</div>'

    ksr_interactive_html = (
        '<style>'
        '.pf-rad { display: none !important; }'
        '.ksr-wrap { position: relative; width: 100%; background: #ffffff; border: 1px solid #e9ecef; border-radius: 8px; padding: 14px 10px 18px 10px; margin-bottom: 8px; box-shadow: 0 1px 3px rgba(0,0,0,0.04); }'
        '.ksr-stage { position: relative; width: 100%; min-width: 880px; }'
        '.ksr-sec-hit { position: absolute; cursor: pointer; z-index: 15; border-radius: 6px; transition: background 0.15s ease; }'
        '.ksr-sec-hit:hover { background: rgba(13, 110, 253, 0.09); }'
        '.hit-close-sec_frontside, .hit-close-sec_w2w, .hit-close-sec_etch, .hit-close-sec_cu_ecp, .hit-close-sec_cu_pad, .hit-close-sec_bump, .hit-close-sec_dicing { display: none; }'
        '#pf_rad_sec_frontside:checked ~ .ksr-wrap .hit-open-sec_frontside { display: none; }'
        '#pf_rad_sec_frontside:checked ~ .ksr-wrap .hit-close-sec_frontside { display: block; background: rgba(13, 110, 253, 0.12); }'
        '#pf_rad_sec_frontside:checked ~ .ksr-wrap .sec-svg-txt-sec_frontside { fill: #0d6efd !important; font-weight: bold; }'
        '#pf_rad_sec_w2w:checked ~ .ksr-wrap .hit-open-sec_w2w { display: none; }'
        '#pf_rad_sec_w2w:checked ~ .ksr-wrap .hit-close-sec_w2w { display: block; background: rgba(13, 110, 253, 0.12); }'
        '#pf_rad_sec_w2w:checked ~ .ksr-wrap .sec-svg-txt-sec_w2w { fill: #0d6efd !important; font-weight: bold; }'
        '#pf_rad_sec_etch:checked ~ .ksr-wrap .hit-open-sec_etch { display: none; }'
        '#pf_rad_sec_etch:checked ~ .ksr-wrap .hit-close-sec_etch { display: block; background: rgba(13, 110, 253, 0.12); }'
        '#pf_rad_sec_etch:checked ~ .ksr-wrap .sec-svg-txt-sec_etch { fill: #0d6efd !important; font-weight: bold; }'
        '#pf_rad_sec_cu_ecp:checked ~ .ksr-wrap .hit-open-sec_cu_ecp { display: none; }'
        '#pf_rad_sec_cu_ecp:checked ~ .ksr-wrap .hit-close-sec_cu_ecp { display: block; background: rgba(13, 110, 253, 0.12); }'
        '#pf_rad_sec_cu_ecp:checked ~ .ksr-wrap .sec-svg-txt-sec_cu_ecp { fill: #0d6efd !important; font-weight: bold; }'
        '#pf_rad_sec_cu_pad:checked ~ .ksr-wrap .hit-open-sec_cu_pad { display: none; }'
        '#pf_rad_sec_cu_pad:checked ~ .ksr-wrap .hit-close-sec_cu_pad { display: block; background: rgba(13, 110, 253, 0.12); }'
        '#pf_rad_sec_cu_pad:checked ~ .ksr-wrap .sec-svg-txt-sec_cu_pad { fill: #0d6efd !important; font-weight: bold; }'
        '#pf_rad_sec_bump:checked ~ .ksr-wrap .hit-open-sec_bump { display: none; }'
        '#pf_rad_sec_bump:checked ~ .ksr-wrap .hit-close-sec_bump { display: block; background: rgba(13, 110, 253, 0.12); }'
        '#pf_rad_sec_bump:checked ~ .ksr-wrap .sec-svg-txt-sec_bump { fill: #0d6efd !important; font-weight: bold; }'
        '#pf_rad_sec_dicing:checked ~ .ksr-wrap .hit-open-sec_dicing { display: none; }'
        '#pf_rad_sec_dicing:checked ~ .ksr-wrap .hit-close-sec_dicing { display: block; background: rgba(13, 110, 253, 0.12); }'
        '#pf_rad_sec_dicing:checked ~ .ksr-wrap .sec-svg-txt-sec_dicing { fill: #0d6efd !important; font-weight: bold; }'
        '.ksr-hit { position: absolute; cursor: pointer; z-index: 10; outline: none; -webkit-tap-highlight-color: transparent; }'
        '.ksr-hit:hover, .ksr-hit:focus, .ksr-hit:active { background: rgba(13, 110, 253, 0.1); border-radius: 4px; }'
        '.ksr-tip { display: none; position: absolute; bottom: 102%; min-width: 220px; max-width: 340px; background: rgba(33, 37, 41, 0.96); color: #ffffff; padding: 10px 14px; border-radius: 6px; font-size: 12.5px; white-space: nowrap; z-index: 999; box-shadow: 0 4px 14px rgba(0,0,0,0.25); pointer-events: none; line-height: 1.45; }'
        '.ksr-hit:hover .ksr-tip, .ksr-hit:focus .ksr-tip, .ksr-hit:active .ksr-tip { display: block; }'
        '.pf-flow-panel { display: none; width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; padding: 14px 4px 8px 4px; margin-top: 6px; background: transparent; border: none; }'
        '#pf_rad_sec_frontside:checked ~ .pf-panel-frontside { display: block; }'
        '#pf_rad_sec_w2w:checked ~ .pf-panel-bonding { display: block; }'
        '#pf_rad_sec_etch:checked ~ .pf-panel-etch { display: block; }'
        '#pf_rad_sec_cu_ecp:checked ~ .pf-panel-cu_ecp { display: block; }'
        '#pf_rad_sec_cu_pad:checked ~ .pf-panel-cu_pad { display: block; }'
        '#pf_rad_sec_bump:checked ~ .pf-panel-bump { display: block; }'
        '#pf_rad_sec_dicing:checked ~ .pf-panel-dicing { display: block; }'
        '.pf-ver-bar { display: flex; gap: 8px; align-items: center; margin-bottom: 12px; flex-wrap: wrap; }'
        '.pf-ver-lbl { cursor: pointer; padding: 5px 14px; border-radius: 20px; border: 1px solid #ced4da; background: #f8f9fa; color: #495057; font-size: 13px; font-weight: bold; transition: all 0.15s ease; user-select: none; }'
        '.pf-ver-lbl:hover { background: #e9ecef; }'
        '.pf-sub-svg { display: none; }'
        '#pf_bump_v15:checked ~ .pf-ver-bar label[for="pf_bump_v15"], #pf_bump_v10:checked ~ .pf-ver-bar label[for="pf_bump_v10"], '
        '#pf_dice_v15:checked ~ .pf-ver-bar label[for="pf_dice_v15"], #pf_dice_v10:checked ~ .pf-ver-bar label[for="pf_dice_v10"] '
        '{ background: #0d6efd; color: #ffffff; border-color: #0d6efd; }'
        '#pf_bump_v15:checked ~ .pf-bump-svg-15 { display: block; }'
        '#pf_bump_v10:checked ~ .pf-bump-svg-10 { display: block; }'
        '#pf_dice_v15:checked ~ .pf-dice-svg-15 { display: block; }'
        '#pf_dice_v10:checked ~ .pf-dice-svg-10 { display: block; }'
        '@media screen and (max-width: 920px) {'
        '  .ksr-wrap { overflow-x: auto; -webkit-overflow-scrolling: touch; padding-top: 75px; }'
        '}'
        '</style>'
        '<div>'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_none" class="pf-rad">'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_sec_frontside" class="pf-rad">'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_sec_w2w" class="pf-rad">'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_sec_etch" class="pf-rad">'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_sec_cu_ecp" class="pf-rad">'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_sec_cu_pad" class="pf-rad">'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_sec_bump" class="pf-rad">'
        '<input type="radio" name="ksr_pf_sel" id="pf_rad_sec_dicing" class="pf-rad">'
        '<div class="mobile-swipe-hint">📱 手機可左右滑動圖表；輕點長條看 Wafer 明細，輕點上方區間名稱顯示 Process Flow</div>'
        f'<div class="ksr-wrap"><div class="ksr-stage">{"".join(svg_parts)}{"".join(sec_click_labels)}{"".join(overlay_divs)}</div></div>'
        '<div style="font-size: 12.5px; color: #6c757d; margin-bottom: 8px;">'
        '💡 提示：滑鼠移至長條上可檢視 Shuttle / Wafer ID；<b>直接點擊圖表上方的區間名稱（如 Frontside Process、W2W Bonding &amp; Grinding、Bump Process 等）</b>即可在下方展開對應 Process Flow（再次點擊可收合）。'
        '</div>'
        f'{hold_summary_html}'
        f'{frontside_panel_html}'
        f'<div class="pf-flow-panel pf-panel-bonding">{pf_svgs["bonding"]}</div>'
        f'<div class="pf-flow-panel pf-panel-etch">{pf_svgs["etch"]}</div>'
        f'<div class="pf-flow-panel pf-panel-cu_ecp">{pf_svgs["cu_ecp"]}</div>'
        f'{tpad_panel_html}'
        f'<div class="pf-flow-panel pf-panel-bump">{bump_panel_inner}</div>'
        f'<div class="pf-flow-panel pf-panel-dicing">{dicing_panel_inner}</div>'
        '</div>'
    )

    st.markdown(ksr_interactive_html, unsafe_allow_html=True)

# =========================================================================
# 2.8 Case Center 機台匹配、雲端機況讀取與 NotePad 彈出編輯視窗
# =========================================================================
def _match_route_tool_to_canonical(raw_tool_str):
    t_raw = str(raw_tool_str).strip()
    if not t_raw:
        return ""
    t_up = re.sub(r"\s+", " ", t_raw.upper())
    if "MUTI-METER" in t_up or "MULTI-METER" in t_up or "MULTIMETER" in t_up:
        return "Multi-meter"
    if "FILM LAMINATOR" in t_up:
        return "Film Laminator"
    if "TSV OM" in t_up:
        return "TSV OM"
    sorted_tools = sorted(CASE_CENTER_TOOLS, key=lambda x: len(x[1]), reverse=True)
    for _, tid, _ in sorted_tools:
        tid_up = tid.upper()
        if tid_up == "OM":
            if t_up == "OM" or re.search(r"(?<![A-Z0-9\s])OM(?![A-Z0-9])", t_up):
                if "TSV" not in t_up and "3D" not in t_up:
                    return "OM"
        elif tid_up in t_up:
            return tid
    return t_raw

def _format_hours_str(val):
    s = str(val).strip()
    if not s:
        return "0"
    try:
        f = float(s)
        if f <= 0:
            return "0"
        if abs(f - round(f)) < 1e-6:
            return str(int(round(f)))
        return f"{f:.1f}".rstrip("0").rstrip(".")
    except Exception:
        return s

CASE_COLOR_MAP = {
    "red": ("🔴 紅字", "#d93025"),
    "blue": ("🔵 藍字", "#0d6efd"),
    "green": ("🟢 綠字", "#198754"),
    "orange": ("🟠 橘字", "#e65100"),
    "purple": ("🟣 紫字", "#8e24aa"),
    "bg-yellow": ("🟨 黃底高亮", "BG:#fff3cd;FG:#664d03"),
    "bg-red": ("🟥 紅底警示", "BG:#ffe3e3;FG:#c92a2a"),
}

def strip_case_rich_tags(raw_text):
    """供 PPT 週報匯出或純文字摘要使用：自動移除狀態前綴、Others 區塊、顏色、粗體與貼圖標記，保留乾淨純文字"""
    s = re.sub(r"\[OTHERS\](.*?)\[/OTHERS\]", "", str(raw_text or ""), flags=re.DOTALL | re.IGNORECASE)
    s = re.sub(r"\s*\[DTS:[^\]]*\]\s*", "\n", s, flags=re.IGNORECASE)
    s = re.sub(r"^\s*\[STATE:(UP|DACT|PM)\]\s*", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\[img\](.+?)\[/img\]", "[附圖]", s, flags=re.DOTALL | re.IGNORECASE)
    for _ in range(3):
        s = re.sub(r"\*\*(.+?)\*\*", r"\1", s, flags=re.DOTALL)
        s = re.sub(r"\[b\](.+?)\[/b\]", r"\1", s, flags=re.DOTALL | re.IGNORECASE)
        s = re.sub(
            r"\[(red|blue|green|orange|purple|bg-yellow|bg-red)\](.+?)\[/\1\]",
            r"\2",
            s,
            flags=re.DOTALL | re.IGNORECASE,
        )
    return s

def extract_case_last_line(raw_text):
    """擷取 Case Center 機台紀錄中最後一行有效純文字（自動忽略狀態前綴、Others 區塊、貼圖標籤與空白行）"""
    raw_s = re.sub(r"\[OTHERS\](.*?)\[/OTHERS\]", "", str(raw_text or ""), flags=re.DOTALL | re.IGNORECASE)
    raw_s = re.sub(r"\s*\[DTS:[^\]]*\]\s*", "\n", raw_s, flags=re.IGNORECASE)
    has_img = bool(re.search(r"\[img\](.+?)\[/img\]", raw_s, flags=re.DOTALL | re.IGNORECASE))
    s = re.sub(r"^\s*\[STATE:(UP|DACT|PM)\]\s*", "", raw_s, flags=re.IGNORECASE)
    s = re.sub(r"\[img\](.+?)\[/img\]", "", s, flags=re.DOTALL | re.IGNORECASE)
    for _ in range(3):
        s = re.sub(r"\*\*(.+?)\*\*", r"\1", s, flags=re.DOTALL)
        s = re.sub(r"\[b\](.+?)\[/b\]", r"\1", s, flags=re.DOTALL | re.IGNORECASE)
        s = re.sub(
            r"\[(red|blue|green|orange|purple|bg-yellow|bg-red)\](.+?)\[/\1\]",
            r"\2",
            s,
            flags=re.DOTALL | re.IGNORECASE,
        )
    lines = [ln.strip() for ln in s.splitlines() if ln.strip()]
    if lines:
        return lines[-1]
    return "[附圖]" if has_img else ""

def render_case_rich_html(raw_text):
    """將機台紀錄中的換行、**粗體**、[red]...[/red] 顏色標記與 [img]...[/img] 貼上截圖安全轉為多行 HTML"""
    s = html_lib.escape(str(raw_text or "").strip())
    if not s:
        return "<span style='color:#adb5bd;'>—</span>"

    def _img_repl(m):
        url_escaped = m.group(1).strip()
        if url_escaped.lower().startswith(("https://", "http://", "data:image/")):
            return (
                f"<div style='margin:6px 0;'>"
                f"<a class='cc-no-row-open' href='{url_escaped}' target='_blank' title='點擊於新分頁放大檢視原圖'>"
                f"<img class='cc-no-row-open' src='{url_escaped}' style='max-width:340px; max-height:220px; border-radius:6px; "
                f"border:1px solid #ced4da; box-shadow:0 2px 6px rgba(0,0,0,0.08); cursor:zoom-in; display:inline-block;' />"
                f"</a></div>"
            )
        return m.group(0)

    s = re.sub(r"\[img\](.+?)\[/img\]", _img_repl, s, flags=re.DOTALL | re.IGNORECASE)

    for _ in range(3):
        s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s, flags=re.DOTALL)
        s = re.sub(r"\[b\](.+?)\[/b\]", r"<b>\1</b>", s, flags=re.DOTALL | re.IGNORECASE)
        for tag_k, (_, style_v) in CASE_COLOR_MAP.items():
            if style_v.startswith("BG:"):
                parts = dict(item.split(":") for item in style_v.split(";"))
                css_str = (
                    f"background-color:{parts['BG']}; color:{parts['FG']}; "
                    f"padding:1px 6px; border-radius:4px; font-weight:600;"
                )
            else:
                css_str = f"color:{style_v};"
            pattern = rf"\[{re.escape(tag_k)}\](.+?)\[/{re.escape(tag_k)}\]"
            s = re.sub(pattern, rf"<span style='{css_str}'>\1</span>", s, flags=re.DOTALL | re.IGNORECASE)

    return s.replace("\n", "<br>")

def _upload_pasted_b64_to_freeimage(data_url_str):
    """將剪貼簿貼上的 Base64 截圖上傳至圖床回傳短網址；若外部圖床連線受阻則自動降級使用壓縮 Data URL"""
    raw_s = str(data_url_str or "").strip()
    if not raw_s:
        return ""
    b64_part = raw_s.split(",", 1)[1] if "," in raw_s else raw_s
    try:
        img_bytes = base64.b64decode(b64_part)
        payload = {"key": "6d207e02198a847aa98d0a2a901485a5", "action": "upload", "format": "json"}
        files = {"source": ("clipboard.jpg", img_bytes, "image/jpeg")}
        res = requests.post("https://freeimage.host/api/1/upload", data=payload, files=files, timeout=20)
        if res.status_code == 200:
            j = res.json()
            url_out = j.get("image", {}).get("url", "")
            if url_out:
                return url_out
    except Exception:
        pass
    if len(raw_s) < 45000 and raw_s.startswith("data:image/"):
        return raw_s
    return ""

def _resolve_pasted_images_before_save(raw_record_text):
    """在按下『儲存機況至雲端後台』時，統一將內嵌的 [img]data:image/...[/img] 轉上傳為乾淨雲端短網址"""
    s = str(raw_record_text or "")
    if "data:image/" not in s.lower():
        return s

    def _repl(m):
        inner = m.group(1).strip()
        if inner.lower().startswith("data:image/"):
            url_up = _upload_pasted_b64_to_freeimage(inner)
            if url_up:
                return f"[img]{url_up}[/img]"
        return m.group(0)

    return re.sub(r"\[img\](.+?)\[/img\]", _repl, s, flags=re.DOTALL | re.IGNORECASE)

def extract_tool_history_entries_from_case_df(df_c_in, target_db_key, curr_case_info=None):
    """
    從 case_center 分頁擷取指定機台 (`target_db_key`) 的所有歷史編輯快照 (`TOOL_HIST::<DB_KEY>::*`)，依時間由新到舊排序。
    若現有線上紀錄尚未在歷史快照中（例如升級前已存在之舊紀錄），亦自動納為基準版本顯示。
    """
    target_u = str(target_db_key or "").strip().upper()
    entries = []
    if df_c_in is not None and not df_c_in.empty and target_u:
        tid_c = next((c for c in df_c_in.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        down_c = next((c for c in df_c_in.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        hrs_c = next((c for c in df_c_in.columns if "hours" in str(c).lower() or "時數" in str(c)), "Downtime Hours")
        rec_c = next((c for c in df_c_in.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        upd_c = next((c for c in df_c_in.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")
        st_c = next((c for c in df_c_in.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        oth_c = next((c for c in df_c_in.columns if "other" in str(c).lower() or "其他" in str(c)), "")

        for row_ord, (_, crow) in enumerate(df_c_in.iterrows()):
            raw_tid = str(crow.get(tid_c, "")).strip()
            if not is_tool_history_db_key(raw_tid):
                continue
            if parse_tool_history_parent_key(raw_tid) != target_u:
                continue
            had_d = str(crow.get(down_c, "")).strip().upper() in ["TRUE", "1", "YES", "Y", "DOWN"]
            hrs_s = _format_hours_str(crow.get(hrs_c, "0"))
            upd_s = str(crow.get(upd_c, "")).strip()
            exp_st = str(crow.get(st_c, "")).strip() if st_c else ""
            exp_oth = str(crow.get(oth_c, "")).strip() if oth_c else ""
            st_p, clean_rec_p, clean_oth_p = extract_tool_state_record_and_others(
                crow.get(rec_c, ""), explicit_status=exp_st, explicit_others=exp_oth, had_downtime=had_d
            )
            dt_obj = _ppt_parse_dt(upd_s)
            entries.append({
                "sort_ts": dt_obj.timestamp() if dt_obj is not None else 0.0,
                "row_ord": row_ord,
                "updated_at": upd_s or "—",
                "tool_state": st_p,
                "had_downtime": had_d,
                "downtime_hours": hrs_s,
                "tool_record": clean_rec_p,
                "others_record": clean_oth_p,
                "is_baseline": False,
            })

    entries.sort(key=lambda x: (x["sort_ts"], x["row_ord"]), reverse=True)

    if isinstance(curr_case_info, dict) and (
        str(curr_case_info.get("updated_at", "")).strip()
        or str(curr_case_info.get("tool_record", "")).strip()
        or str(curr_case_info.get("others_record", "")).strip()
    ):
        c_upd = str(curr_case_info.get("updated_at", "")).strip()
        c_rec = str(curr_case_info.get("tool_record", "")).strip()
        c_oth = str(curr_case_info.get("others_record", "")).strip()
        c_st = str(curr_case_info.get("tool_state", "UP")).strip().upper()
        c_hd = bool(curr_case_info.get("had_downtime", False))
        c_hrs = _format_hours_str(curr_case_info.get("downtime_hours", "0"))
        already_captured = any(
            (e["updated_at"] == c_upd and e["tool_record"] == c_rec and e["others_record"] == c_oth and e["tool_state"] == c_st)
            for e in entries
        )
        if not already_captured:
            dt_c = _ppt_parse_dt(c_upd)
            entries.append({
                "sort_ts": dt_c.timestamp() if dt_c is not None else 0.0,
                "row_ord": -1,
                "updated_at": c_upd or "現有雲端版本",
                "tool_state": c_st if c_st in ("UP", "DACT", "PM") else "UP",
                "had_downtime": c_hd,
                "downtime_hours": c_hrs,
                "tool_record": c_rec,
                "others_record": c_oth,
                "is_baseline": True,
            })
            entries.sort(key=lambda x: (x["sort_ts"], x["row_ord"]), reverse=True)

    return entries

def _toggle_case_notepad_history_flag(flag_key):
    st.session_state[flag_key] = not bool(st.session_state.get(flag_key, False))

def _apply_tool_hist_snapshot_to_editor(db_key, snap_dict):
    st.session_state[f"cc_notepad_txt_{db_key}"] = str(snap_dict.get("tool_record", "")).strip()
    st.session_state[f"cc_others_txt_{db_key}"] = str(snap_dict.get("others_record", "")).strip()
    st_v = str(snap_dict.get("tool_state", "UP")).strip().upper()
    if st_v in ("UP", "DACT", "PM"):
        st.session_state[f"cc_state_sel_{db_key}"] = st_v
    hd_v = bool(snap_dict.get("had_downtime", False))
    st.session_state[f"cc_down_chk_{db_key}"] = hd_v
    try:
        st.session_state[f"cc_down_hrs_{db_key}"] = float(snap_dict.get("downtime_hours", 0.0) or 0.0)
    except Exception:
        st.session_state[f"cc_down_hrs_{db_key}"] = 0.0

@make_auto_dismiss_dialog("📝 機台紀錄 NotePad (Tool Status & Log)", width="large")
def show_case_notepad_dialog(mod_name, tool_id, tool_name, db_key, wip_wafers_info, curr_case_info):
    df_cc_hist, _ = fetch_route_data_via_csv("case_center")
    hist_entries = extract_tool_history_entries_from_case_df(df_cc_hist, db_key, curr_case_info=curr_case_info)
    hist_flag_key = f"cc_show_hist_{db_key}"
    show_hist_now = bool(st.session_state.get(hist_flag_key, False))

    hdr_c1, hdr_c2 = st.columns([3.05, 1.35], vertical_alignment="center")
    with hdr_c1:
        st.markdown(
            f"<div style='font-size: 18px; font-weight: bold; color: #0d6efd; margin-bottom: 4px;'>"
            f"🔧 [{html_lib.escape(mod_name)}] {html_lib.escape(tool_id)} — {html_lib.escape(tool_name)}"
            f"</div>",
            unsafe_allow_html=True,
        )
        upd_time = str(curr_case_info.get("updated_at", "")).strip()
        if upd_time:
            st.caption(f"🕒 最後更新時間：{upd_time}")
    with hdr_c2:
        hist_btn_lbl = "🔼 收合歷史編輯紀錄" if show_hist_now else f"📜 查看歷史編輯紀錄 ({len(hist_entries)})"
        st.button(
            hist_btn_lbl,
            key=f"cc_toggle_hist_btn_{db_key}",
            use_container_width=True,
            on_click=_toggle_case_notepad_history_flag,
            args=(hist_flag_key,),
        )

    if wip_wafers_info:
        wip_tags = "、".join([f"`{w['wid']}` (Step {w['step']}: {w['desc']})" for w in wip_wafers_info])
        st.info(f"📍 **當站共用 WIP 晶圓 ({len(wip_wafers_info)} 片)：** {wip_tags}")
    else:
        st.caption("📍 目前無晶圓停留於此機台 (WIP: 0)")

    if show_hist_now:
        try:
            hist_box = st.container(border=True)
        except TypeError:
            hist_box = st.container()
        with hist_box:
            st.markdown(
                f"<div style='font-size:14.5px; font-weight:bold; color:#123552; margin-bottom:4px;'>"
                f"📜 機台歷史編輯紀錄時間軸（共 {len(hist_entries)} 筆，依時間由新到舊排列）</div>",
                unsafe_allow_html=True,
            )
            if not hist_entries:
                st.caption("目前尚無此機台的歷史編輯紀錄。每次點擊下方『儲存機況至雲端後台』即會自動留存版本快照。")
            else:
                st_badge_style_map = {
                    "UP": ("#d3f9d8", "#2b8a3e"),
                    "DACT": ("#ffe3e3", "#c92a2a"),
                    "PM": ("#fff3bf", "#e67700"),
                }
                for h_idx, h_ent in enumerate(hist_entries, start=1):
                    st_c_code = h_ent["tool_state"]
                    bg_b, fg_b = st_badge_style_map.get(st_c_code, ("#f1f3f5", "#495057"))
                    latest_tag = " <span style='color:#0d6efd; font-size:11.5px;'>(目前最新版本)</span>" if h_idx == 1 else ""
                    down_tag = (
                        f" ｜ <span style='color:#c92a2a; font-weight:bold;'>本週停機: {html_lib.escape(str(h_ent['downtime_hours']))} hr</span>"
                        if (h_ent.get("had_downtime") or float(h_ent.get("downtime_hours") or 0) > 0)
                        else ""
                    )
                    hc_l, hc_r = st.columns([3.3, 1.05], vertical_alignment="center")
                    with hc_l:
                        st.markdown(
                            f"<div style='font-size:13px; margin-top:4px;'>"
                            f"<b>#{len(hist_entries) - h_idx + 1}</b> ｜ 🕒 <b>{html_lib.escape(h_ent['updated_at'])}</b> "
                            f"<span style='background:{bg_b}; color:{fg_b}; padding:1px 8px; border-radius:10px; font-weight:bold; font-size:11.5px; margin-left:4px;'>{html_lib.escape(st_c_code)}</span>"
                            f"{down_tag}{latest_tag}</div>",
                            unsafe_allow_html=True,
                        )
                    with hc_r:
                        st.button(
                            "↩️ 載入至編輯框",
                            key=f"cc_restore_hist_{db_key}_{h_idx}",
                            use_container_width=True,
                            on_click=_apply_tool_hist_snapshot_to_editor,
                            args=(db_key, h_ent),
                        )
                    rec_rich = render_case_rich_html(h_ent.get("tool_record", ""))
                    oth_rich = render_case_rich_html(h_ent.get("others_record", ""))
                    st.markdown(
                        f"<div style='display:grid; grid-template-columns: 1.85fr 1.15fr; gap:10px; margin:4px 0 10px 0;'>"
                        f"<div style='border:1px solid #e9ecef; border-radius:6px; padding:8px 10px; background:#f8f9fa; font-size:13px; line-height:1.65; word-break:break-word;'>"
                        f"<div style='font-size:11.5px; font-weight:bold; color:#6c757d; margin-bottom:3px;'>📝 機台紀錄</div>{rec_rich}</div>"
                        f"<div style='border:1px solid #e9ecef; border-radius:6px; padding:8px 10px; background:#f8f9fa; font-size:13px; line-height:1.65; word-break:break-word;'>"
                        f"<div style='font-size:11.5px; font-weight:bold; color:#6c757d; margin-bottom:3px;'>📌 Others</div>{oth_rich}</div>"
                        f"</div>",
                        unsafe_allow_html=True,
                    )

    st.markdown("---")
    c_st, c_dt1, c_dt2 = st.columns([1.15, 1.35, 1.5], vertical_alignment="center")
    default_down = bool(curr_case_info.get("had_downtime", False))
    default_state = str(curr_case_info.get("tool_state", "DACT" if default_down else "UP")).strip().upper()
    if default_state not in ("UP", "DACT", "PM"):
        default_state = "UP"
    try:
        default_hrs = float(curr_case_info.get("downtime_hours", 0.0) or 0.0)
    except Exception:
        default_hrs = 0.0

    with c_st:
        state_opts = ["UP", "DACT", "PM"]
        picked_state = st.selectbox(
            "🚦 目前機況 (Tool Status)",
            options=state_opts,
            index=state_opts.index(default_state),
            key=f"cc_state_sel_{db_key}",
        )
    with c_dt1:
        had_down = st.checkbox(
            "⚠️ 本週曾停機 (This Week Downtime)",
            value=(True if picked_state == "DACT" else default_down),
            key=f"cc_down_chk_{db_key}",
        )
    with c_dt2:
        down_hrs = st.number_input(
            "本週累計停機時數 (Hours)",
            min_value=0.0,
            max_value=168.0,
            value=default_hrs if had_down else 0.0,
            step=0.5,
            format="%.1f",
            disabled=(not had_down),
            key=f"cc_down_hrs_{db_key}",
        )

    st.markdown("**📋 機台紀錄 & Others NotePad（Enter 換行即獨立成行；點選任一輸入框皆可直接按 `Ctrl+V` 貼截圖或反白套用顏色粗體）**")
    txt_key = f"cc_notepad_txt_{db_key}"
    oth_key = f"cc_others_txt_{db_key}"
    if txt_key not in st.session_state:
        st.session_state[txt_key] = str(curr_case_info.get("tool_record", "")).strip()
    if oth_key not in st.session_state:
        st.session_state[oth_key] = str(curr_case_info.get("others_record", "")).strip()

    # 純前端 0 重繪貼圖與樣式插入機制：支援「機台紀錄」與「Others」雙輸入框自動追蹤焦點，貼圖時絕不閃退！
    components.html(
        r"""
        <div id="cc_toolbar" style="display:flex; flex-wrap:wrap; gap:6px; align-items:center; font-family:'Microsoft JhengHei',sans-serif; padding:2px 0; user-select:none;">
            <span style="font-size:12.5px; color:#495057; font-weight:bold;">標示樣式：</span>
            <button type="button" data-open="**" data-close="**" data-sample="粗體文字" style="cursor:pointer; padding:4px 11px; border:1px solid #adb5bd; border-radius:5px; background:#f8f9fa; color:#212529; font-weight:900; font-size:13px;">B 粗體</button>
            <button type="button" data-open="[red]" data-close="[/red]" data-sample="紅字重點" style="cursor:pointer; padding:4px 10px; border:1px solid #f5c2c7; border-radius:5px; background:#fff5f5; color:#d93025; font-weight:bold; font-size:13px;">🔴 紅字</button>
            <button type="button" data-open="[blue]" data-close="[/blue]" data-sample="藍字進度" style="cursor:pointer; padding:4px 10px; border:1px solid #b6d4fe; border-radius:5px; background:#e7f1ff; color:#0d6efd; font-weight:bold; font-size:13px;">🔵 藍字</button>
            <button type="button" data-open="[green]" data-close="[/green]" data-sample="綠字復歸" style="cursor:pointer; padding:4px 10px; border:1px solid #badbcc; border-radius:5px; background:#d1e7dd; color:#198754; font-weight:bold; font-size:13px;">🟢 綠字</button>
            <button type="button" data-open="[orange]" data-close="[/orange]" data-sample="橘字注意" style="cursor:pointer; padding:4px 10px; border:1px solid #ffe69c; border-radius:5px; background:#fff3cd; color:#e65100; font-weight:bold; font-size:13px;">🟠 橘字</button>
            <button type="button" data-open="[purple]" data-close="[/purple]" data-sample="紫字標記" style="cursor:pointer; padding:4px 10px; border:1px solid #e2d9f3; border-radius:5px; background:#f3f0ff; color:#8e24aa; font-weight:bold; font-size:13px;">🟣 紫字</button>
            <button type="button" data-open="[bg-yellow]" data-close="[/bg-yellow]" data-sample="黃底高亮" style="cursor:pointer; padding:4px 10px; border:1px solid #ffecb5; border-radius:5px; background:#fff3cd; color:#664d03; font-weight:bold; font-size:13px;">🟨 黃底</button>
            <button type="button" data-open="[bg-red]" data-close="[/bg-red]" data-sample="紅底警示" style="cursor:pointer; padding:4px 10px; border:1px solid #f5c2c7; border-radius:5px; background:#ffe3e3; color:#c92a2a; font-weight:bold; font-size:13px;">🟥 紅底</button>
            <button type="button" data-action="clear" style="cursor:pointer; padding:4px 10px; border:1px solid #dee2e6; border-radius:5px; background:#ffffff; color:#6c757d; font-size:12.5px;">🧹 清除選取樣式</button>
            <button type="button" data-action="del-img" style="cursor:pointer; padding:4px 10px; border:1px solid #ffc9c9; border-radius:5px; background:#fff5f5; color:#c92a2a; font-size:12.5px; font-weight:bold;">🖼️ 移除最後貼圖</button>
            <span id="cc_paste_status" style="font-size:12px; color:#0b7285; background:#e3fafc; border:1px solid #99e9f2; border-radius:5px; padding:4px 9px; font-weight:600;">📋 截圖後在下方任一輸入框直接按 Ctrl+V 即可貼圖</span>
        </div>
        <script>
        (function() {
            const pWin = window.parent;
            const pDoc = pWin.document;
            let activeTa = null;
            let savedRange = { start: 0, end: 0 };
            const statusBadge = document.getElementById('cc_paste_status');

            function getDialogTextareas() {
                const dlg = pDoc.querySelector('div[role="dialog"]') || pDoc.querySelector('[data-testid="stDialog"]');
                if (dlg) {
                    return Array.from(dlg.querySelectorAll('textarea'));
                }
                return Array.from(pDoc.querySelectorAll('textarea'));
            }

            function getActiveTextarea() {
                const tas = getDialogTextareas();
                if (!tas.length) return null;
                if (activeTa && tas.includes(activeTa)) return activeTa;
                activeTa = tas[0];
                return activeTa;
            }

            function recordSelFor(ta) {
                if (!ta) return;
                activeTa = ta;
                if (typeof ta.selectionStart === 'number' && typeof ta.selectionEnd === 'number') {
                    savedRange = { start: ta.selectionStart, end: ta.selectionEnd };
                }
            }

            function commitToStreamlit(ta, nextVal, newStart, newEnd) {
                ta.focus();
                const prevVal = ta.value;
                const proto = pWin.HTMLTextAreaElement ? pWin.HTMLTextAreaElement.prototype : HTMLTextAreaElement.prototype;
                const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                if (desc && desc.set) {
                    desc.set.call(ta, nextVal);
                } else {
                    ta.value = nextVal;
                }
                if (ta._valueTracker) {
                    ta._valueTracker.setValue(prevVal);
                }
                const EvInput = pWin.InputEvent || pWin.Event || Event;
                const EvBase = pWin.Event || Event;
                ta.dispatchEvent(new EvInput('input', { bubbles: true, cancelable: true }));
                ta.dispatchEvent(new EvBase('change', { bubbles: true, cancelable: true }));
                ta.setSelectionRange(newStart, newEnd);
                savedRange = { start: newStart, end: newEnd };
                ta.dispatchEvent(new EvBase('blur', { bubbles: true }));
                setTimeout(() => {
                    ta.focus();
                    ta.setSelectionRange(newStart, newEnd);
                }, 20);
            }

            function insertPastedImageInline(blob, ta) {
                if (statusBadge) {
                    statusBadge.textContent = '⏳ 正在載入剪貼簿截圖...';
                    statusBadge.style.background = '#fff3bf';
                    statusBadge.style.color = '#e67700';
                }
                const caret = (ta && typeof ta.selectionStart === 'number') ? ta.selectionStart : (ta ? (ta.value || '').length : 0);
                const reader = new FileReader();
                reader.onload = function(ev) {
                    const img = new Image();
                    img.onload = function() {
                        const maxDim = 860;
                        let w = img.width;
                        let h = img.height;
                        if (w > maxDim || h > maxDim) {
                            if (w >= h) {
                                h = Math.round(h * (maxDim / w));
                                w = maxDim;
                            } else {
                                w = Math.round(w * (maxDim / h));
                                h = maxDim;
                            }
                        }
                        const canvas = document.createElement('canvas');
                        canvas.width = w;
                        canvas.height = h;
                        const ctx = canvas.getContext('2d');
                        ctx.fillStyle = '#FFFFFF';
                        ctx.fillRect(0, 0, w, h);
                        ctx.drawImage(img, 0, 0, w, h);

                        let quality = 0.78;
                        let dataUrl = canvas.toDataURL('image/jpeg', quality);
                        while (dataUrl.length > 36000 && quality > 0.40) {
                            quality -= 0.12;
                            dataUrl = canvas.toDataURL('image/jpeg', quality);
                        }

                        const curVal = ta.value || '';
                        const pos = Math.max(0, Math.min(caret, curVal.length));
                        const before = curVal.substring(0, pos);
                        const after = curVal.substring(pos);
                        const leadNl = (before.length > 0 && !before.endsWith('\n')) ? '\n' : '';
                        const trailNl = (after.length > 0 && !after.startsWith('\n')) ? '\n' : '';
                        const imgMarkup = leadNl + '[img]' + dataUrl + '[/img]' + trailNl;
                        const nextVal = before + imgMarkup + after;
                        const nextPos = before.length + imgMarkup.length;

                        commitToStreamlit(ta, nextVal, nextPos, nextPos);

                        if (statusBadge) {
                            statusBadge.textContent = '✅ 截圖已貼上！(可於下方預覽區檢視，按儲存即同步雲端)';
                            statusBadge.style.background = '#d3f9d8';
                            statusBadge.style.color = '#2b8a3e';
                            setTimeout(() => {
                                statusBadge.textContent = '📋 截圖後在下方任一輸入框直接按 Ctrl+V 即可貼圖';
                                statusBadge.style.background = '#e3fafc';
                                statusBadge.style.color = '#0b7285';
                            }, 3500);
                        }
                    };
                    img.src = ev.target.result;
                };
                reader.readAsDataURL(blob);
            }

            function handleClipboardPasteEvent(e, taTarget) {
                const dlg = pDoc.querySelector('div[role="dialog"]') || pDoc.querySelector('[data-testid="stDialog"]');
                if (!dlg) return;
                const ta = taTarget || getActiveTextarea();
                if (!ta) return;
                const cd = e.clipboardData || (e.originalEvent && e.originalEvent.clipboardData);
                if (!cd) return;

                // 優先檢查是否為複製文字：Excel / PPT / Word / LINE / Teams 複製文字時常會同時在剪貼簿附帶一張預覽圖，
                // 只要剪貼簿內含有非空白純文字 (text/plain)，且 HTML 內並非單純複製 <img> 圖片元素，就一律當作文字正常貼上！
                let plainTxt = '';
                let htmlTxt = '';
                try {
                    plainTxt = cd.getData('text/plain') || '';
                    htmlTxt = cd.getData('text/html') || '';
                } catch (err) {}

                if (plainTxt && plainTxt.trim().length > 0) {
                    return; // 交還瀏覽器原生貼上純文字，絕不誤轉為圖片
                }
                if (htmlTxt && htmlTxt.trim().length > 0 && !/<img\b/i.test(htmlTxt)) {
                    return; // 無圖片標籤之富文本亦直接貼上文字
                }

                if (!cd.items) return;
                for (let i = 0; i < cd.items.length; i++) {
                    const item = cd.items[i];
                    if (item.type && item.type.indexOf('image') !== -1) {
                        const blob = item.getAsFile();
                        if (blob) {
                            e.preventDefault();
                            e.stopPropagation();
                            insertPastedImageInline(blob, ta);
                            return;
                        }
                    }
                }
            }

            function attachTrackerAndPaste() {
                const tas = getDialogTextareas();
                tas.forEach((ta, idx) => {
                    if (!ta.__ccSelTracked) {
                        ta.__ccSelTracked = true;
                        ['keyup', 'mouseup', 'select', 'click', 'input', 'focus'].forEach(ev => {
                            ta.addEventListener(ev, () => recordSelFor(ta));
                        });
                        ta.addEventListener('paste', (e) => handleClipboardPasteEvent(e, ta));
                        if (idx === 0 && !activeTa) {
                            recordSelFor(ta);
                        }
                    }
                });
            }
            attachTrackerAndPaste();
            setInterval(attachTrackerAndPaste, 200);

            function stripMarkup(seg) {
                let out = seg;
                for (let k = 0; k < 4; k++) {
                    out = out.split('**').join('');
                    ['b', 'B', 'red', 'RED', 'blue', 'BLUE', 'green', 'GREEN', 'orange', 'ORANGE', 'purple', 'PURPLE', 'bg-yellow', 'BG-YELLOW', 'bg-red', 'BG-RED'].forEach(t => {
                        out = out.split('[' + t + ']').join('').split('[/' + t + ']').join('');
                    });
                }
                return out;
            }

            document.querySelectorAll('#cc_toolbar button').forEach(btn => {
                btn.addEventListener('mousedown', function(e) {
                    e.preventDefault();
                    e.stopPropagation();
                    const ta = getActiveTextarea();
                    if (!ta) return;

                    const act = btn.getAttribute('data-action');
                    const val = ta.value || '';

                    if (act === 'del-img') {
                        const low = val.toLowerCase();
                        const lastOpen = low.lastIndexOf('[img]');
                        const lastClose = low.indexOf('[/img]', lastOpen + 5);
                        if (lastOpen !== -1 && lastClose !== -1) {
                            let cutStart = lastOpen;
                            let cutEnd = lastClose + 6;
                            if (cutStart > 0 && val[cutStart - 1] === '\n') cutStart -= 1;
                            const nextVal = val.substring(0, cutStart) + val.substring(cutEnd);
                            commitToStreamlit(ta, nextVal, cutStart, cutStart);
                        }
                        return;
                    }

                    let start = (typeof ta.selectionStart === 'number') ? ta.selectionStart : savedRange.start;
                    let end = (typeof ta.selectionEnd === 'number') ? ta.selectionEnd : savedRange.end;
                    if (start === end && savedRange.end > savedRange.start) {
                        start = savedRange.start;
                        end = savedRange.end;
                    }
                    start = Math.max(0, Math.min(start, val.length));
                    end = Math.max(start, Math.min(end, val.length));

                    if (act === 'clear') {
                        if (end > start) {
                            const cleaned = stripMarkup(val.substring(start, end));
                            const nextVal = val.substring(0, start) + cleaned + val.substring(end);
                            commitToStreamlit(ta, nextVal, start, start + cleaned.length);
                        } else {
                            const cleanedAll = stripMarkup(val);
                            commitToStreamlit(ta, cleanedAll, 0, cleanedAll.length);
                        }
                        return;
                    }

                    const openTag = btn.getAttribute('data-open') || '';
                    const closeTag = btn.getAttribute('data-close') || '';
                    const sampleTxt = btn.getAttribute('data-sample') || '文字';
                    const selected = (end > start) ? val.substring(start, end) : sampleTxt;
                    const rep = openTag + selected + closeTag;
                    const nextVal = val.substring(0, start) + rep + val.substring(end);
                    commitToStreamlit(ta, nextVal, start + openTag.length, start + openTag.length + selected.length);
                });
            });
        })();
        </script>
        """,
        height=78,
    )

    tw_tz_np = datetime.timezone(datetime.timedelta(hours=8))
    now_stamp = datetime.datetime.now(tw_tz_np).strftime("%m/%d %H:%M")
    placeholder_txt = (
        f"每筆紀錄按 Enter 換行即會在表格獨立成行顯示；截圖後直接在此按 Ctrl+V 即可貼入圖片...\n"
        f"範例：\n"
        f"[{now_stamp}] **[green]Power Cycle done，機台復歸正常[/green]**\n"
        f"[{now_stamp}] [red]**RF generator 異常報修廠商**[/red]，預計停機 8hr。"
    )
    others_placeholder_txt = (
        "可自由填寫補充事項（例如：靶材壽命 / kWh、耗材更換週期、特殊限制或交接備註；支援換行、顏色粗體與貼圖）..."
    )

    ta_c1, ta_c2 = st.columns([1.85, 1.15], gap="small")
    with ta_c1:
        st.caption("📝 **機台紀錄 (Tool Record)**")
        rec_input = st.text_area(
            "機台紀錄內容",
            height=185,
            placeholder=placeholder_txt,
            label_visibility="collapsed",
            key=txt_key,
        )
    with ta_c2:
        st.caption("📌 **Others (其他補充資訊)**")
        others_input = st.text_area(
            "Others內容",
            height=185,
            placeholder=others_placeholder_txt,
            label_visibility="collapsed",
            key=oth_key,
        )

    components.html(
        r"""
        <div style="font-family:'Microsoft JhengHei',sans-serif;">
            <div style="font-size:13px; font-weight:bold; color:#495057; margin-bottom:5px;">👁️ 表格顯示即時預覽（左：機台紀錄 ｜ 右：Others）：</div>
            <div style="display:grid; grid-template-columns: 1.85fr 1.15fr; gap:10px;">
                <div id="cc_live_preview_box" style="border:1px solid #dee2e6; border-radius:6px; padding:10px 12px; background:#ffffff; line-height:1.75; font-size:13.5px; min-height:95px; max-height:215px; overflow-y:auto; color:#212529; word-break:break-word;"></div>
                <div id="cc_live_preview_others" style="border:1px solid #dee2e6; border-radius:6px; padding:10px 12px; background:#ffffff; line-height:1.75; font-size:13.5px; min-height:95px; max-height:215px; overflow-y:auto; color:#212529; word-break:break-word;"></div>
            </div>
        </div>
        <script>
        (function() {
            const pDoc = window.parent.document;
            const colorMap = {
                'red': 'color:#d93025;',
                'blue': 'color:#0d6efd;',
                'green': 'color:#198754;',
                'orange': 'color:#e65100;',
                'purple': 'color:#8e24aa;',
                'bg-yellow': 'background-color:#fff3cd; color:#664d03; padding:1px 6px; border-radius:4px; font-weight:600;',
                'bg-red': 'background-color:#ffe3e3; color:#c92a2a; padding:1px 6px; border-radius:4px; font-weight:600;'
            };
            function escHtml(str) {
                return (str || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
            }
            function replaceImgTags(text) {
                let res = text;
                let guard = 0;
                while (guard++ < 100) {
                    const lower = res.toLowerCase();
                    const i1 = lower.indexOf('[img]');
                    if (i1 === -1) break;
                    const i2 = lower.indexOf('[/img]', i1 + 5);
                    if (i2 === -1) break;
                    const urlStr = res.substring(i1 + 5, i2).trim();
                    const lowUrl = urlStr.toLowerCase();
                    let repHtml = urlStr;
                    if (lowUrl.startsWith('https://') || lowUrl.startsWith('http://') || lowUrl.startsWith('data:image/')) {
                        repHtml = "<div style='margin:6px 0;'><img src='" + urlStr + "' style='max-width:260px; max-height:175px; border-radius:6px; border:1px solid #ced4da; box-shadow:0 2px 5px rgba(0,0,0,0.08); display:inline-block;' /></div>";
                    }
                    res = res.substring(0, i1) + repHtml + res.substring(i2 + 6);
                }
                return res;
            }
            function replacePair(text, openStr, closeStr, htmlOpen, htmlClose) {
                let res = text;
                const lowOpen = openStr.toLowerCase();
                const lowClose = closeStr.toLowerCase();
                let guard = 0;
                while (guard++ < 200) {
                    const lower = res.toLowerCase();
                    const i1 = lower.indexOf(lowOpen);
                    if (i1 === -1) break;
                    const i2 = lower.indexOf(lowClose, i1 + openStr.length);
                    if (i2 === -1) break;
                    const inner = res.substring(i1 + openStr.length, i2);
                    res = res.substring(0, i1) + htmlOpen + inner + htmlClose + res.substring(i2 + closeStr.length);
                }
                return res;
            }
            function renderRich(raw) {
                let s = escHtml((raw || '').trim());
                if (!s) return "<span style='color:#adb5bd;'>—</span>";
                s = replaceImgTags(s);
                for (let pass = 0; pass < 3; pass++) {
                    s = replacePair(s, '**', '**', '<b>', '</b>');
                    s = replacePair(s, '[b]', '[/b]', '<b>', '</b>');
                    for (const [k, css] of Object.entries(colorMap)) {
                        s = replacePair(s, '[' + k + ']', '[/' + k + ']', "<span style='" + css + "'>", '</span>');
                    }
                }
                return s.split('\n').join('<br>');
            }
            function getDialogTextareas() {
                const dlg = pDoc.querySelector('div[role="dialog"]') || pDoc.querySelector('[data-testid="stDialog"]');
                if (dlg) return Array.from(dlg.querySelectorAll('textarea'));
                return Array.from(pDoc.querySelectorAll('textarea'));
            }
            const box1 = document.getElementById('cc_live_preview_box');
            const box2 = document.getElementById('cc_live_preview_others');
            let last1 = null;
            let last2 = null;
            function syncPreview() {
                const tas = getDialogTextareas();
                if (tas.length >= 1 && box1) {
                    const c1 = tas[0].value || '';
                    if (c1 !== last1) {
                        last1 = c1;
                        box1.innerHTML = renderRich(c1);
                    }
                }
                if (tas.length >= 2 && box2) {
                    const c2 = tas[1].value || '';
                    if (c2 !== last2) {
                        last2 = c2;
                        box2.innerHTML = renderRich(c2);
                    }
                }
            }
            syncPreview();
            setInterval(syncPreview, 120);
        })();
        </script>
        """,
        height=250,
    )

    b_col1, b_col2 = st.columns([3, 1])
    with b_col1:
        if st.button("💾 儲存機況至雲端後台 (Save to Cloud)", type="primary", use_container_width=True):
            st.session_state.case_notepad_open = False
            st.session_state.case_center_save_action = {
                "module": mod_name,
                "tool_id": tool_id,
                "db_key": db_key,
                "tool_name": tool_name,
                "tool_state": picked_state,
                "had_downtime": bool(had_down),
                "downtime_hours": _format_hours_str(down_hrs if had_down else 0),
                "tool_record": rec_input.strip(),
                "others_record": others_input.strip(),
            }
            st.session_state.pop(txt_key, None)
            st.session_state.pop(oth_key, None)
            st.rerun()
    with b_col2:
        if st.button("🧹 清空停機並設為 UP", use_container_width=True):
            st.session_state.case_notepad_open = False
            st.session_state.case_center_save_action = {
                "module": mod_name,
                "tool_id": tool_id,
                "db_key": db_key,
                "tool_name": tool_name,
                "tool_state": "UP",
                "had_downtime": False,
                "downtime_hours": "0",
                "tool_record": rec_input.strip(),
                "others_record": others_input.strip(),
            }
            st.session_state.pop(txt_key, None)
            st.session_state.pop(oth_key, None)
            st.rerun()

def _open_case_notepad_clean(mod_name, tool_id, tool_name, db_key, tool_wip_wafers_map, case_db_map):
    for k_pop in (
        f"cc_notepad_txt_{db_key}",
        f"cc_others_txt_{db_key}",
        f"cc_state_sel_{db_key}",
        f"cc_down_chk_{db_key}",
        f"cc_down_hrs_{db_key}",
        f"cc_show_hist_{db_key}",
    ):
        st.session_state.pop(k_pop, None)
    st.session_state.case_notepad_open = True
    show_case_notepad_dialog(
        mod_name,
        tool_id,
        tool_name,
        db_key,
        tool_wip_wafers_map.get((mod_name, tool_id), []),
        case_db_map.get(db_key.upper(), {}),
    )

def build_inline_spc_ooc_svg(spc_group_name, target_v, ucl_v, lcl_v, series_pts, focus_wid=""):
    """為 SPC OOC Case 表格產生高解析純向量 SPC 管制圖 (含 UCL/Target/LCL 線，並將所有 OOC 點標記醒目紅點)"""
    if not series_pts:
        return "<span style='color:#adb5bd;'>尚無 SPC 圖表數據</span>"

    # 若點數超過 18 點，保留包含目前 focus_wid 的最近區段以維持圖面清晰
    max_pts = 18
    pts = list(series_pts)
    if len(pts) > max_pts:
        f_idx = next(
            (i for i, p in enumerate(pts) if str(p.get("wafer_id", "")).strip().upper() == str(focus_wid).strip().upper()),
            len(pts) - 1,
        )
        start_i = max(0, min(len(pts) - max_pts, f_idx - max_pts + 4))
        pts = pts[start_i : start_i + max_pts]

    vals = [float(p["avg"]) for p in pts]
    ref_vals = [float(v) for v in (target_v, ucl_v, lcl_v) if v is not None]
    all_y = vals + ref_vals
    y_min_raw, y_max_raw = min(all_y), max(all_y)
    span_y = y_max_raw - y_min_raw
    pad_y = span_y * 0.18 if span_y > 1e-9 else (abs(y_max_raw) * 0.15 or 5.0)
    y_lo = y_min_raw - pad_y
    y_hi = y_max_raw + pad_y
    if y_hi <= y_lo:
        y_hi = y_lo + 10.0

    w_svg, h_svg = 390.0, 178.0
    pl, pr, pt_pad, pb = 46.0, 48.0, 18.0, 32.0
    pw = w_svg - pl - pr
    ph = h_svg - pt_pad - pb

    def _ty(v):
        return pt_pad + (1.0 - (float(v) - y_lo) / (y_hi - y_lo)) * ph

    n_p = len(pts)
    def _tx(idx):
        if n_p <= 1:
            return pl + pw / 2.0
        return pl + (idx / float(n_p - 1)) * pw

    def _fmt_num(v):
        fv = float(v)
        if abs(fv) >= 1000 and abs(fv - round(fv)) < 1e-3:
            return f"{int(round(fv))}"
        return f"{fv:.2f}".rstrip("0").rstrip(".")

    svg = [
        f"<svg viewBox='0 0 {w_svg:.0f} {h_svg:.0f}' style='width:100%; max-width:410px; height:auto; display:block; "
        f"background:#ffffff; border:1px solid #e9ecef; border-radius:6px;'>",
        f"<rect x='{pl:.1f}' y='{pt_pad:.1f}' width='{pw:.1f}' height='{ph:.1f}' fill='#fcfcfd' stroke='#eef0f2' stroke-width='1'/>",
    ]

    # Y 軸格線與刻度
    for step_i in range(4):
        yv = y_lo + (step_i / 3.0) * (y_hi - y_lo)
        py = _ty(yv)
        svg.append(f"<line x1='{pl:.1f}' y1='{py:.1f}' x2='{pl+pw:.1f}' y2='{py:.1f}' stroke='#f1f3f5' stroke-width='1'/>")
        svg.append(
            f"<text x='{pl-5:.1f}' y='{py+3:.1f}' text-anchor='end' font-size='9.5' fill='#868e96' font-family='sans-serif'>"
            f"{html_lib.escape(_fmt_num(yv))}</text>"
        )

    # UCL / Target / LCL 規格線
    if ucl_v is not None:
        yu = _ty(ucl_v)
        svg.append(f"<line x1='{pl:.1f}' y1='{yu:.1f}' x2='{pl+pw:.1f}' y2='{yu:.1f}' stroke='#dc3545' stroke-width='1.3' stroke-dasharray='4,3'/>")
        svg.append(
            f"<text x='{pl+pw+3:.1f}' y='{yu+3:.1f}' text-anchor='start' font-size='9' font-weight='bold' fill='#dc3545' font-family='sans-serif'>"
            f"UCL</text>"
        )
    if target_v is not None:
        yt = _ty(target_v)
        svg.append(f"<line x1='{pl:.1f}' y1='{yt:.1f}' x2='{pl+pw:.1f}' y2='{yt:.1f}' stroke='#198754' stroke-width='1.2'/>")
        svg.append(
            f"<text x='{pl+pw+3:.1f}' y='{yt+3:.1f}' text-anchor='start' font-size='9' font-weight='bold' fill='#198754' font-family='sans-serif'>"
            f"TGT</text>"
        )
    if lcl_v is not None:
        yl = _ty(lcl_v)
        svg.append(f"<line x1='{pl:.1f}' y1='{yl:.1f}' x2='{pl+pw:.1f}' y2='{yl:.1f}' stroke='#dc3545' stroke-width='1.3' stroke-dasharray='4,3'/>")
        svg.append(
            f"<text x='{pl+pw+3:.1f}' y='{yl+3:.1f}' text-anchor='start' font-size='9' font-weight='bold' fill='#dc3545' font-family='sans-serif'>"
            f"LCL</text>"
        )

    # 折線軌跡
    if n_p >= 2:
        poly_pts = " ".join(f"{_tx(i):.1f},{_ty(p['avg']):.1f}" for i, p in enumerate(pts))
        svg.append(f"<polyline points='{poly_pts}' fill='none' stroke='#0d6efd' stroke-width='1.6'/>")

    # 資料點 (OOC 標記紅點，正常點標記藍點) 與 X 軸重點標籤
    focus_u = str(focus_wid or "").strip().upper()
    last_x_lbl_px = -999.0
    for idx_p, pt in enumerate(pts):
        px = _tx(idx_p)
        val_p = float(pt["avg"])
        py = _ty(val_p)
        wid_p = str(pt.get("wafer_id", "")).strip()
        tm_p = str(pt.get("time", "")).strip()
        is_ooc_pt = (ucl_v is not None and val_p > float(ucl_v)) or (lcl_v is not None and val_p < float(lcl_v))
        is_focus_pt = (wid_p.upper() == focus_u)

        tip_s = f"{wid_p} ｜ Val: {_fmt_num(val_p)} ({'OOC' if is_ooc_pt else 'Pass'})" + (f" ｜ {tm_p}" if tm_p else "")
        if is_ooc_pt:
            if is_focus_pt:
                svg.append(f"<circle cx='{px:.1f}' cy='{py:.1f}' r='7.8' fill='#dc3545' fill-opacity='0.18' stroke='#dc3545' stroke-width='1.2'/>")
            svg.append(
                f"<g><title>{html_lib.escape(tip_s)}</title>"
                f"<circle cx='{px:.1f}' cy='{py:.1f}' r='4.8' fill='#dc3545' stroke='#ffffff' stroke-width='1.3'/></g>"
            )
            if is_focus_pt or n_p <= 6:
                lbl_y_off = py - 8.0 if py > pt_pad + 18.0 else py + 15.0
                svg.append(
                    f"<text x='{px:.1f}' y='{lbl_y_off:.1f}' text-anchor='middle' font-size='9.5' font-weight='bold' "
                    f"fill='#c92a2a' font-family='sans-serif'>{html_lib.escape(_fmt_num(val_p))}</text>"
                )
        else:
            svg.append(
                f"<g><title>{html_lib.escape(tip_s)}</title>"
                f"<circle cx='{px:.1f}' cy='{py:.1f}' r='3.5' fill='#0d6efd' stroke='#ffffff' stroke-width='1.1'/></g>"
            )

        # X 軸 Wafer ID 標籤 (確保 focus 點、首尾點與適當間距點清晰不重疊)
        should_lbl = is_focus_pt or idx_p == 0 or idx_p == n_p - 1 or (px - last_x_lbl_px >= 62.0)
        if should_lbl and (is_focus_pt or px - last_x_lbl_px >= 42.0):
            short_w = wid_p[-9:] if len(wid_p) > 9 else wid_p
            x_col = "#c92a2a" if is_ooc_pt else "#495057"
            x_fw = "bold" if (is_focus_pt or is_ooc_pt) else "normal"
            svg.append(
                f"<text x='{px:.1f}' y='{h_svg-10:.1f}' text-anchor='middle' font-size='9' font-weight='{x_fw}' "
                f"fill='{x_col}' font-family='sans-serif'>{html_lib.escape(short_w)}</text>"
            )
            last_x_lbl_px = px

    svg.append("</svg>")
    return "".join(svg)

def parse_filed_date_ampm(raw_val):
    """
    解析立案時間字串為 (datetime.date_or_None, 'AM'|'PM'|'NONE'|'')。
    支援格式：'2026/12/08 AM'、'2026-12-08 PM'、'12/8 AM'、或完整時間戳記 '2026-11-03 10:43:59'。
    """
    s = str(raw_val or "").strip()
    if not s or s.upper() in ("NAN", "INPR", "HOLD", "BANK", "SCRP", "SKIP"):
        return None, ""
    if s.upper() == "NONE":
        return None, "NONE"

    m_ymd_ap = re.match(
        r"^(\d{4})[-/\.](\d{1,2})[-/\.](\d{1,2})\s*(AM|PM|上午|下午)(?:\s+\d{1,2}:\d{1,2}(?::\d{1,2})?)?$",
        s,
        flags=re.IGNORECASE,
    )
    if m_ymd_ap:
        try:
            d_obj = datetime.date(int(m_ymd_ap.group(1)), int(m_ymd_ap.group(2)), int(m_ymd_ap.group(3)))
            ap_tok = m_ymd_ap.group(4).upper()
            ap_s = "PM" if ap_tok in ("PM", "下午") else "AM"
            return d_obj, ap_s
        except Exception:
            pass

    m_md_ap = re.match(r"^(\d{1,2})[-/\.](\d{1,2})\s*(AM|PM|上午|下午)$", s, flags=re.IGNORECASE)
    if m_md_ap:
        try:
            tw_tz_f = datetime.timezone(datetime.timedelta(hours=8))
            cur_yr = datetime.datetime.now(tw_tz_f).year
            d_obj = datetime.date(cur_yr, int(m_md_ap.group(1)), int(m_md_ap.group(2)))
            ap_tok = m_md_ap.group(3).upper()
            ap_s = "PM" if ap_tok in ("PM", "下午") else "AM"
            return d_obj, ap_s
        except Exception:
            pass

    dt_full = _ppt_parse_dt(s)
    if dt_full is not None:
        return dt_full.date(), ("AM" if dt_full.hour < 12 else "PM")
    return None, ""

def format_filed_date_ampm_str(raw_val):
    """將任意時間或立案字串統一格式化為『YYYY/MM/DD AM』或『YYYY/MM/DD PM』（無效或未設定則回傳空字串）"""
    d_obj, ap_s = parse_filed_date_ampm(raw_val)
    if d_obj is None or ap_s not in ("AM", "PM"):
        return ""
    return f"{d_obj.strftime('%Y/%m/%d')} {ap_s}"

def render_filed_time_cell_html(filed_time_str):
    """於 Case Center 表格渲染『立案時間』儲存格（僅顯示日期與 AM/PM 徽章，點擊可開啟視窗編輯）"""
    norm_s = format_filed_date_ampm_str(filed_time_str)
    if not norm_s:
        return "<span style='color:#adb5bd; font-size:11.5px;'>點擊設定</span>"
    parts = norm_s.split()
    d_part = parts[0]
    ap_part = parts[1] if len(parts) > 1 else "AM"
    ap_bg = "#e7f5ff" if ap_part == "AM" else "#fff4e6"
    ap_fg = "#1971c2" if ap_part == "AM" else "#d9480f"
    ap_bd = "#a5d8ff" if ap_part == "AM" else "#ffd8a8"
    return (
        f"<div style='font-size:12.5px; font-weight:700; color:#212529; white-space:nowrap;'>{html_lib.escape(d_part)}</div>"
        f"<div style='margin-top:3px;'><span style='background:{ap_bg}; color:{ap_fg}; border:1px solid {ap_bd}; "
        f"font-size:10.5px; font-weight:800; padding:1px 7px; border-radius:4px; display:inline-block; letter-spacing:0.4px;'>"
        f"{html_lib.escape(ap_part)}</span></div>"
    )

@make_auto_dismiss_dialog("📝 Case Feedback & Status 編輯視窗", width="large")
def show_abnormal_case_feedback_dialog(case_item, curr_saved_info):
    case_kind = str(case_item.get("case_kind", "OOC")).upper()
    db_key = str(case_item["db_key"])
    mod_name = str(case_item["Module"])
    tool_id = str(case_item["Tool ID"])
    tool_name = str(case_item["Tool Name"])
    wid_s = str(case_item.get("wafer_id", ""))
    step_s = str(case_item.get("step", ""))
    desc_s = str(case_item.get("step_desc", ""))

    kind_badge = "SPC OOC Case" if case_kind == "OOC" else "Defect Case"
    icon_hdr = "📉" if case_kind == "OOC" else "🔍"
    iss_id_hdr = str(case_item.get("issue_id", "")).strip()
    iss_part_hdr = f"[{html_lib.escape(iss_id_hdr)}] " if iss_id_hdr else ""
    st.markdown(
        f"<div style='font-size: 18px; font-weight: bold; color: #0d6efd; margin-bottom: 4px;'>"
        f"{icon_hdr} {iss_part_hdr}[{html_lib.escape(mod_name)}] {html_lib.escape(tool_id)} — {html_lib.escape(tool_name)} ｜ {kind_badge}"
        f"</div>",
        unsafe_allow_html=True,
    )

    upd_time = str(curr_saved_info.get("updated_at", "")).strip()
    if upd_time:
        st.caption(f"🕒 最後更新時間：{upd_time}")

    p_sec_s = str(case_item.get("proc_section", "")).strip()
    p_stp_s = str(case_item.get("proc_step", "")).strip()
    p_dsc_s = str(case_item.get("proc_step_desc", "")).strip()
    def_dsc_s = str(case_item.get("defect_desc", "")).strip()
    proc_meta_line = f"**製程 Section：** `{p_sec_s}` ｜ **製程步驟：** `Step {p_stp_s} ({p_dsc_s})` ｜ " if p_sec_s else ""

    if case_kind == "OOC":
        grp_s = str(case_item.get("spc_group", ""))
        val_s = str(case_item.get("spc_val", ""))
        tgt_s = str(case_item.get("target_str", ""))
        ucl_s = str(case_item.get("ucl_str", ""))
        lcl_s = str(case_item.get("lcl_str", ""))
        st.error(
            f"📍 {proc_meta_line}**量測站點：** `{wid_s}` — Step `{step_s}` ({desc_s}) ｜ "
            f"**SPC Group：** `{grp_s}` ｜ **實測值：** `{val_s}` *(Target: {tgt_s} / UCL: {ucl_s} / LCL: {lcl_s})*"
        )
    else:
        cp_s = str(case_item.get("check_point", "")).strip()
        sub_i = int(case_item.get("sub_defect_idx", 1) or 1)
        sub_tot = int(case_item.get("sub_defect_total", 1) or 1)
        sub_part = f" ｜ **同站異常項次：** `第 {sub_i}/{sub_tot} 項`" if sub_tot > 1 else ""
        cp_part = f" ｜ **Check Point：** `{cp_s}`" if cp_s else ""
        dd_part = f"\n\n📝 **Defect Description：** {def_dsc_s}" if def_dsc_s else ""
        st.warning(f"📍 {proc_meta_line}**檢驗站點：** `{wid_s}` — Step `{step_s}` ({desc_s}){sub_part}{cp_part}{dd_part}")

    st.markdown("---")
    status_opts = ["Open", "Close"]
    default_st = normalize_case_track_status(curr_saved_info.get("status", case_item.get("Status", "Open")))

    # 解析目前立案時間 (優先讀取已儲存之自訂立案時間，其次讀取案件自動帶入之立案時間；若皆無則預設今日日期與當前 AM/PM)
    tw_tz_dlg_ft = datetime.timezone(datetime.timedelta(hours=8))
    now_tw_ft = datetime.datetime.now(tw_tz_dlg_ft)
    saved_ft_raw = str(curr_saved_info.get("filed_time", "")).strip()
    case_ft_raw = str(case_item.get("filed_time", "")).strip()
    if saved_ft_raw.upper() == "NONE":
        init_ft_date = now_tw_ft.date()
        init_ft_ap = "未設定"
    else:
        d_cand, ap_cand = parse_filed_date_ampm(saved_ft_raw or case_ft_raw)
        if d_cand is not None and ap_cand in ("AM", "PM"):
            init_ft_date = d_cand
            init_ft_ap = ap_cand
        else:
            init_ft_date = now_tw_ft.date()
            init_ft_ap = "AM" if now_tw_ft.hour < 12 else "PM"

    ampm_opts = ["AM", "PM", "未設定"]

    if case_kind == "DEF":
        c_st, c_fd, c_fap, c_dt = st.columns([0.95, 1.15, 0.85, 1.75], vertical_alignment="center")
        with c_st:
            picked_status = st.selectbox(
                "🚦 Case Status",
                options=status_opts,
                index=status_opts.index(default_st),
                key=f"abn_st_sel_{db_key}",
            )
        with c_fap:
            picked_fampm = st.selectbox(
                "🕒 立案時段",
                options=ampm_opts,
                index=ampm_opts.index(init_ft_ap),
                key=f"abn_ft_ap_{db_key}",
            )
        with c_fd:
            picked_fdate = st.date_input(
                "📅 立案日期",
                value=init_ft_date,
                disabled=(picked_fampm == "未設定"),
                key=f"abn_ft_dt_{db_key}",
            )
        default_dtype = str(curr_saved_info.get("defect_type", "") or case_item.get("Defect Type", "")).strip()
        with c_dt:
            picked_dtype = st.text_input(
                "🏷️ Defect Type (缺陷類型)",
                value=default_dtype,
                placeholder="例如：Chipping / 表面汙染 / Residue / Scratch...",
                key=f"abn_dtype_in_{db_key}",
            )
    else:
        c_st, c_fd, c_fap = st.columns([1.2, 1.2, 0.9], vertical_alignment="center")
        with c_st:
            picked_status = st.selectbox(
                "🚦 Case Status",
                options=status_opts,
                index=status_opts.index(default_st),
                key=f"abn_st_sel_{db_key}",
            )
        with c_fap:
            picked_fampm = st.selectbox(
                "🕒 立案時段",
                options=ampm_opts,
                index=ampm_opts.index(init_ft_ap),
                key=f"abn_ft_ap_{db_key}",
            )
        with c_fd:
            picked_fdate = st.date_input(
                "📅 立案日期",
                value=init_ft_date,
                disabled=(picked_fampm == "未設定"),
                key=f"abn_ft_dt_{db_key}",
            )
        picked_dtype = ""

    picked_filed_time_str = (
        "NONE"
        if picked_fampm == "未設定"
        else f"{picked_fdate.strftime('%Y/%m/%d')} {picked_fampm}"
    )

    st.markdown("**📋 Feedback NotePad（Enter 換行即獨立成行；可直接按 `Ctrl+V` 貼上分析截圖，或反白文字套用顏色粗體）**")
    fb_key = f"abn_fb_txt_{db_key}"
    if fb_key not in st.session_state:
        st.session_state[fb_key] = str(curr_saved_info.get("feedback", case_item.get("_raw_feedback", ""))).strip()

    components.html(
        r"""
        <div id="cc_toolbar" style="display:flex; flex-wrap:wrap; gap:6px; align-items:center; font-family:'Microsoft JhengHei',sans-serif; padding:2px 0; user-select:none;">
            <span style="font-size:12.5px; color:#495057; font-weight:bold;">標示樣式：</span>
            <button type="button" data-open="**" data-close="**" data-sample="粗體文字" style="cursor:pointer; padding:4px 11px; border:1px solid #adb5bd; border-radius:5px; background:#f8f9fa; color:#212529; font-weight:900; font-size:13px;">B 粗體</button>
            <button type="button" data-open="[red]" data-close="[/red]" data-sample="紅字重點" style="cursor:pointer; padding:4px 10px; border:1px solid #f5c2c7; border-radius:5px; background:#fff5f5; color:#d93025; font-weight:bold; font-size:13px;">🔴 紅字</button>
            <button type="button" data-open="[blue]" data-close="[/blue]" data-sample="藍字進度" style="cursor:pointer; padding:4px 10px; border:1px solid #b6d4fe; border-radius:5px; background:#e7f1ff; color:#0d6efd; font-weight:bold; font-size:13px;">🔵 藍字</button>
            <button type="button" data-open="[green]" data-close="[/green]" data-sample="綠字復歸" style="cursor:pointer; padding:4px 10px; border:1px solid #badbcc; border-radius:5px; background:#d1e7dd; color:#198754; font-weight:bold; font-size:13px;">🟢 綠字</button>
            <button type="button" data-open="[orange]" data-close="[/orange]" data-sample="橘字注意" style="cursor:pointer; padding:4px 10px; border:1px solid #ffe69c; border-radius:5px; background:#fff3cd; color:#e65100; font-weight:bold; font-size:13px;">🟠 橘字</button>
            <button type="button" data-open="[purple]" data-close="[/purple]" data-sample="紫字標記" style="cursor:pointer; padding:4px 10px; border:1px solid #e2d9f3; border-radius:5px; background:#f3f0ff; color:#8e24aa; font-weight:bold; font-size:13px;">🟣 紫字</button>
            <button type="button" data-open="[bg-yellow]" data-close="[/bg-yellow]" data-sample="黃底高亮" style="cursor:pointer; padding:4px 10px; border:1px solid #ffecb5; border-radius:5px; background:#fff3cd; color:#664d03; font-weight:bold; font-size:13px;">🟨 黃底</button>
            <button type="button" data-open="[bg-red]" data-close="[/bg-red]" data-sample="紅底警示" style="cursor:pointer; padding:4px 10px; border:1px solid #f5c2c7; border-radius:5px; background:#ffe3e3; color:#c92a2a; font-weight:bold; font-size:13px;">🟥 紅底</button>
            <button type="button" data-action="clear" style="cursor:pointer; padding:4px 10px; border:1px solid #dee2e6; border-radius:5px; background:#ffffff; color:#6c757d; font-size:12.5px;">🧹 清除選取樣式</button>
            <button type="button" data-action="del-img" style="cursor:pointer; padding:4px 10px; border:1px solid #ffc9c9; border-radius:5px; background:#fff5f5; color:#c92a2a; font-size:12.5px; font-weight:bold;">🖼️ 移除最後貼圖</button>
            <span id="cc_paste_status" style="font-size:12px; color:#0b7285; background:#e3fafc; border:1px solid #99e9f2; border-radius:5px; padding:4px 9px; font-weight:600;">📋 截圖後在下方 Feedback 輸入框直接按 Ctrl+V 即可貼圖</span>
        </div>
        <script>
        (function() {
            const pWin = window.parent;
            const pDoc = pWin.document;
            let activeTa = null;
            let savedRange = { start: 0, end: 0 };
            const statusBadge = document.getElementById('cc_paste_status');

            function getDialogTextareas() {
                const dlg = pDoc.querySelector('div[role="dialog"]') || pDoc.querySelector('[data-testid="stDialog"]');
                if (dlg) return Array.from(dlg.querySelectorAll('textarea'));
                return Array.from(pDoc.querySelectorAll('textarea'));
            }
            function getActiveTextarea() {
                const tas = getDialogTextareas();
                if (!tas.length) return null;
                if (activeTa && tas.includes(activeTa)) return activeTa;
                activeTa = tas[0];
                return activeTa;
            }
            function recordSelFor(ta) {
                if (!ta) return;
                activeTa = ta;
                if (typeof ta.selectionStart === 'number' && typeof ta.selectionEnd === 'number') {
                    savedRange = { start: ta.selectionStart, end: ta.selectionEnd };
                }
            }
            function commitToStreamlit(ta, nextVal, newStart, newEnd) {
                ta.focus();
                const prevVal = ta.value;
                const proto = pWin.HTMLTextAreaElement ? pWin.HTMLTextAreaElement.prototype : HTMLTextAreaElement.prototype;
                const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                if (desc && desc.set) desc.set.call(ta, nextVal);
                else ta.value = nextVal;
                if (ta._valueTracker) ta._valueTracker.setValue(prevVal);
                const EvInput = pWin.InputEvent || pWin.Event || Event;
                const EvBase = pWin.Event || Event;
                ta.dispatchEvent(new EvInput('input', { bubbles: true, cancelable: true }));
                ta.dispatchEvent(new EvBase('change', { bubbles: true, cancelable: true }));
                ta.setSelectionRange(newStart, newEnd);
                savedRange = { start: newStart, end: newEnd };
                ta.dispatchEvent(new EvBase('blur', { bubbles: true }));
                setTimeout(() => { ta.focus(); ta.setSelectionRange(newStart, newEnd); }, 20);
            }
            function insertPastedImageInline(blob, ta) {
                if (statusBadge) {
                    statusBadge.textContent = '⏳ 正在載入剪貼簿截圖...';
                    statusBadge.style.background = '#fff3bf';
                    statusBadge.style.color = '#e67700';
                }
                const caret = (ta && typeof ta.selectionStart === 'number') ? ta.selectionStart : (ta ? (ta.value || '').length : 0);
                const reader = new FileReader();
                reader.onload = function(ev) {
                    const img = new Image();
                    img.onload = function() {
                        const maxDim = 860;
                        let w = img.width, h = img.height;
                        if (w > maxDim || h > maxDim) {
                            if (w >= h) { h = Math.round(h * (maxDim / w)); w = maxDim; }
                            else { w = Math.round(w * (maxDim / h)); h = maxDim; }
                        }
                        const canvas = document.createElement('canvas');
                        canvas.width = w; canvas.height = h;
                        const ctx = canvas.getContext('2d');
                        ctx.fillStyle = '#FFFFFF';
                        ctx.fillRect(0, 0, w, h);
                        ctx.drawImage(img, 0, 0, w, h);
                        let quality = 0.78;
                        let dataUrl = canvas.toDataURL('image/jpeg', quality);
                        while (dataUrl.length > 36000 && quality > 0.40) {
                            quality -= 0.12;
                            dataUrl = canvas.toDataURL('image/jpeg', quality);
                        }
                        const curVal = ta.value || '';
                        const pos = Math.max(0, Math.min(caret, curVal.length));
                        const before = curVal.substring(0, pos);
                        const after = curVal.substring(pos);
                        const leadNl = (before.length > 0 && !before.endsWith('\n')) ? '\n' : '';
                        const trailNl = (after.length > 0 && !after.startsWith('\n')) ? '\n' : '';
                        const imgMarkup = leadNl + '[img]' + dataUrl + '[/img]' + trailNl;
                        const nextVal = before + imgMarkup + after;
                        const nextPos = before.length + imgMarkup.length;
                        commitToStreamlit(ta, nextVal, nextPos, nextPos);
                        if (statusBadge) {
                            statusBadge.textContent = '✅ 截圖已貼上！(可於下方預覽區檢視，按儲存即同步雲端)';
                            statusBadge.style.background = '#d3f9d8';
                            statusBadge.style.color = '#2b8a3e';
                            setTimeout(() => {
                                statusBadge.textContent = '📋 截圖後在下方 Feedback 輸入框直接按 Ctrl+V 即可貼圖';
                                statusBadge.style.background = '#e3fafc';
                                statusBadge.style.color = '#0b7285';
                            }, 3500);
                        }
                    };
                    img.src = ev.target.result;
                };
                reader.readAsDataURL(blob);
            }
            function handleClipboardPasteEvent(e, taTarget) {
                const dlg = pDoc.querySelector('div[role="dialog"]') || pDoc.querySelector('[data-testid="stDialog"]');
                if (!dlg) return;
                const ta = taTarget || getActiveTextarea();
                if (!ta) return;
                const cd = e.clipboardData || (e.originalEvent && e.originalEvent.clipboardData);
                if (!cd) return;

                // 優先檢查是否為複製文字：Excel / PPT / Word / LINE / Teams 複製文字時常會同時在剪貼簿附帶一張預覽圖，
                // 只要剪貼簿內含有非空白純文字 (text/plain)，且 HTML 內並非單純複製 <img> 圖片元素，就一律當作文字正常貼上！
                let plainTxt = '';
                let htmlTxt = '';
                try {
                    plainTxt = cd.getData('text/plain') || '';
                    htmlTxt = cd.getData('text/html') || '';
                } catch (err) {}

                if (plainTxt && plainTxt.trim().length > 0) {
                    return; // 交還瀏覽器原生貼上純文字，絕不誤轉為圖片
                }
                if (htmlTxt && htmlTxt.trim().length > 0 && !/<img\b/i.test(htmlTxt)) {
                    return; // 無圖片標籤之富文本亦直接貼上文字
                }

                if (!cd.items) return;
                for (let i = 0; i < cd.items.length; i++) {
                    const item = cd.items[i];
                    if (item.type && item.type.indexOf('image') !== -1) {
                        const blob = item.getAsFile();
                        if (blob) {
                            e.preventDefault();
                            e.stopPropagation();
                            insertPastedImageInline(blob, ta);
                            return;
                        }
                    }
                }
            }
            function attachTrackerAndPaste() {
                const tas = getDialogTextareas();
                tas.forEach((ta, idx) => {
                    if (!ta.__ccSelTracked) {
                        ta.__ccSelTracked = true;
                        ['keyup', 'mouseup', 'select', 'click', 'input', 'focus'].forEach(ev => {
                            ta.addEventListener(ev, () => recordSelFor(ta));
                        });
                        ta.addEventListener('paste', (e) => handleClipboardPasteEvent(e, ta));
                        if (idx === 0 && !activeTa) recordSelFor(ta);
                    }
                });
            }
            attachTrackerAndPaste();
            setInterval(attachTrackerAndPaste, 200);

            function stripMarkup(seg) {
                let out = seg;
                for (let k = 0; k < 4; k++) {
                    out = out.split('**').join('');
                    ['b', 'B', 'red', 'RED', 'blue', 'BLUE', 'green', 'GREEN', 'orange', 'ORANGE', 'purple', 'PURPLE', 'bg-yellow', 'BG-YELLOW', 'bg-red', 'BG-RED'].forEach(t => {
                        out = out.split('[' + t + ']').join('').split('[/' + t + ']').join('');
                    });
                }
                return out;
            }

            document.querySelectorAll('#cc_toolbar button').forEach(btn => {
                btn.addEventListener('mousedown', function(e) {
                    e.preventDefault();
                    e.stopPropagation();
                    const ta = getActiveTextarea();
                    if (!ta) return;
                    const act = btn.getAttribute('data-action');
                    const val = ta.value || '';
                    if (act === 'del-img') {
                        const low = val.toLowerCase();
                        const lastOpen = low.lastIndexOf('[img]');
                        const lastClose = low.indexOf('[/img]', lastOpen + 5);
                        if (lastOpen !== -1 && lastClose !== -1) {
                            let cutStart = lastOpen, cutEnd = lastClose + 6;
                            if (cutStart > 0 && val[cutStart - 1] === '\n') cutStart -= 1;
                            const nextVal = val.substring(0, cutStart) + val.substring(cutEnd);
                            commitToStreamlit(ta, nextVal, cutStart, cutStart);
                        }
                        return;
                    }
                    let start = (typeof ta.selectionStart === 'number') ? ta.selectionStart : savedRange.start;
                    let end = (typeof ta.selectionEnd === 'number') ? ta.selectionEnd : savedRange.end;
                    if (start === end && savedRange.end > savedRange.start) {
                        start = savedRange.start; end = savedRange.end;
                    }
                    start = Math.max(0, Math.min(start, val.length));
                    end = Math.max(start, Math.min(end, val.length));
                    if (act === 'clear') {
                        if (end > start) {
                            const cleaned = stripMarkup(val.substring(start, end));
                            commitToStreamlit(ta, val.substring(0, start) + cleaned + val.substring(end), start, start + cleaned.length);
                        } else {
                            const cleanedAll = stripMarkup(val);
                            commitToStreamlit(ta, cleanedAll, 0, cleanedAll.length);
                        }
                        return;
                    }
                    const openTag = btn.getAttribute('data-open') || '';
                    const closeTag = btn.getAttribute('data-close') || '';
                    const sampleTxt = btn.getAttribute('data-sample') || '文字';
                    const selected = (end > start) ? val.substring(start, end) : sampleTxt;
                    const rep = openTag + selected + closeTag;
                    commitToStreamlit(ta, val.substring(0, start) + rep + val.substring(end), start + openTag.length, start + openTag.length + selected.length);
                });
            });
        })();
        </script>
        """,
        height=78,
    )

    tw_tz_abn = datetime.timezone(datetime.timedelta(hours=8))
    now_abn_stamp = datetime.datetime.now(tw_tz_abn).strftime("%m/%d %H:%M")
    fb_placeholder = (
        f"請輸入異常真因分析、處置進度與改善對策（支援 Enter 換行、顏色粗體與 Ctrl+V 直接貼上截圖）...\n"
        f"範例：\n"
        f"[{now_abn_stamp}] **[blue]原因調查中：確認前段製程參數與機台狀況[/blue]**\n"
        f"[{now_abn_stamp}] **[green]對策完成並複測正常，予以結案 (Close)[/green]**"
    )
    fb_input = st.text_area(
        "Feedback內容",
        height=185,
        placeholder=fb_placeholder,
        label_visibility="collapsed",
        key=fb_key,
    )

    components.html(
        r"""
        <div style="font-family:'Microsoft JhengHei',sans-serif;">
            <div style="font-size:13px; font-weight:bold; color:#495057; margin-bottom:5px;">👁️ Feedback 表格顯示即時預覽：</div>
            <div id="cc_abn_preview_box" style="border:1px solid #dee2e6; border-radius:6px; padding:10px 12px; background:#ffffff; line-height:1.75; font-size:13.5px; min-height:95px; max-height:215px; overflow-y:auto; color:#212529; word-break:break-word;"></div>
        </div>
        <script>
        (function() {
            const pDoc = window.parent.document;
            const colorMap = {
                'red': 'color:#d93025;',
                'blue': 'color:#0d6efd;',
                'green': 'color:#198754;',
                'orange': 'color:#e65100;',
                'purple': 'color:#8e24aa;',
                'bg-yellow': 'background-color:#fff3cd; color:#664d03; padding:1px 6px; border-radius:4px; font-weight:600;',
                'bg-red': 'background-color:#ffe3e3; color:#c92a2a; padding:1px 6px; border-radius:4px; font-weight:600;'
            };
            function escHtml(str) {
                return (str || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
            }
            function replaceImgTags(text) {
                let res = text, guard = 0;
                while (guard++ < 100) {
                    const lower = res.toLowerCase();
                    const i1 = lower.indexOf('[img]');
                    if (i1 === -1) break;
                    const i2 = lower.indexOf('[/img]', i1 + 5);
                    if (i2 === -1) break;
                    const urlStr = res.substring(i1 + 5, i2).trim();
                    const lowUrl = urlStr.toLowerCase();
                    let repHtml = urlStr;
                    if (lowUrl.startsWith('https://') || lowUrl.startsWith('http://') || lowUrl.startsWith('data:image/')) {
                        repHtml = "<div style='margin:6px 0;'><img src='" + urlStr + "' style='max-width:260px; max-height:175px; border-radius:6px; border:1px solid #ced4da; box-shadow:0 2px 5px rgba(0,0,0,0.08); display:inline-block;' /></div>";
                    }
                    res = res.substring(0, i1) + repHtml + res.substring(i2 + 6);
                }
                return res;
            }
            function replacePair(text, openStr, closeStr, htmlOpen, htmlClose) {
                let res = text, guard = 0;
                const lowOpen = openStr.toLowerCase(), lowClose = closeStr.toLowerCase();
                while (guard++ < 200) {
                    const lower = res.toLowerCase();
                    const i1 = lower.indexOf(lowOpen);
                    if (i1 === -1) break;
                    const i2 = lower.indexOf(lowClose, i1 + openStr.length);
                    if (i2 === -1) break;
                    const inner = res.substring(i1 + openStr.length, i2);
                    res = res.substring(0, i1) + htmlOpen + inner + htmlClose + res.substring(i2 + closeStr.length);
                }
                return res;
            }
            function renderRich(raw) {
                let s = escHtml((raw || '').trim());
                if (!s) return "<span style='color:#adb5bd;'>—</span>";
                s = replaceImgTags(s);
                for (let pass = 0; pass < 3; pass++) {
                    s = replacePair(s, '**', '**', '<b>', '</b>');
                    s = replacePair(s, '[b]', '[/b]', '<b>', '</b>');
                    for (const [k, css] of Object.entries(colorMap)) {
                        s = replacePair(s, '[' + k + ']', '[/' + k + ']', "<span style='" + css + "'>", '</span>');
                    }
                }
                return s.split('\n').join('<br>');
            }
            const box = document.getElementById('cc_abn_preview_box');
            let lastVal = null;
            function syncPreview() {
                const dlg = pDoc.querySelector('div[role="dialog"]') || pDoc.querySelector('[data-testid="stDialog"]');
                const tas = dlg ? Array.from(dlg.querySelectorAll('textarea')) : Array.from(pDoc.querySelectorAll('textarea'));
                if (tas.length >= 1 && box) {
                    const c = tas[0].value || '';
                    if (c !== lastVal) {
                        lastVal = c;
                        box.innerHTML = renderRich(c);
                    }
                }
            }
            syncPreview();
            setInterval(syncPreview, 120);
        })();
        </script>
        """,
        height=245,
    )

    st.markdown("---")
    st.markdown("**📎 結案報告 (Closure Report — 上傳檔案將自動存入 Google Drive 並於試算表僅留單行連結，不產生分段亂碼列)**")
    existing_cr_meta = dict(curr_saved_info.get("closure_meta") or case_item.get("closure_meta") or {})
    has_existing_cr = bool(existing_cr_meta.get("mode"))
    remove_existing_cr = False
    evd_id_hdr = derive_evd_id_from_issue_id(iss_id_hdr, mod_name)
    if has_valid_closure_report(existing_cr_meta):
        cr_disp_name = str(existing_cr_meta.get("name") or "已上傳結案報告").strip()
        cr_mode_now = str(existing_cr_meta.get("mode", ""))
        cr_col_info, cr_col_act = st.columns([2.6, 1.1], vertical_alignment="center")
        with cr_col_info:
            if cr_mode_now == "url" and existing_cr_meta.get("url"):
                st.success(f"📄 目前已綁定雲端結案報告 **`{evd_id_hdr}`**：**[{cr_disp_name}]({existing_cr_meta['url']})**")
            else:
                sz_kb = round(int(existing_cr_meta.get("size", 0) or 0) / 1024.0, 1)
                sz_part = f" ({sz_kb} KB)" if sz_kb > 0 else ""
                st.warning(f"📄 目前為舊版試算表分段報告 **`{evd_id_hdr}`**：**`{cr_disp_name}`**{sz_part} *(重新上傳或於總表點擊一鍵轉存即可清理分段列)*")
        with cr_col_act:
            remove_existing_cr = st.checkbox("🗑️ 移除現有結案報告", value=False, key=f"abn_cr_rm_{db_key}")

    cr_up_c1, cr_up_c2 = st.columns([1.45, 1.35])
    with cr_up_c1:
        uploaded_cr_file = st.file_uploader(
            "上傳結案報告檔案 (自動存入 Google Drive 資料夾，支援 PPTX / PDF / DOCX / XLSX / 圖片 / ZIP)",
            type=["pptx", "ppt", "pdf", "docx", "xlsx", "png", "jpg", "jpeg", "zip"],
            accept_multiple_files=False,
            key=f"abn_cr_file_{db_key}",
        )
    with cr_up_c2:
        default_cr_url = str(existing_cr_meta.get("url", "")) if existing_cr_meta.get("mode") == "url" else ""
        input_cr_url = st.text_input(
            "或直接貼上雲端結案報告連結 (Google Drive / SharePoint / OneDrive URL)",
            value=default_cr_url,
            placeholder="https://...",
            key=f"abn_cr_url_{db_key}",
        )

    if st.button("💾 儲存 Case 狀態、Feedback 與結案報告至雲端 (Save to Cloud)", type="primary", use_container_width=True):
        uploaded_drive_meta = None
        if uploaded_cr_file is not None:
            raw_cr_b = uploaded_cr_file.getvalue()
            if raw_cr_b:
                cr_fname = str(getattr(uploaded_cr_file, "name", "") or "Closure_Report.pptx").strip()
                cr_mime = str(getattr(uploaded_cr_file, "type", "") or "").strip() or guess_closure_report_mime(cr_fname)
                with st.spinner(f"☁️ 正在將「{cr_fname}」上傳至 Google Drive 資料夾..."):
                    up_res = upload_closure_report_to_gas_drive(
                        orig_fname=cr_fname,
                        mime_type=cr_mime,
                        file_bytes=raw_cr_b,
                        wafer_id=wid_s,
                        issue_id=iss_id_hdr,
                        cleanup_case_key=(db_key if existing_cr_meta.get("mode") == "chunks" else ""),
                    )
                if not up_res.get("ok"):
                    st.error(f"⚠️ 結案報告上傳至 Google Drive 失敗：{up_res.get('error', '未知錯誤')}")
                    return
                uploaded_drive_meta = {
                    "mode": "url",
                    "name": cr_fname,
                    "url": up_res["url"],
                    "file_id": up_res.get("file_id", ""),
                    "size": len(raw_cr_b),
                }
        st.session_state.case_notepad_open = False
        st.session_state.abnormal_case_save_action = {
            "case_kind": case_kind,
            "db_key": db_key,
            "module": mod_name,
            "tool_id": tool_id,
            "tool_name": tool_name,
            "wafer_id": wid_s,
            "step": step_s,
            "status": picked_status,
            "filed_time": picked_filed_time_str,
            "defect_type": picked_dtype.strip() if case_kind == "DEF" else "",
            "feedback": fb_input.strip(),
            "existing_cr_meta": existing_cr_meta,
            "remove_cr": bool(remove_existing_cr),
            "uploaded_drive_meta": uploaded_drive_meta,
            "cr_url_input": input_cr_url.strip(),
        }
        for k_cl in (
            fb_key,
            f"abn_st_sel_{db_key}",
            f"abn_ft_dt_{db_key}",
            f"abn_ft_ap_{db_key}",
            f"abn_dtype_in_{db_key}",
            f"abn_cr_rm_{db_key}",
            f"abn_cr_file_{db_key}",
            f"abn_cr_url_{db_key}",
        ):
            st.session_state.pop(k_cl, None)
        st.rerun()

def _open_abnormal_case_dialog_clean(case_item, abnormal_case_db_map):
    db_key = str(case_item["db_key"])
    for k_pop in (
        f"abn_fb_txt_{db_key}",
        f"abn_st_sel_{db_key}",
        f"abn_ft_dt_{db_key}",
        f"abn_ft_ap_{db_key}",
        f"abn_dtype_in_{db_key}",
        f"abn_cr_rm_{db_key}",
        f"abn_cr_file_{db_key}",
        f"abn_cr_url_{db_key}",
    ):
        st.session_state.pop(k_pop, None)
    st.session_state.case_notepad_open = True
    show_abnormal_case_feedback_dialog(
        case_item,
        abnormal_case_db_map.get(db_key.upper(), {}),
    )

@st.cache_data(show_spinner=False)
def _download_cached_img_bytes_for_ppt(img_url):
    try:
        sess = _get_http_session()
        r = sess.get(img_url, timeout=12)
        if r.status_code == 200 and r.content:
            return r.content
    except Exception:
        pass
    return b""

def _prepare_normalized_ppt_image(raw_url_or_data):
    """以 100% 原始解析度保留原圖 bytes 輸出至 PPT（僅在有 EXIF 旋轉標籤時無損轉正，絕不壓縮降解析度）"""
    u = str(raw_url_or_data or "").strip()
    if not u:
        return None
    raw_bytes = b""
    if u.lower().startswith("data:image/"):
        try:
            b64_p = u.split(",", 1)[1] if "," in u else u
            raw_bytes = base64.b64decode(b64_p)
        except Exception:
            raw_bytes = b""
    elif u.lower().startswith(("http://", "https://")):
        raw_bytes = _download_cached_img_bytes_for_ppt(u)
    if not raw_bytes:
        return None
    try:
        from PIL import Image as PILImage, ImageOps
        with PILImage.open(BytesIO(raw_bytes)) as im:
            exif_orient = im.getexif().get(274, 1) if hasattr(im, "getexif") else 1
            fmt = (im.format or "").upper()
            if exif_orient and exif_orient != 1:
                im_fixed = ImageOps.exif_transpose(im)
                w_px, h_px = im_fixed.size
                buf = BytesIO()
                if fmt in ("JPEG", "JPG") and im_fixed.mode == "RGB":
                    im_fixed.save(buf, format="JPEG", quality=96, subsampling=0)
                else:
                    im_fixed.save(buf, format="PNG")
                return (buf.getvalue(), w_px, h_px)
            w_px, h_px = im.size
            if w_px <= 0 or h_px <= 0:
                return None
            if fmt in ("PNG", "JPEG", "JPG", "GIF", "BMP", "TIFF") and im.mode in ("RGB", "RGBA", "L", "P"):
                return (raw_bytes, w_px, h_px)
            conv = im.convert("RGBA" if "A" in im.mode else "RGB")
            buf = BytesIO()
            conv.save(buf, format="PNG")
            return (buf.getvalue(), w_px, h_px)
    except Exception:
        return (raw_bytes, 4, 3)

def _format_issue_time_ampm(raw_time_str):
    """將檢驗時間轉為『YYYY/MM/DD\nAM/PM HH:MM』雙行格式；若無有效日期則回傳 (placeholder_str, False)"""
    dt = _ppt_parse_dt(raw_time_str)
    if dt is None:
        return ("日期\nAM/PM", False)
    ampm = "AM" if dt.hour < 12 else "PM"
    hr12 = dt.hour % 12 or 12
    return (f"{dt.strftime('%Y/%m/%d')}\n{ampm} {hr12:02d}:{dt.minute:02d}", True)

def _ppt_set_custom_borders(cell, top_c=None, bottom_c="E9ECEF", left_c=None, right_c=None, width_emu="12700"):
    tcPr = cell._tc.get_or_add_tcPr()
    edge_map = {"lnT": top_c, "lnB": bottom_c, "lnL": left_c, "lnR": right_c}
    for tag_e, col_hex in edge_map.items():
        old = tcPr.find(qn(f"a:{tag_e}"))
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(f"a:{tag_e}")
        if col_hex:
            ln.set("w", str(width_emu))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = OxmlElement("a:solidFill")
            srgb = OxmlElement("a:srgbClr")
            srgb.set("val", col_hex)
            sf.append(srgb)
            ln.append(sf)
        else:
            ln.append(OxmlElement("a:noFill"))
        tcPr.append(ln)

def generate_defect_report_pptx_bytes(case_item):
    """依指定『Issue & Action | 異常與改善追蹤 (各PI)』版面產出單頁 100% 原生可編輯 PowerPoint (.pptx)"""
    prs = Presentation()
    _ppt_apply_default_jhenghei_theme(prs)
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    NAVY_RGB = (18, 53, 82)       # #123552 深藍表頭與主標題
    TEAL_RGB = (14, 124, 123)     # #0E7C7B 左側青綠飾條
    GOLD_RGB = (191, 144, 0)      # #BF9000 金色分隔線
    CREAM_BOX_RGB = (254, 252, 230)
    CREAM_CELL_RGB = (253, 242, 208)
    DARK_TXT = (33, 37, 41)
    GRAY_HINT = (150, 150, 150)

    case_kind = str(case_item.get("case_kind", "DEF")).upper()
    wid_s = str(case_item.get("wafer_id", "")).strip() or "—"
    detect_owner = str(case_item.get("detect_owner", "")).strip()
    issue_id = str(case_item.get("issue_id", "ISS-ME-01")).strip()
    qc_id = str(case_item.get("qc_id", "QC-ME-01")).strip()
    act_id = str(case_item.get("act_id", "ACT-ME-01")).strip()
    proc_sec = str(case_item.get("proc_section", "")).strip()
    proc_step = str(case_item.get("proc_step", "")).strip()
    proc_desc = str(case_item.get("proc_step_desc", "")).strip()
    defect_desc = str(case_item.get("defect_desc", "")).strip()
    time_ampm_str, has_valid_time = _format_issue_time_ampm(case_item.get("detect_time_raw", ""))
    custom_ft_norm = format_filed_date_ampm_str(case_item.get("filed_time", ""))
    if custom_ft_norm and (bool(case_item.get("filed_time_custom")) or not has_valid_time):
        ft_p = custom_ft_norm.split()
        issue_log_time_str = f"{ft_p[0]}\n{ft_p[1]}" if len(ft_p) == 2 else custom_ft_norm
        has_issue_log_time = True
        if not has_valid_time:
            time_ampm_str = issue_log_time_str
            has_valid_time = True
    else:
        issue_log_time_str = time_ampm_str
        has_issue_log_time = has_valid_time

    # 1. 左上主標題 + 金色橫線 + Wafer ID / 發現異常人員
    tb_title = slide.shapes.add_textbox(Inches(0.45), Inches(0.30), Inches(7.25), Inches(0.62))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    p_t = tf_t.paragraphs[0]
    r_t = p_t.add_run()
    r_t.text = "Issue & Action | 異常與改善追蹤 (各PI)"
    _ppt_set_run_font(r_t, font_size=24, bold=True, color=NAVY_RGB)

    g_line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(0.45), Inches(1.00), Inches(7.78), Inches(1.00)
    )
    g_line.line.color.rgb = RGBColor(*GOLD_RGB)
    g_line.line.width = Pt(2.5)

    tb_sub = slide.shapes.add_textbox(Inches(0.45), Inches(1.08), Inches(7.25), Inches(0.38))
    tf_sub = tb_sub.text_frame
    tf_sub.word_wrap = True
    tf_sub.margin_left = tf_sub.margin_top = tf_sub.margin_right = tf_sub.margin_bottom = 0
    p_sub = tf_sub.paragraphs[0]

    r_w_lbl = p_sub.add_run()
    r_w_lbl.text = "Wafer ID : "
    _ppt_set_run_font(r_w_lbl, font_size=13.5, bold=False, color=(0, 0, 0))
    r_w_val = p_sub.add_run()
    r_w_val.text = wid_s
    _ppt_set_run_font(r_w_val, font_size=13.5, bold=True, color=DARK_TXT)

    r_sep = p_sub.add_run()
    r_sep.text = "    |    發現異常人員: "
    _ppt_set_run_font(r_sep, font_size=13.5, bold=False, color=(0, 0, 0))
    r_own_val = p_sub.add_run()
    r_own_val.text = detect_owner if detect_owner else "量測當站Stage Owner"
    _ppt_set_run_font(r_own_val, font_size=13.5, bold=bool(detect_owner), color=(DARK_TXT if detect_owner else GRAY_HINT))

    # 2. 右上角米黃色圓角框：自動撈取 Defect 圖片 或 原生可編輯 SPC Chart
    box_l, box_t, box_w, box_h = 7.78, 0.08, 5.40, 1.84
    media_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(box_l), Inches(box_t), Inches(box_w), Inches(box_h)
    )
    media_box.adjustments[0] = 0.14
    media_box.fill.solid()
    media_box.fill.fore_color.rgb = RGBColor(*CREAM_BOX_RGB)
    media_box.line.color.rgb = RGBColor(73, 80, 87)
    media_box.line.width = Pt(0.9)

    embedded_media_ok = False
    if case_kind == "OOC":
        pts_raw = list(case_item.get("_spc_series_pts") or [])
        if pts_raw:
            max_p = 18
            if len(pts_raw) > max_p:
                f_i = next(
                    (i for i, p in enumerate(pts_raw) if str(p.get("wafer_id", "")).strip().upper() == wid_s.upper()),
                    len(pts_raw) - 1,
                )
                st_i = max(0, min(len(pts_raw) - max_p, f_i - max_p + 4))
                pts_raw = pts_raw[st_i : st_i + max_p]

            tgt_v = case_item.get("_tgt_num")
            ucl_v = case_item.get("_ucl_num")
            lcl_v = case_item.get("_lcl_num")
            grp_nm = str(case_item.get("spc_group", "SPC")).strip()
            val_s_ooc = str(case_item.get("spc_val", "")).strip()

            tb_ch_hdr = slide.shapes.add_textbox(
                Inches(box_l + 0.14), Inches(box_t + 0.04), Inches(box_w - 0.28), Inches(0.24)
            )
            tf_ch = tb_ch_hdr.text_frame
            tf_ch.margin_left = tf_ch.margin_top = tf_ch.margin_right = tf_ch.margin_bottom = 0
            r_ch = tf_ch.paragraphs[0].add_run()
            r_ch.text = f"📉 {grp_nm}  (Wafer: {wid_s} ｜ 實測: {val_s_ooc})"
            _ppt_set_run_font(r_ch, font_size=9.5, bold=True, color=NAVY_RGB)

            cats_c = [str(p.get("wafer_id", "")) for p in pts_raw]
            vals_c = tuple(float(p["avg"]) for p in pts_raw)
            n_c = len(cats_c)

            cd_ooc = CategoryChartData()
            cd_ooc.categories = cats_c
            cd_ooc.add_series(grp_nm or "Mean", vals_c)
            roles_c = ["main"]
            if tgt_v is not None:
                cd_ooc.add_series("Target", tuple([float(tgt_v)] * n_c))
                roles_c.append("target")
            if ucl_v is not None:
                cd_ooc.add_series("UCL", tuple([float(ucl_v)] * n_c))
                roles_c.append("ucl")
            if lcl_v is not None:
                cd_ooc.add_series("LCL", tuple([float(lcl_v)] * n_c))
                roles_c.append("lcl")

            ch_sh = slide.shapes.add_chart(
                XL_CHART_TYPE.LINE_MARKERS,
                Inches(box_l + 0.08),
                Inches(box_t + 0.27),
                Inches(box_w - 0.16),
                Inches(box_h - 0.33),
                cd_ooc,
            )
            ch_obj = ch_sh.chart
            ch_obj.has_legend = False
            ch_obj.has_title = False
            c_xml = ch_obj._chartSpace.find(qn("c:chart"))
            if c_xml is not None:
                old_t = c_xml.find(qn("c:title"))
                if old_t is not None:
                    c_xml.remove(old_t)
                atd = c_xml.find(qn("c:autoTitleDeleted"))
                if atd is None:
                    atd = OxmlElement("c:autoTitleDeleted")
                    c_xml.insert(0, atd)
                atd.set("val", "1")

            for s_idx, r_role in enumerate(roles_c):
                ser_o = ch_obj.series[s_idx]
                if r_role == "main":
                    ser_o.format.line.color.rgb = RGBColor(13, 110, 253)
                    ser_o.format.line.width = Pt(1.6)
                    ser_o.marker.style = XL_MARKER_STYLE.CIRCLE
                    ser_o.marker.size = 5
                    ser_o.marker.format.fill.solid()
                    ser_o.marker.format.fill.fore_color.rgb = RGBColor(13, 110, 253)
                    ser_o.marker.format.line.color.rgb = RGBColor(13, 110, 253)
                    for p_i, v_p in enumerate(vals_c):
                        is_ooc_p = (ucl_v is not None and v_p > float(ucl_v)) or (lcl_v is not None and v_p < float(lcl_v))
                        if is_ooc_p:
                            pt_m = ser_o.points[p_i]
                            pt_m.marker.style = XL_MARKER_STYLE.CIRCLE
                            pt_m.marker.size = 8 if cats_c[p_i].strip().upper() == wid_s.upper() else 6
                            pt_m.marker.format.fill.solid()
                            pt_m.marker.format.fill.fore_color.rgb = RGBColor(220, 53, 69)
                            pt_m.marker.format.line.color.rgb = RGBColor(180, 20, 35)
                elif r_role == "target":
                    ser_o.format.line.color.rgb = RGBColor(25, 135, 84)
                    ser_o.format.line.width = Pt(1.3)
                    ser_o.marker.style = XL_MARKER_STYLE.NONE
                else:
                    ser_o.format.line.color.rgb = RGBColor(220, 53, 69)
                    ser_o.format.line.width = Pt(1.3)
                    ser_o.format.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
                    ser_o.marker.style = XL_MARKER_STYLE.NONE

            all_yv = list(vals_c) + [float(x) for x in (tgt_v, ucl_v, lcl_v) if x is not None]
            ymn, ymx = min(all_yv), max(all_yv)
            ypad = (ymx - ymn) * 0.18 if ymx > ymn else (abs(ymx) * 0.15 or 5.0)
            vax = ch_obj.value_axis
            vax.minimum_scale = round(ymn - ypad, 2)
            vax.maximum_scale = round(ymx + ypad, 2) if round(ymx + ypad, 2) > round(ymn - ypad, 2) else round(ymn - ypad, 2) + 10.0
            vax.tick_labels.font.size = Pt(7.5)
            vax.tick_labels.font.name = PPT_DEFAULT_FONT
            if vax.has_major_gridlines:
                vax.major_gridlines.format.line.color.rgb = RGBColor(233, 236, 239)
            cax = ch_obj.category_axis
            cax.tick_labels.font.size = Pt(7.2)
            cax.tick_labels.font.name = PPT_DEFAULT_FONT
            embedded_media_ok = True
    else:
        img_urls = parse_result_image_urls(case_item.get("defect_img_url", ""))
        loaded_imgs = []
        for iu in img_urls[:6]:
            prep = _prepare_normalized_ppt_image(iu)
            if prep is not None:
                loaded_imgs.append(prep)
        if loaded_imgs:
            n_im = len(loaded_imgs)
            grid_rows = 1 if n_im <= 3 else 2
            grid_cols = n_im if grid_rows == 1 else ((n_im + 1) // 2)

            pad_emu = int(Inches(0.08 if grid_rows == 2 else 0.10))
            gap_x_emu = int(Inches(0.10 if grid_rows == 2 else 0.12))
            gap_y_emu = int(Inches(0.07))
            box_l_emu = int(Inches(box_l))
            box_t_emu = int(Inches(box_t))
            box_w_emu = int(Inches(box_w))
            box_h_emu = int(Inches(box_h))

            avail_w_emu = float(box_w_emu - 2 * pad_emu - gap_x_emu * (grid_cols - 1))
            slot_w_emu = avail_w_emu / float(grid_cols)
            avail_h_emu = float(box_h_emu - 2 * pad_emu - gap_y_emu * (grid_rows - 1))
            slot_h_emu = avail_h_emu / float(grid_rows)

            # 先以 100% 原始尺寸嵌入原圖 (不指定 width/height)，再以單一等比例係數於 PPT 內縮放定位並鎖定長寬比
            pic_shapes = []
            for b_im, _, _ in loaded_imgs:
                pic_sh = slide.shapes.add_picture(BytesIO(b_im), 0, 0)
                orig_w_emu = float(pic_sh.width or Inches(2.0))
                orig_h_emu = float(pic_sh.height or Inches(1.5))
                scale_f = min(slot_w_emu / orig_w_emu, slot_h_emu / orig_h_emu)
                pic_sh.width = max(1, int(round(orig_w_emu * scale_f)))
                pic_sh.height = max(1, int(round(orig_h_emu * scale_f)))
                cNvPicPr = pic_sh._element.xpath(".//p:cNvPicPr")
                if cNvPicPr:
                    picLocks = cNvPicPr[0].find(qn("a:picLocks"))
                    if picLocks is None:
                        picLocks = OxmlElement("a:picLocks")
                        cNvPicPr[0].insert(0, picLocks)
                    picLocks.set("noChangeAspect", "1")
                pic_shapes.append(pic_sh)

            rows_of_pics = [pic_shapes[i : i + grid_cols] for i in range(0, len(pic_shapes), grid_cols)]
            row_max_hs = [max(p.height for p in r_list) for r_list in rows_of_pics]
            tot_h_emu = sum(row_max_hs) + gap_y_emu * (len(rows_of_pics) - 1)
            cur_y_emu = int(round(box_t_emu + (box_h_emu - tot_h_emu) / 2.0))

            for r_list, rh_emu in zip(rows_of_pics, row_max_hs):
                tot_w_emu = sum(p.width for p in r_list) + gap_x_emu * (len(r_list) - 1)
                cur_x_emu = int(round(box_l_emu + (box_w_emu - tot_w_emu) / 2.0))
                for pic_sh in r_list:
                    pic_sh.left = cur_x_emu
                    pic_sh.top = int(round(cur_y_emu + (rh_emu - pic_sh.height) / 2.0))
                    cur_x_emu += pic_sh.width + gap_x_emu
                cur_y_emu += rh_emu + gap_y_emu
            embedded_media_ok = True

    if not embedded_media_ok:
        media_box.vertical_anchor = MSO_ANCHOR.MIDDLE
        p_mb = media_box.text_frame.paragraphs[0]
        p_mb.alignment = PP_ALIGN.CENTER
        r_mb = p_mb.add_run()
        r_mb.text = "圖片 or SPC Chart (系統自動撈取)"
        _ppt_set_run_font(r_mb, font_size=13.5, bold=False, color=GRAY_HINT)

    def _add_sec_heading(top_y, title_str):
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(top_y + 0.03), Inches(0.06), Inches(0.27)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor(*TEAL_RGB)
        bar.line.fill.background()

        tb_h = slide.shapes.add_textbox(Inches(0.57), Inches(top_y), Inches(6.90), Inches(0.34))
        tf_h = tb_h.text_frame
        tf_h.margin_left = tf_h.margin_top = tf_h.margin_right = tf_h.margin_bottom = 0
        rh = tf_h.paragraphs[0].add_run()
        rh.text = title_str
        _ppt_set_run_font(rh, font_size=15.0, bold=True, color=NAVY_RGB)

    def _build_report_table(top_y, hdr_h, row_h, col_widths_list, headers_list, cells_spec):
        n_c = len(col_widths_list)
        t_sh = slide.shapes.add_table(
            2, n_c, Inches(0.55), Inches(top_y), Inches(sum(col_widths_list)), Inches(hdr_h + row_h)
        )
        tbl = t_sh.table
        t_pr = tbl._tbl.tblPr
        st_el = t_pr.find(qn("a:tableStyleId"))
        if st_el is not None:
            t_pr.remove(st_el)

        for ci, cw in enumerate(col_widths_list):
            tbl.columns[ci].width = Inches(cw)
        tbl.rows[0].height = Inches(hdr_h)
        tbl.rows[1].height = Inches(row_h)

        for ci, h_txt in enumerate(headers_list):
            hc = tbl.cell(0, ci)
            hc.fill.solid()
            hc.fill.fore_color.rgb = RGBColor(*NAVY_RGB)
            _ppt_set_custom_borders(
                hc,
                top_c="FFFFFF",
                bottom_c="FFFFFF",
                left_c=("FFFFFF" if ci > 0 else None),
                right_c=("FFFFFF" if ci < n_c - 1 else None),
                width_emu="12700",
            )
            _ppt_set_cell_text(hc, h_txt, font_size=10.0, bold=True, color=(255, 255, 255), align=PP_ALIGN.CENTER)

        for ci, c_sp in enumerate(cells_spec):
            dc = tbl.cell(1, ci)
            dc.fill.solid()
            dc.fill.fore_color.rgb = RGBColor(*c_sp.get("bg", (255, 255, 255)))
            _ppt_set_custom_borders(
                dc,
                top_c="123552",
                bottom_c="212529",
                left_c="212529",
                right_c="212529",
                width_emu="9525",
            )
            _ppt_set_cell_text(
                dc,
                c_sp.get("text", ""),
                font_size=c_sp.get("size", 9.5),
                bold=c_sp.get("bold", False),
                color=c_sp.get("color", DARK_TXT),
                align=c_sp.get("align", PP_ALIGN.LEFT),
            )

    # 3. Section 1: Issue Log | 保留異常事實、影響與處置
    _add_sec_heading(1.56, "Issue Log | 保留異常事實、影響與處置")
    proc_step_line = f"Step {proc_step}: {proc_desc}" if (proc_step and proc_desc) else (proc_desc or f"Step {proc_step}")
    proc_cell_txt = f"{proc_sec}\n{proc_step_line}".strip() if proc_sec else proc_step_line

    dtype_fallback_s = str(case_item.get("Defect Type", "")).strip()
    if defect_desc:
        abn_fact_txt, abn_fact_col = defect_desc, DARK_TXT
    elif case_kind == "DEF" and dtype_fallback_s and dtype_fallback_s != "待分類":
        abn_fact_txt, abn_fact_col = dtype_fallback_s, DARK_TXT
    elif case_kind == "OOC":
        g_s = str(case_item.get("spc_group", "")).strip()
        v_s = str(case_item.get("spc_val", "")).strip()
        l_s = str(case_item.get("lcl_str", "")).strip()
        u_s = str(case_item.get("ucl_str", "")).strip()
        abn_fact_txt = f"[{g_s}] 實測 {v_s} OOC\n(Spec: {l_s} ~ {u_s})"
        abn_fact_col = DARK_TXT
    else:
        abn_fact_txt, abn_fact_col = "自行填寫", GRAY_HINT

    # 證據紀錄自動判定：OOC -> SPC Chart；有照片 -> OM照片；否則 -> 自行填寫
    has_def_photos = bool(parse_result_image_urls(case_item.get("defect_img_url", "")))
    if case_kind == "OOC":
        evd_rec_txt, evd_rec_col = "SPC Chart", DARK_TXT
    elif has_def_photos:
        evd_rec_txt, evd_rec_col = "OM照片", DARK_TXT
    else:
        evd_rec_txt, evd_rec_col = "自行填寫", GRAY_HINT

    _build_report_table(
        top_y=1.98,
        hdr_h=0.40,
        row_h=0.84,
        col_widths_list=[1.26, 1.98, 1.68, 1.66, 1.28, 1.62, 1.44, 1.26],
        headers_list=["Issue", "時間", "製程", "異常事實", "證據紀錄", "評估後製程風險", "暫行 or 過站", "備註"],
        cells_spec=[
            {"text": issue_id, "bold": True, "color": DARK_TXT},
            {"text": issue_log_time_str, "color": (DARK_TXT if has_issue_log_time else GRAY_HINT)},
            {"text": proc_cell_txt, "color": DARK_TXT, "size": 9.0},
            {"text": abn_fact_txt, "color": abn_fact_col, "size": 9.0},
            {"text": evd_rec_txt, "color": evd_rec_col},
            {"text": "自行填寫", "color": GRAY_HINT},
            {"text": "自行填寫", "color": GRAY_HINT},
            {"text": "自行填寫", "color": GRAY_HINT},
        ],
    )

    # 4. Section 2: 異常QC檢驗紀錄
    # 重新進站時間：抓取當站 Check Out Time；重新進站收件人：抓取下一站進站 Stage Owner
    reentry_time_str, has_reentry_time = _format_issue_time_ampm(case_item.get("reentry_time_raw", ""))
    reentry_disp_txt = reentry_time_str if has_reentry_time else "自行填寫"
    reentry_disp_col = DARK_TXT if has_reentry_time else GRAY_HINT

    next_owner_s = str(case_item.get("next_stage_owner", "")).strip()
    next_owner_txt = next_owner_s if next_owner_s else "自行填寫"
    next_owner_col = DARK_TXT if next_owner_s else GRAY_HINT

    _add_sec_heading(3.34, "異常QC檢驗紀錄")
    _build_report_table(
        top_y=3.70,
        hdr_h=0.68,
        row_h=0.80,
        col_widths_list=[1.18, 1.02, 1.12, 2.50, 1.12, 3.00, 1.22, 1.02],
        headers_list=[
            "QC ID",
            "檢驗時間",
            "Issue編號",
            "異常檢驗紀錄",
            "Owner",
            "判定:\n報廢or Rework or 過站\n(原因)",
            "重新進站\n時間",
            "重新進站\n收件人",
        ],
        cells_spec=[
            {"text": qc_id, "bold": True, "color": DARK_TXT},
            {"text": time_ampm_str, "color": (DARK_TXT if has_valid_time else GRAY_HINT)},
            {"text": issue_id, "bold": True, "color": DARK_TXT},
            {"text": "自行填寫", "color": GRAY_HINT},
            {
                "text": (detect_owner if detect_owner else "量測站點工程師"),
                "color": (DARK_TXT if detect_owner else GRAY_HINT),
                "align": PP_ALIGN.CENTER,
            },
            {"text": "自行填寫", "color": GRAY_HINT},
            {
                "text": reentry_disp_txt,
                "color": reentry_disp_col,
                "bg": CREAM_CELL_RGB,
                "align": PP_ALIGN.CENTER,
                "size": 9.0,
            },
            {
                "text": next_owner_txt,
                "color": next_owner_col,
                "align": PP_ALIGN.CENTER,
            },
        ],
    )

    # 5. Section 3: Action Item | 異常追蹤與結案 (若有結案報告自動標示 EVD-(模組代號)-(issue編號號碼))
    ACTION_DEFAULT_STATUS_RGB = (155, 55, 25)
    cr_meta_rpt = case_item.get("closure_meta") or {}
    evd_cell_txt = (
        derive_evd_id_from_issue_id(issue_id, case_item.get("Module", ""))
        if has_valid_closure_report(cr_meta_rpt)
        else ""
    )
    _add_sec_heading(5.34, "Action Item | 異常追蹤與結案")
    _build_report_table(
        top_y=5.70,
        hdr_h=0.54,
        row_h=0.78,
        col_widths_list=[1.42, 1.32, 2.44, 1.18, 2.80, 1.38, 1.64],
        headers_list=[
            "Action ID",
            "Issue編號",
            "改善措施",
            "Owner",
            "立案日期/結案日期",
            "狀態",
            "工程證據\nEvidence",
        ],
        cells_spec=[
            {"text": act_id, "bold": True, "color": DARK_TXT},
            {"text": issue_id, "bold": True, "color": DARK_TXT},
            {"text": "自行填寫", "color": GRAY_HINT},
            {"text": "自行填寫", "color": GRAY_HINT, "align": PP_ALIGN.CENTER},
            {"text": "", "color": DARK_TXT},
            {
                "text": "立案中",
                "bold": True,
                "color": ACTION_DEFAULT_STATUS_RGB,
                "bg": CREAM_CELL_RGB,
                "align": PP_ALIGN.CENTER,
            },
            {
                "text": evd_cell_txt,
                "bold": bool(evd_cell_txt),
                "color": DARK_TXT,
                "bg": CREAM_CELL_RGB,
                "align": PP_ALIGN.CENTER,
            },
        ],
    )

    out_io = BytesIO()
    prs.save(out_io)
    return out_io.getvalue()

def _generate_minimal_xlsx_fallback_bytes(headers_list, rows_2d):
    """零相依性純 Python OpenXML (.xlsx) 備援產生器：即使執行環境未安裝 openpyxl 亦能穩定匯出標準 Excel 檔案"""
    def _xml_esc(val):
        s = str(val if val is not None else "")
        s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

    def _col_let(idx_1):
        res = ""
        n = idx_1
        while n > 0:
            n, rem = divmod(n - 1, 26)
            res = chr(65 + rem) + res
        return res

    sheet_rows_xml = []
    all_r = [headers_list] + list(rows_2d)
    for r_i, r_vals in enumerate(all_r, 1):
        cells_xml = []
        for c_i, v in enumerate(r_vals, 1):
            ref = f"{_col_let(c_i)}{r_i}"
            cells_xml.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{_xml_esc(v)}</t></is></c>')
        sheet_rows_xml.append(f'<row r="{r_i}">{"".join(cells_xml)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(sheet_rows_xml)}</sheetData>'
        '</worksheet>'
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Defect Case 總表" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    )
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()

def generate_total_defect_cases_excel_bytes(defect_cases_list):
    """
    產出專業排版的『總 Defect Case 追蹤報表 (.xlsx)』：
    - 分頁 1『Defect Case 總表』：完整收錄所有模組之 Defect Case 明細、立案時間 (日期 & AM/PM)、狀態條件格式與下拉選單、篩選器與凍結窗格
    - 分頁 2『模組與類型統計』：以動態 COUNTIFS / SUM 公式彙整各製程模組與 Defect Type 件數、結案率，並內嵌模組案件統計圖表
    """
    cases = list(defect_cases_list or [])
    sig = tuple(
        (
            c.get("db_key", ""),
            c.get("issue_id", ""),
            c.get("wafer_id", ""),
            c.get("filed_time", ""),
            c.get("Status", ""),
            c.get("Module", ""),
            c.get("proc_section", ""),
            c.get("proc_step", ""),
            c.get("Tool ID", ""),
            c.get("Defect Type", ""),
            c.get("defect_desc", ""),
            c.get("_raw_feedback", ""),
            c.get("defect_img_url", ""),
            str(c.get("closure_meta") or ""),
        )
        for c in cases
    )
    cached_xl = st.session_state.get("_cc_total_defect_xlsx_cache")
    if cached_xl and cached_xl.get("sig") == sig:
        return cached_xl["bytes"]

    headers = [
        "項次",
        "Issue ID",
        "Wafer ID",
        "立案時間",
        "Status",
        "Module",
        "製程Section",
        "製程步驟",
        "檢驗站點",
        "Tool ID",
        "Tool Name",
        "發現異常人員",
        "重新進站時間",
        "重新進站收件人",
        "Defect Type",
        "異常事實 (Defect Description)",
        "Feedback 分析與對策",
        "Defect 圖片連結",
        "結案報告",
    ]

    prepared_rows = []
    distinct_dtypes = []
    for idx_1, dc in enumerate(cases, 1):
        c_iss = str(dc.get("issue_id", "")).strip()
        c_wid = str(dc.get("wafer_id", "")).strip()
        c_ftime = format_filed_date_ampm_str(dc.get("filed_time", "")) or format_filed_date_ampm_str(dc.get("detect_time_raw", ""))
        c_st = normalize_case_track_status(dc.get("Status", "Open"))
        c_mod = str(dc.get("Module", "")).strip()
        c_psec = str(dc.get("proc_section", "")).strip()
        c_pstep = str(dc.get("proc_step", "")).strip()
        c_pdesc = str(dc.get("proc_step_desc", "")).strip()
        proc_step_disp = f"Step {c_pstep}: {c_pdesc}".strip(": ") if (c_pstep or c_pdesc) else ""

        c_step = str(dc.get("step", "")).strip()
        c_desc = str(dc.get("step_desc", "")).strip()
        sub_i = int(dc.get("sub_defect_idx", 1) or 1)
        sub_tot = int(dc.get("sub_defect_total", 1) or 1)
        sub_tag = f" (同站 {sub_i}/{sub_tot})" if sub_tot > 1 else ""
        insp_step_disp = (f"Step {c_step}: {c_desc}".strip(": ") + sub_tag) if (c_step or c_desc) else ""

        c_tid = str(dc.get("Tool ID", "")).strip()
        c_tname = str(dc.get("Tool Name", "")).strip()
        c_owner = str(dc.get("detect_owner", "")).strip()

        re_t_str, has_re_t = _format_issue_time_ampm(dc.get("reentry_time_raw", ""))
        re_disp = re_t_str.replace("\n", " ") if has_re_t else ""
        nxt_own = str(dc.get("next_stage_owner", "")).strip()

        c_dtype = str(dc.get("Defect Type", "")).strip() or "待分類"
        if c_dtype not in distinct_dtypes:
            distinct_dtypes.append(c_dtype)
        c_def_desc = str(dc.get("defect_desc", "")).strip()
        clean_fb = strip_case_rich_tags(dc.get("_raw_feedback", "")).strip()

        parsed_imgs = parse_result_image_urls(dc.get("defect_img_url", ""))
        http_imgs = [u for u in parsed_imgs if u.lower().startswith(("http://", "https://"))]
        inlined_cnt = len(parsed_imgs) - len(http_imgs)
        if http_imgs and inlined_cnt > 0:
            img_disp = "\n".join(http_imgs) + f"\n(另含 {inlined_cnt} 張內嵌圖片)"
        elif http_imgs:
            img_disp = "\n".join(http_imgs)
        elif inlined_cnt > 0:
            img_disp = f"(已上傳 {inlined_cnt} 張圖片，同步圖床中)"
        else:
            img_disp = ""

        cr_meta = dc.get("closure_meta") or {}
        cr_mode = str(cr_meta.get("mode", ""))
        c_evd = derive_evd_id_from_issue_id(c_iss, c_mod)
        if cr_mode == "url" and str(cr_meta.get("url", "")).strip():
            cr_link = str(cr_meta["url"]).strip()
            cr_disp = f"[{c_evd}] {cr_link}"
        elif cr_mode == "chunks":
            cr_disp = f"[{c_evd}] 已上傳檔案: {cr_meta.get('name', '結案報告')}"
            cr_link = ""
        else:
            cr_disp = "未上傳"
            cr_link = ""

        prepared_rows.append({
            "values": [
                idx_1,
                c_iss,
                c_wid,
                c_ftime,
                c_st,
                c_mod,
                c_psec,
                proc_step_disp,
                insp_step_disp,
                c_tid,
                c_tname,
                c_owner,
                re_disp,
                nxt_own,
                c_dtype,
                c_def_desc,
                clean_fb,
                img_disp,
                cr_disp,
            ],
            "first_http_img": (http_imgs[0] if len(http_imgs) == 1 else ""),
            "cr_link": cr_link,
        })

    if not HAS_OPENPYXL_GEN:
        out_b = _generate_minimal_xlsx_fallback_bytes(headers, [r["values"] for r in prepared_rows])
        st.session_state["_cc_total_defect_xlsx_cache"] = {"sig": sig, "bytes": out_b}
        return out_b

    tw_tz_x = datetime.timezone(datetime.timedelta(hours=8))
    now_x_str = datetime.datetime.now(tw_tz_x).strftime("%Y/%m/%d %H:%M")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Defect Case 總表"
    ws.views.sheetView[0].showGridLines = True

    FONT_NAME = "Microsoft JhengHei"
    NAVY_HEX = "123552"
    SUB_BG_HEX = "EEF3F8"
    ZEBRA_HEX = "F8FAFC"
    BORDER_HEX = "D0D7DE"

    thin_side = XlSide(border_style="thin", color=BORDER_HEX)
    med_navy_bottom = XlSide(border_style="medium", color=NAVY_HEX)
    cell_border = XlBorder(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    hdr_border = XlBorder(
        left=XlSide(border_style="thin", color="2B547E"),
        right=XlSide(border_style="thin", color="2B547E"),
        top=med_navy_bottom,
        bottom=med_navy_bottom,
    )

    # 頂部報表標題橫幅 (Row 1 ~ Row 2)
    n_cols_xl = len(headers)
    last_col_let = xl_get_col_letter(n_cols_xl)
    ws.merge_cells(f"A1:{last_col_let}1")
    ws["A1"] = "TSRI Lot Tracing System — Total Defect Case 異常與改善追蹤總表"
    ws["A1"].font = XlFont(name=FONT_NAME, size=15, bold=True, color="FFFFFF")
    ws["A1"].fill = XlPatternFill(fill_type="solid", fgColor=NAVY_HEX)
    ws["A1"].alignment = XlAlignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    ws.merge_cells(f"A2:{last_col_let}2")
    open_cnt = sum(1 for r in prepared_rows if r["values"][4] == "Open")
    close_cnt = sum(1 for r in prepared_rows if r["values"][4] == "Close")
    ws["A2"] = (
        f"匯出時間：{now_x_str} (UTC+8)   ｜   總案件數：{len(prepared_rows)} 件   "
        f"（Open：{open_cnt} 件 ／ Close：{close_cnt} 件）"
    )
    ws["A2"].font = XlFont(name=FONT_NAME, size=10, bold=True, color="123552")
    ws["A2"].fill = XlPatternFill(fill_type="solid", fgColor=SUB_BG_HEX)
    ws["A2"].alignment = XlAlignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22

    # 表頭列 (Row 3)
    HDR_ROW = 3
    ws.row_dimensions[HDR_ROW].height = 28
    hdr_fill = XlPatternFill(fill_type="solid", fgColor="1B4965")
    hdr_font = XlFont(name=FONT_NAME, size=10.5, bold=True, color="FFFFFF")
    for c_i, h_text in enumerate(headers, 1):
        hc = ws.cell(row=HDR_ROW, column=c_i, value=h_text)
        hc.font = hdr_font
        hc.fill = hdr_fill
        hc.border = hdr_border
        hc.alignment = XlAlignment(horizontal="center", vertical="center", wrap_text=True)

    status_fills = {
        "Open": XlPatternFill(fill_type="solid", fgColor="FFE3E3"),
        "Close": XlPatternFill(fill_type="solid", fgColor="E9ECEF"),
    }
    status_fonts = {
        "Open": XlFont(name=FONT_NAME, size=10, bold=True, color="C92A2A"),
        "Close": XlFont(name=FONT_NAME, size=10, bold=True, color="495057"),
    }
    zebra_fill = XlPatternFill(fill_type="solid", fgColor=ZEBRA_HEX)
    white_fill = XlPatternFill(fill_type="solid", fgColor="FFFFFF")
    center_cols = {1, 2, 3, 4, 5, 6, 10, 12, 13, 14}

    DATA_START_ROW = 4
    if not prepared_rows:
        ws.merge_cells(f"A4:{last_col_let}4")
        c_empty = ws.cell(row=4, column=1, value="目前尚無任何 Defect Case 紀錄")
        c_empty.font = XlFont(name=FONT_NAME, size=10.5, italic=True, color="868E96")
        c_empty.alignment = XlAlignment(horizontal="center", vertical="center")
        ws.row_dimensions[4].height = 28
        data_end_row = 4
    else:
        for offset_r, r_item in enumerate(prepared_rows):
            cur_r = DATA_START_ROW + offset_r
            vals = r_item["values"]
            row_base_fill = zebra_fill if (offset_r % 2 == 1) else white_fill
            max_lines_in_row = 1

            for c_i, val in enumerate(vals, 1):
                cell = ws.cell(row=cur_r, column=c_i, value=val)
                cell.border = cell_border
                s_val = str(val or "")
                line_est = max(1, len(s_val.splitlines()))
                if c_i in (16, 17) and len(s_val) > 26:
                    line_est = max(line_est, (len(s_val) // 26) + 1)
                if line_est > max_lines_in_row:
                    max_lines_in_row = line_est

                if c_i == 5:
                    st_k = normalize_case_track_status(s_val)
                    cell.fill = status_fills.get(st_k, white_fill)
                    cell.font = status_fonts.get(st_k, XlFont(name=FONT_NAME, size=10, bold=True))
                    cell.alignment = XlAlignment(horizontal="center", vertical="center")
                elif c_i == 2:
                    cell.fill = row_base_fill
                    cell.font = XlFont(name=FONT_NAME, size=10, bold=True, color="123552")
                    cell.alignment = XlAlignment(horizontal="center", vertical="center")
                elif c_i == 3:
                    cell.fill = row_base_fill
                    cell.font = XlFont(name=FONT_NAME, size=10, bold=True, color="212529")
                    cell.alignment = XlAlignment(horizontal="center", vertical="center")
                elif c_i == 18 and r_item["first_http_img"]:
                    cell.fill = row_base_fill
                    cell.hyperlink = r_item["first_http_img"]
                    cell.font = XlFont(name=FONT_NAME, size=9.5, underline="single", color="0D6EFD")
                    cell.alignment = XlAlignment(horizontal="left", vertical="center", wrap_text=True)
                elif c_i == 19 and r_item["cr_link"]:
                    cell.fill = row_base_fill
                    cell.hyperlink = r_item["cr_link"]
                    cell.font = XlFont(name=FONT_NAME, size=9.5, underline="single", color="0D6EFD")
                    cell.alignment = XlAlignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.fill = row_base_fill
                    cell.font = XlFont(name=FONT_NAME, size=10, bold=(c_i in (4, 15)), color="212529")
                    h_al = "center" if c_i in center_cols else "left"
                    cell.alignment = XlAlignment(horizontal=h_al, vertical="center", wrap_text=True)

            ws.row_dimensions[cur_r].height = min(135, max(24, max_lines_in_row * 16 + 8))
        data_end_row = DATA_START_ROW + len(prepared_rows) - 1

        # Status 下拉選單驗證與動態條件格式 (於 Excel 內直接切換 Open / Close 時自動變色)
        dv_status = XlDataValidation(type="list", formula1='"Open,Close"', allow_blank=False)
        ws.add_data_validation(dv_status)
        st_range = f"E{DATA_START_ROW}:E{data_end_row}"
        dv_status.add(st_range)
        for st_lbl_cf in ("Open", "Close"):
            ws.conditional_formatting.add(
                st_range,
                XlCellIsRule(
                    operator="equal",
                    formula=[f'"{st_lbl_cf}"'],
                    stopIfTrue=True,
                    fill=status_fills[st_lbl_cf],
                    font=status_fonts[st_lbl_cf],
                ),
            )

    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A{HDR_ROW}:{last_col_let}{data_end_row}"

    col_widths_xl = [6, 13, 14, 15, 11, 10, 22, 24, 24, 12, 16, 14, 18, 14, 16, 34, 40, 32, 22]
    for c_i, w_val in enumerate(col_widths_xl, 1):
        ws.column_dimensions[xl_get_col_letter(c_i)].width = w_val

    # =====================================================================
    # 分頁 2：模組與類型統計 (Summary Dashboard + 動態公式 + 圖表)
    # =====================================================================
    ws_sum = wb.create_sheet(title="模組與類型統計")
    ws_sum.views.sheetView[0].showGridLines = True

    ws_sum.merge_cells("A1:E1")
    ws_sum["A1"] = "Defect Case 模組與缺陷類型統計總覽 (Summary Dashboard)"
    ws_sum["A1"].font = XlFont(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
    ws_sum["A1"].fill = XlPatternFill(fill_type="solid", fgColor=NAVY_HEX)
    ws_sum["A1"].alignment = XlAlignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 30

    ws_sum["A3"] = "📌 各製程模組 (Module) 案件狀態統計"
    ws_sum["A3"].font = XlFont(name=FONT_NAME, size=11.5, bold=True, color="123552")
    ws_sum.row_dimensions[3].height = 22

    sum_headers = ["Module", "Open", "Close", "總案件數", "結案率"]
    ws_sum.row_dimensions[4].height = 25
    for c_i, sh_txt in enumerate(sum_headers, 1):
        sc = ws_sum.cell(row=4, column=c_i, value=sh_txt)
        sc.font = hdr_font
        sc.fill = hdr_fill
        sc.border = hdr_border
        sc.alignment = XlAlignment(horizontal="center", vertical="center")

    sheet1_ref = "'Defect Case 總表'"
    mod_end_r = max(DATA_START_ROW, data_end_row)
    has_real_rows = len(prepared_rows) > 0

    for m_offset, mod_nm in enumerate(CASE_CENTER_MODULES):
        r_m = 5 + m_offset
        ws_sum.row_dimensions[r_m].height = 22
        r_fill = zebra_fill if (m_offset % 2 == 1) else white_fill

        c_m = ws_sum.cell(row=r_m, column=1, value=mod_nm)
        c_m.font = XlFont(name=FONT_NAME, size=10, bold=True, color="123552")
        c_m.fill = r_fill
        c_m.border = cell_border
        c_m.alignment = XlAlignment(horizontal="center", vertical="center")

        if has_real_rows:
            f_open = f'=COUNTIFS({sheet1_ref}!$F${DATA_START_ROW}:$F${mod_end_r}, A{r_m}, {sheet1_ref}!$E${DATA_START_ROW}:$E${mod_end_r}, "Open")'
            f_cls = f'=COUNTIFS({sheet1_ref}!$F${DATA_START_ROW}:$F${mod_end_r}, A{r_m}, {sheet1_ref}!$E${DATA_START_ROW}:$E${mod_end_r}, "Close")'
        else:
            f_open = f_cls = 0

        c_op = ws_sum.cell(row=r_m, column=2, value=f_open)
        c_op.font = XlFont(name=FONT_NAME, size=10, bold=True, color="C92A2A")
        c_op.fill = r_fill
        c_op.border = cell_border
        c_op.alignment = XlAlignment(horizontal="center", vertical="center")
        c_op.number_format = "0"

        c_cl = ws_sum.cell(row=r_m, column=3, value=f_cls)
        c_cl.font = XlFont(name=FONT_NAME, size=10, color="212529")
        c_cl.fill = r_fill
        c_cl.border = cell_border
        c_cl.alignment = XlAlignment(horizontal="center", vertical="center")
        c_cl.number_format = "0"

        c_tot = ws_sum.cell(row=r_m, column=4, value=f"=SUM(B{r_m}:C{r_m})")
        c_tot.font = XlFont(name=FONT_NAME, size=10, bold=True, color="212529")
        c_tot.fill = r_fill
        c_tot.border = cell_border
        c_tot.alignment = XlAlignment(horizontal="center", vertical="center")
        c_tot.number_format = "0"

        c_rate = ws_sum.cell(row=r_m, column=5, value=f"=IFERROR(C{r_m}/D{r_m}, 0)")
        c_rate.font = XlFont(name=FONT_NAME, size=10, color="198754")
        c_rate.fill = r_fill
        c_rate.border = cell_border
        c_rate.alignment = XlAlignment(horizontal="center", vertical="center")
        c_rate.number_format = "0.0%"

    tot_row_m = 5 + len(CASE_CENTER_MODULES)
    ws_sum.row_dimensions[tot_row_m].height = 24
    tot_fill = XlPatternFill(fill_type="solid", fgColor=SUB_BG_HEX)
    c_tlbl = ws_sum.cell(row=tot_row_m, column=1, value="Total 合計")
    c_tlbl.font = XlFont(name=FONT_NAME, size=10.5, bold=True, color="123552")
    c_tlbl.fill = tot_fill
    c_tlbl.border = hdr_border
    c_tlbl.alignment = XlAlignment(horizontal="center", vertical="center")

    for col_i_t in range(2, 5):
        col_l = xl_get_col_letter(col_i_t)
        ct_cell = ws_sum.cell(row=tot_row_m, column=col_i_t, value=f"=SUM({col_l}5:{col_l}{tot_row_m - 1})")
        ct_cell.font = XlFont(name=FONT_NAME, size=10.5, bold=True, color="123552")
        ct_cell.fill = tot_fill
        ct_cell.border = hdr_border
        ct_cell.alignment = XlAlignment(horizontal="center", vertical="center")
        ct_cell.number_format = "0"

    c_trate = ws_sum.cell(row=tot_row_m, column=5, value=f"=IFERROR(C{tot_row_m}/D{tot_row_m}, 0)")
    c_trate.font = XlFont(name=FONT_NAME, size=10.5, bold=True, color="123552")
    c_trate.fill = tot_fill
    c_trate.border = hdr_border
    c_trate.alignment = XlAlignment(horizontal="center", vertical="center")
    c_trate.number_format = "0.0%"

    # Defect Type 分布統計表
    dt_start_hdr = tot_row_m + 2
    ws_sum.cell(row=dt_start_hdr, column=1, value="🏷️ 各缺陷類型 (Defect Type) 數量分布").font = XlFont(
        name=FONT_NAME, size=11.5, bold=True, color="123552"
    )
    dt_tbl_hdr = dt_start_hdr + 1
    ws_sum.row_dimensions[dt_tbl_hdr].height = 24
    for c_i, h_dt in enumerate(["Defect Type", "案件數", "佔比"], 1):
        hc_d = ws_sum.cell(row=dt_tbl_hdr, column=c_i, value=h_dt)
        hc_d.font = hdr_font
        hc_d.fill = hdr_fill
        hc_d.border = hdr_border
        hc_d.alignment = XlAlignment(horizontal="center", vertical="center")

    dtype_list_for_sum = distinct_dtypes if distinct_dtypes else ["待分類"]
    for d_off, dt_nm in enumerate(dtype_list_for_sum):
        rr_d = dt_tbl_hdr + 1 + d_off
        ws_sum.row_dimensions[rr_d].height = 21
        rf_d = zebra_fill if (d_off % 2 == 1) else white_fill

        cd1 = ws_sum.cell(row=rr_d, column=1, value=dt_nm)
        cd1.font = XlFont(name=FONT_NAME, size=10, bold=True, color="212529")
        cd1.fill = rf_d
        cd1.border = cell_border
        cd1.alignment = XlAlignment(horizontal="left", vertical="center")

        f_dt_cnt = f"=COUNTIF({sheet1_ref}!$O${DATA_START_ROW}:$O${mod_end_r}, A{rr_d})" if has_real_rows else 0
        cd2 = ws_sum.cell(row=rr_d, column=2, value=f_dt_cnt)
        cd2.font = XlFont(name=FONT_NAME, size=10, color="212529")
        cd2.fill = rf_d
        cd2.border = cell_border
        cd2.alignment = XlAlignment(horizontal="center", vertical="center")
        cd2.number_format = "0"

        cd3 = ws_sum.cell(row=rr_d, column=3, value=f"=IFERROR(B{rr_d}/$D${tot_row_m}, 0)")
        cd3.font = XlFont(name=FONT_NAME, size=10, color="495057")
        cd3.fill = rf_d
        cd3.border = cell_border
        cd3.alignment = XlAlignment(horizontal="center", vertical="center")
        cd3.number_format = "0.0%"

    # 內嵌各模組 Defect Case 狀態堆疊長條圖 (Open vs Close)
    chart_mod = XlBarChart()
    chart_mod.type = "col"
    chart_mod.grouping = "stacked"
    chart_mod.overlap = 100
    chart_mod.title = "各製程模組 Defect Case 狀態分布"
    chart_mod.y_axis.title = "案件數"
    chart_mod.x_axis.title = "Module"
    chart_mod.width = 16.5
    chart_mod.height = 10.5

    data_ref = XlReference(ws_sum, min_col=2, min_row=4, max_col=3, max_row=tot_row_m - 1)
    cats_ref = XlReference(ws_sum, min_col=1, min_row=5, max_row=tot_row_m - 1)
    chart_mod.add_data(data_ref, titles_from_data=True)
    chart_mod.set_categories(cats_ref)
    series_hex = ["DC3545", "6C757D"]
    for s_i, hx in enumerate(series_hex):
        if s_i < len(chart_mod.series):
            chart_mod.series[s_i].graphicalProperties.solidFill = hx
    ws_sum.add_chart(chart_mod, "G3")

    for c_i, w_s in enumerate([18, 12, 12, 14, 14], 1):
        ws_sum.column_dimensions[xl_get_col_letter(c_i)].width = w_s

    out_xl = BytesIO()
    wb.save(out_xl)
    xl_bytes = out_xl.getvalue()
    st.session_state["_cc_total_defect_xlsx_cache"] = {"sig": sig, "bytes": xl_bytes}
    return xl_bytes

MAJOR_FOUR_MODS_META = [
    ("LI", "黃光"),
    ("ET", "蝕刻"),
    ("TF", "薄膜"),
    ("PK", "封裝"),
]

MAJOR_CODE_TO_ZH = {code: zh for code, zh in MAJOR_FOUR_MODS_META}

FIXED_INTEGRATION_OWNER = "漢鼎"

FIXED_MAJOR_MOD_OWNER_MAP = {
    "LI": "育德",
    "ET": "祐名",
    "TF": "博任",
    "PK": "沛伶",
}

def get_fixed_major_mod_owner_label(major_code):
    """回傳四大模組固定負責人顯示標籤：黃光 [育德]、蝕刻 [祐名]、薄膜 [博任]、封裝 [沛伶]"""
    mc = str(major_code or "LI").strip().upper()
    zh = MAJOR_CODE_TO_ZH.get(mc, "黃光")
    own = FIXED_MAJOR_MOD_OWNER_MAP.get(mc, "育德")
    return f"{zh} [{own}]"

def _fmt_mmdd_from_any(raw_val):
    dt = _ppt_parse_dt(raw_val)
    if dt is not None:
        return f"{dt.month:02d}/{dt.day:02d}"
    d_f, _ = parse_filed_date_ampm(raw_val)
    if d_f is not None:
        return f"{d_f.month:02d}/{d_f.day:02d}"
    return ""

def _fmt_mmdd_time_or_ampm(raw_val, fallback_filed=""):
    dt = _ppt_parse_dt(raw_val)
    if dt is not None:
        if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
            return f"{dt.month:02d}/{dt.day:02d}"
        return f"{dt.month:02d}/{dt.day:02d} {dt.hour:02d}:{dt.minute:02d}"
    d_f, ap_f = parse_filed_date_ampm(fallback_filed or raw_val)
    if d_f is not None:
        return f"{d_f.month:02d}/{d_f.day:02d}" + (f" {ap_f}" if ap_f in ("AM", "PM") else "")
    return "—"

def _wafer_lot_sort_tuple(wid_s):
    s = str(wid_s or "").strip()
    m_lot = re.search(r"lot\s*(\d+)", s, flags=re.IGNORECASE)
    lot_n = int(m_lot.group(1)) if m_lot else 999999
    tail = s.split("-", 1)[1] if "-" in s else s
    m_seq = re.match(r"(\d+)", tail)
    seq_n = int(m_seq.group(1)) if m_seq else 999999
    return (lot_n, seq_n, s.upper())

def _add_niar_template_header(slide, main_title, subtitle_runs, gold_rgb=(196, 154, 55), navy_rgb=(21, 58, 85)):
    """繪製與『製程整合進度總覽』及『工程履歷』範本一致之頂部深藍標題、右上 NIAR 標誌、金色分隔線與副標題列"""
    tb_t = slide.shapes.add_textbox(Inches(0.48), Inches(0.34), Inches(9.75), Inches(0.58))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_right = tf_t.margin_top = tf_t.margin_bottom = 0
    p_t = tf_t.paragraphs[0]
    r_t = p_t.add_run()
    r_t.text = main_title
    _ppt_set_run_font(r_t, font_size=25, bold=True, color=navy_rgb)

    try:
        logo_bytes = base64.b64decode(TSRI_LOGO_B64)
        slide.shapes.add_picture(BytesIO(logo_bytes), Inches(10.50), Inches(0.32), width=Inches(2.35))
    except Exception:
        pass

    g_line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(0.48), Inches(1.00), Inches(12.85), Inches(1.00)
    )
    g_line.line.color.rgb = RGBColor(*gold_rgb)
    g_line.line.width = Pt(2.2)

    tb_sub = slide.shapes.add_textbox(Inches(0.48), Inches(1.08), Inches(12.37), Inches(0.34))
    tf_sub = tb_sub.text_frame
    tf_sub.word_wrap = True
    tf_sub.margin_left = tf_sub.margin_right = tf_sub.margin_top = tf_sub.margin_bottom = 0
    p_sub = tf_sub.paragraphs[0]
    for txt_seg, is_b, col_rgb in subtitle_runs:
        rs = p_sub.add_run()
        rs.text = str(txt_seg)
        _ppt_set_run_font(rs, font_size=13.0, bold=is_b, color=col_rgb)

DEFAULT_TOOL_MOD_OWNER_MAP = {
    "SE-009-01": "博任/冠臻",
    "SE-009-02": "博任/冠臻",
    "SE-014": "博任/冠臻",
    "SE-035": "博任/冠臻",
    "SE-036": "祐名",
    "SE-037": "東璟",
    "SE-034": "育德",
    "SE-040": "育德",
    "SE-001": "彥希/盛元",
    "SE-042": "彥希/盛元",
    "SE-003": "淵富",
    "SE-003-CU": "淵富",
    "SE-047": "淵富",
    "SE-048": "淵富",
    "SE-039": "育德",
    "SE-025": "淵富",
    "SE-026-01": "來福",
    "SE-026-02": "來福",
    "SE-038": "來福",
    "SE-041": "育德",
    "FILM LAMINATOR": "來福",
    "SE-005": "育德",
    "SE-023": "博任/冠臻",
    "OM": "東璟",
    "TSV OM": "東璟",
    "FSM": "東璟",
    "MULTI-METER": "育德",
}

def _fmt_full_date_time_or_ampm(raw_val, fallback_filed=""):
    """優先格式化立案時間 (YYYY/MM/DD AM/PM)，其次格式化完整日期時間 (YYYY/MM/DD HH:MM)"""
    ft_norm = format_filed_date_ampm_str(fallback_filed)
    if ft_norm:
        return ft_norm
    dt = _ppt_parse_dt(raw_val)
    if dt is not None:
        if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
            return dt.strftime("%Y/%m/%d")
        return dt.strftime("%Y/%m/%d\n%H:%M")
    ft_raw = format_filed_date_ampm_str(raw_val)
    if ft_raw:
        return ft_raw
    return "—"

def _scan_route_and_case_db_for_ppt(df_route, df_case_db=None):
    """
    獨立從母表 (route_template) 與雲端異常資料庫 (case_center) 即時掃描組裝：
    (ooc_cases_list, defect_cases_list, case_tool_db_map)
    讓使用者在 Wafer Overview 等任意頁面點擊按鈕時，無須先進入 Case Center 也能取得完整 Issue ID / EVD ID！
    """
    tool_db_map = {}
    abn_db_map = {}

    if df_case_db is not None and not df_case_db.empty:
        tid_c = next((c for c in df_case_db.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        tname_c = next((c for c in df_case_db.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")
        down_c = next((c for c in df_case_db.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        hrs_c = next((c for c in df_case_db.columns if "hours" in str(c).lower() or "時數" in str(c)), "Downtime Hours")
        rec_c = next((c for c in df_case_db.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        upd_c = next((c for c in df_case_db.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")
        st_c = next((c for c in df_case_db.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        oth_c = next((c for c in df_case_db.columns if "other" in str(c).lower() or "其他" in str(c)), "")

        for _, crow in df_case_db.iterrows():
            raw_tid = str(crow.get(tid_c, "")).strip()
            if not raw_tid or is_closure_report_chunk_db_key(raw_tid) or is_tool_history_db_key(raw_tid):
                continue
            raw_rec = crow.get(rec_c, "")
            upd_v = str(crow.get(upd_c, "")).strip()
            exp_st = str(crow.get(st_c, "")).strip() if st_c else ""
            exp_oth = str(crow.get(oth_c, "")).strip() if oth_c else ""

            if is_abnormal_case_db_key(raw_tid):
                c_st_p, d_type_p, fb_p, cr_meta_p, f_time_p = unpack_abnormal_case_record_full(
                    raw_rec, explicit_status=exp_st, explicit_others=exp_oth
                )
                abn_db_map[raw_tid.upper()] = {
                    "status": c_st_p,
                    "defect_type": d_type_p,
                    "filed_time": f_time_p,
                    "feedback": fb_p,
                    "closure_meta": cr_meta_p,
                    "updated_at": upd_v,
                }
            else:
                db_k = get_case_tool_db_key(raw_tid, str(crow.get(tname_c, "")).strip()).upper()
                had_d = str(crow.get(down_c, "")).strip().upper() in ["TRUE", "1", "YES", "Y", "DOWN"]
                hrs_s = _format_hours_str(crow.get(hrs_c, "0"))
                dts_s = extract_downtime_ts_tag(raw_rec)
                t_st_p, clean_rec_p, clean_oth_p = extract_tool_state_record_and_others(
                    raw_rec, explicit_status=exp_st, explicit_others=exp_oth, had_downtime=had_d
                )
                tool_db_map[db_k] = {
                    "tool_state": t_st_p,
                    "had_downtime": had_d,
                    "downtime_hours": hrs_s,
                    "downtime_ts": dts_s,
                    "tool_record": clean_rec_p,
                    "others_record": clean_oth_p,
                    "updated_at": upd_v,
                }

    ooc_out = []
    def_out = []
    if df_route is None or df_route.empty:
        return ooc_out, def_out, tool_db_map

    w_col = next((c for c in df_route.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
    s_col = next((c for c in df_route.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
    m_col = next((c for c in df_route.columns if "module" in str(c).lower()), "Module")
    d_col = next((c for c in df_route.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
    t_col = next((c for c in df_route.columns if "tool" in str(c).lower()), "Process Tool")
    rec_col = next((c for c in df_route.columns if "recipe" in str(c).lower()), "Recipe")
    cp_col = next((c for c in df_route.columns if "check point" in str(c).lower()), "Check point")
    own_col = next((c for c in df_route.columns if "owner" in str(c).lower()), "Stage Owner")
    fco_col = next((c for c in df_route.columns if "check out" in str(c).lower()), "Check out Time")
    spc_d_col = next((c for c in df_route.columns if str(c).strip().lower() == "spc data"), None)
    spc_g_col = next((c for c in df_route.columns if str(c).strip().lower() in ("spc group", "spc_group")), None)
    tgt_col = next((c for c in df_route.columns if str(c).strip().lower() == "target"), None)
    ucl_col = next((c for c in df_route.columns if str(c).strip().lower() == "ucl"), None)
    lcl_col = next((c for c in df_route.columns if str(c).strip().lower() == "lcl"), None)
    spc_r_col = next((c for c in df_route.columns if str(c).strip().lower() in ("spc result", "spc_result")), None)
    res_col = next((c for c in df_route.columns if str(c).strip().lower() == "result"), None)
    dd_col = find_defect_desc_col(df_route.columns)
    tech_col = find_tech_col(df_route.columns)

    if w_col not in df_route.columns:
        return ooc_out, def_out, tool_db_map

    mod_norm_lookup = {m.upper(): m for m in CASE_CENTER_MODULES}
    mod_norm_lookup["PKG"] = "Package"
    mod_norm_lookup["LITHO"] = "LIT"
    mod_norm_lookup["ETCH"] = "ETC"

    for wid_raw, w_grp in df_route.groupby(w_col, sort=False):
        wid_s = str(wid_raw).strip()
        if not wid_s:
            continue
        rows_w = w_grp.reset_index(drop=True).to_dict("records")
        tech_s = extract_wafer_tech(w_grp, tech_col)
        is_15 = is_tsv15_wafer(tech_s, w_grp, s_col)
        has_dot_sub = any("." in clean_step(r.get(s_col, "")) for r in rows_w)
        is_15_eff = is_15 and (not has_dot_sub)

        wafer_issue_seq = 0
        for pos_i, r_obj in enumerate(rows_w):
            fco_raw = str(r_obj.get(fco_col, "")).strip()
            if fco_raw.upper() == "SKIP":
                continue
            spc_d_v = r_obj.get(spc_d_col, "") if spc_d_col else ""
            spc_g_v = r_obj.get(spc_g_col, "") if spc_g_col else ""
            tgt_v = r_obj.get(tgt_col, "") if tgt_col else ""
            ucl_v = r_obj.get(ucl_col, "") if ucl_col else ""
            lcl_v = r_obj.get(lcl_col, "") if lcl_col else ""
            auto_ev = evaluate_spc_result_value(spc_d_v, spc_g_v, tgt_v, ucl_v, lcl_v)
            saved_res_u = str(r_obj.get(spc_r_col, "") if spc_r_col else "").strip().upper()
            eff_res_u = auto_ev.upper() if auto_ev else saved_res_u
            if eff_res_u not in ("OOC", "DEFECT"):
                continue

            # 回溯歸屬之非 ME 製程站點 (與 Case Center 100% 對齊，確保 Issue ID / EVD ID 完全相同)
            c_mod = mod_norm_lookup.get(str(r_obj.get(m_col, "")).strip().upper(), "")
            c_tool = _match_route_tool_to_canonical(str(r_obj.get(t_col, "")).strip())
            tgt_r = None
            if c_mod and c_mod != "ME":
                tgt_r = r_obj
            elif not c_mod and c_tool:
                for cm_cand, ctid_cand, _ in CASE_CENTER_TOOLS:
                    if ctid_cand.upper() == c_tool.upper() and cm_cand != "ME":
                        tgt_r = r_obj
                        break
            if tgt_r is None:
                for back_p in range(pos_i - 1, -1, -1):
                    br = rows_w[back_p]
                    if str(br.get(fco_col, "")).strip().upper() == "SKIP":
                        continue
                    bm_raw = str(br.get(m_col, "")).strip()
                    bt_canon = _match_route_tool_to_canonical(str(br.get(t_col, "")).strip())
                    if is_me_measurement_step(bm_raw, bt_canon):
                        continue
                    tgt_r = br
                    break
            if tgt_r is None:
                tgt_r = r_obj

            t_mod_raw = str(tgt_r.get(m_col, "")).strip()
            t_tool_raw = str(tgt_r.get(t_col, "")).strip()
            t_desc_raw = str(tgt_r.get(d_col, "")).strip()
            canon_tid = _match_route_tool_to_canonical(t_tool_raw)
            canon_mod = mod_norm_lookup.get(t_mod_raw.upper(), "")
            if not canon_mod:
                for cm_cand, ctid_cand, _ in CASE_CENTER_TOOLS:
                    if ctid_cand.upper() == canon_tid.upper():
                        canon_mod = cm_cand
                        break
            attr_mod = canon_mod or "ME"
            mod_abbr = map_module_to_issue_code(attr_mod)
            p_step_s = clean_step(tgt_r.get(s_col, "")) or str(pos_i + 1)
            p_sec_s = _ppt_get_section_name(p_step_s, is_15_eff)
            st_lbl = clean_step(r_obj.get(s_col, "")) or str(pos_i + 1)
            desc_lbl = str(r_obj.get(d_col, "")).strip()
            det_owner_s = str(r_obj.get(own_col, "")).strip()
            def_desc_val = str(r_obj.get(dd_col, "") if dd_col else "").strip()

            if eff_res_u == "OOC":
                wafer_issue_seq += 1
                seq_tag = f"{wafer_issue_seq:02d}"
                issue_id_s = f"ISS-{mod_abbr}-{seq_tag}"
                act_id_s = f"ACT-{mod_abbr}-{seq_tag}"
                evd_id_s = f"EVD-{mod_abbr}-{seq_tag}"
                c_db_key = make_abnormal_case_db_key("OOC", wid_s, st_lbl)
                saved_abn = abn_db_map.get(c_db_key, {})
                c_status = normalize_case_track_status(saved_abn.get("status", "Open"))
                c_cr_meta = dict(saved_abn.get("closure_meta") or {})
                ooc_out.append({
                    "case_kind": "OOC",
                    "db_key": c_db_key,
                    "issue_id": issue_id_s,
                    "act_id": act_id_s,
                    "evd_id": (evd_id_s if has_valid_closure_report(c_cr_meta) else ""),
                    "Module": attr_mod,
                    "proc_section": p_sec_s,
                    "proc_step": p_step_s,
                    "proc_step_desc": t_desc_raw,
                    "Tool ID": canon_tid or "—",
                    "Status": c_status,
                    "spc_group": str(spc_g_v or "").strip(),
                    "spc_val": str(spc_d_v or "").strip(),
                    "target_str": str(tgt_v or "").strip(),
                    "ucl_str": str(ucl_v or "").strip(),
                    "lcl_str": str(lcl_v or "").strip(),
                    "wafer_id": wid_s,
                    "filed_time": str(saved_abn.get("filed_time", "")).strip(),
                    "step": st_lbl,
                    "step_desc": desc_lbl,
                    "detect_owner": det_owner_s,
                    "detect_time_raw": fco_raw,
                    "defect_desc": def_desc_val,
                    "closure_meta": c_cr_meta,
                    "updated_at": str(saved_abn.get("updated_at", "")).strip(),
                    "_raw_feedback": str(saved_abn.get("feedback", "")).strip(),
                })
            else:
                cp_raw_s = re.sub(r"\s+", " ", str(r_obj.get(cp_col, "")).strip())
                img_raw_s = str(r_obj.get(res_col, "") if res_col else "").strip()
                station_def_entries = parse_station_defect_entries(def_desc_val, img_raw_s)
                for sub_pos, d_entry in enumerate(station_def_entries, 1):
                    wafer_issue_seq += 1
                    seq_tag = f"{wafer_issue_seq:02d}"
                    issue_id_s = f"ISS-{mod_abbr}-{seq_tag}"
                    act_id_s = f"ACT-{mod_abbr}-{seq_tag}"
                    evd_id_s = f"EVD-{mod_abbr}-{seq_tag}"
                    sub_slot_idx = int(d_entry.get("idx", sub_pos) or sub_pos)
                    c_db_key = make_abnormal_case_db_key("DEF", wid_s, st_lbl, sub_idx=sub_slot_idx)
                    saved_abn = abn_db_map.get(c_db_key, {})
                    c_status = normalize_case_track_status(saved_abn.get("status", "Open"))
                    c_cr_meta = dict(saved_abn.get("closure_meta") or {})
                    entry_dt_s = str(d_entry.get("defect_type", "")).strip()
                    c_dtype = str(saved_abn.get("defect_type", "")).strip() or entry_dt_s or cp_raw_s or "待分類"
                    def_out.append({
                        "case_kind": "DEF",
                        "db_key": c_db_key,
                        "issue_id": issue_id_s,
                        "act_id": act_id_s,
                        "evd_id": (evd_id_s if has_valid_closure_report(c_cr_meta) else ""),
                        "Module": attr_mod,
                        "proc_section": p_sec_s,
                        "proc_step": p_step_s,
                        "proc_step_desc": t_desc_raw,
                        "Tool ID": canon_tid or "—",
                        "Status": c_status,
                        "Defect Type": c_dtype,
                        "wafer_id": wid_s,
                        "filed_time": str(saved_abn.get("filed_time", "")).strip(),
                        "step": st_lbl,
                        "step_desc": desc_lbl,
                        "check_point": cp_raw_s,
                        "detect_owner": det_owner_s,
                        "detect_time_raw": fco_raw,
                        "defect_desc": str(d_entry.get("defect_desc", "")).strip(),
                        "closure_meta": c_cr_meta,
                        "updated_at": str(saved_abn.get("updated_at", "")).strip(),
                        "_raw_feedback": str(saved_abn.get("feedback", "")).strip(),
                    })

    return ooc_out, def_out, tool_db_map

def _build_weekly_downtime_ppt_rows(case_db_map, tool_owner_hint_map=None):
    """
    從 Case Center (case_db_map) 彙整『本週曾停機』清單 (had_downtime == True 或 tool_state == 'DACT' 或 downtime_hours > 0)，
    供新版『工程履歷』下方 7 欄『本週曾停機』表格使用。
    """
    db_m = case_db_map or {}
    owner_hints = tool_owner_hint_map or {}
    rows_out = []

    for mod_k, tid, tname in CASE_CENTER_TOOLS:
        db_key_cur = get_case_tool_db_key(tid, tname)
        rec = db_m.get(db_key_cur.upper(), {})
        if not rec:
            continue
        had_d = bool(rec.get("had_downtime", False))
        t_state = str(rec.get("tool_state", "DACT" if had_d else "UP")).strip().upper()
        hrs_s = _format_hours_str(rec.get("downtime_hours", "0"))
        try:
            hrs_f = float(hrs_s or 0.0)
        except Exception:
            hrs_f = 0.0

        if not (had_d or t_state == "DACT" or hrs_f > 0):
            continue

        badge_tid = get_case_tool_badge_label(tid, tname)
        raw_ts = str(rec.get("downtime_ts", "")).strip() or str(rec.get("updated_at", "")).strip()
        dt_obj = _ppt_parse_dt(raw_ts)
        if dt_obj is not None:
            dt_disp = dt_obj.strftime("%Y/%m/%d\n%H:%M")
            sort_ts = dt_obj.timestamp()
        else:
            dt_disp = raw_ts or "—"
            sort_ts = 0.0

        last_line_rec = extract_case_last_line(rec.get("tool_record", ""))
        mc_code = map_module_to_issue_code(mod_k)
        m_zh = MAJOR_CODE_TO_ZH.get(mc_code, mod_k)
        t_owner = (
            owner_hints.get(db_key_cur.upper())
            or owner_hints.get(tid.upper())
            or DEFAULT_TOOL_MOD_OWNER_MAP.get(db_key_cur.upper())
            or DEFAULT_TOOL_MOD_OWNER_MAP.get(tid.upper())
            or ""
        )
        owner_line = f"{m_zh} Owner: {t_owner}" if t_owner else f"{m_zh} Owner"
        if t_state == "DACT":
            appr_line = "[停機處理中]"
        elif t_state == "PM":
            appr_line = "[PM 保養中]"
        else:
            appr_line = "[已結案核准]"

        rows_out.append({
            "sort_ts": sort_ts,
            "col_time": dt_disp,
            "col_tid": badge_tid,
            "col_hrs": hrs_s,
            "col_reason": "自行填寫",
            "col_impact": "自行填寫",
            "col_evidence": last_line_rec if last_line_rec else "—",
            "owner_line": owner_line,
            "appr_line": appr_line,
        })

    rows_out.sort(key=lambda r: (0 if r["sort_ts"] > 0 else 1, r["sort_ts"], r["col_tid"]))
    return rows_out

def _build_wafer_process_units_overview_entry(wid_s, w_grp, wafer_cases):
    """
    針對單片晶圓（包含已出貨 / 在製中 / 尚未 Kick-off / 已報廢），建立『製程整合進度總覽 | 四大模組』之獨立 Wafer 表格資料：
    - 四大模組負責人固定：黃光 [育德]、蝕刻 [祐名]、薄膜 [博任]、封裝 [沛伶]
    - 將非 SKIP 站點組裝為『製程單元 (Process Unit)』：每個非 ME 製程站點 + 緊接其後的所有 ME 量測站點項目
    - 若目前站點為『製程站點』：列出【前一站製程站點】、【目前製程站點】、【後一站製程站點】（各附帶其後量測項目）
    - 若目前站點為『量測站點』：列出【剛經過的製程站點（含目前量測項目）】以及【準備進入之下一個製程站點（含其後量測項目）】
    - 已出貨：列出完工前最後經過的前一站製程站點與最終完成製程站點
    - 尚未 Kick-off (首站 BANK)：列出準備進入的首個製程站點（及下一製程站點）；中途 BANK 則列出前/當/後製程站點
    - 已報廢 (SCRP)：依報廢當站為製程站或量測站，列出對應前後製程站點
    - 逐列判斷該片晶圓於該製程單元（製程站點及其後量測站點）是否曾有過 Issue (Defect / OOC)：
      有則列出 `Issue ID & EVD ID`（如 `ISS-LI-01 & EVD-LI-01`），沒有則顯示 `NA`。
    """
    step_col = next((c for c in w_grp.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
    mod_col = next((c for c in w_grp.columns if "module" in str(c).lower()), "Module")
    desc_col = next((c for c in w_grp.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
    tool_col = next((c for c in w_grp.columns if "tool" in str(c).lower()), "Process Tool")
    cp_col = next((c for c in w_grp.columns if "check point" in str(c).lower()), "Check point")
    fco_col = next((c for c in w_grp.columns if "check out" in str(c).lower()), "Check out Time")
    sh_col = next((c for c in w_grp.columns if "shuttle" in str(c).lower()), "Shuttle Name")
    team_col = next((c for c in w_grp.columns if "customer" in str(c).lower() or "團隊" in str(c)), "Customer")
    prod_col = next((c for c in w_grp.columns if "product type" in str(c).lower()), "Product Type")

    w_grp = w_grp.reset_index(drop=True)
    total_rows = len(w_grp)
    shuttle_s = extract_first_non_empty(w_grp, sh_col) or extract_lot_id_tag(wid_s) or "—"
    team_s = extract_first_non_empty(w_grp, team_col) or "—"
    lot_tag_s = extract_lot_id_tag(wid_s) or extract_first_non_empty(w_grp, prod_col) or "—"

    # 判定晶圓整體狀態 (已出貨 / 在製中 / 尚未Kick-off / 已報廢) 與當前停留列 wip_idx
    has_scrap = False
    is_banked = False
    wip_idx = total_rows
    for idx_r, r in w_grp.iterrows():
        fv_u = str(r.get(fco_col, "")).strip().upper()
        if fv_u == "SCRP":
            has_scrap = True
            wip_idx = idx_r
            break
    if not has_scrap:
        for idx_r, r in w_grp.iterrows():
            fv_u = str(r.get(fco_col, "")).strip().upper()
            if fv_u in ("", "NAN", "INPR", "HOLD", "BANK"):
                wip_idx = idx_r
                if fv_u == "BANK":
                    is_banked = True
                break

    is_shipped = (wip_idx == total_rows and not has_scrap and total_rows > 0)
    wip_fco_u = str(w_grp.iloc[wip_idx].get(fco_col, "")).strip().upper() if wip_idx < total_rows else "DONE"

    non_skip_steps = []
    last_major_code = "LI"
    for idx_r, r in w_grp.iterrows():
        st_s = clean_step(r.get(step_col, "")) or str(idx_r + 1)
        fco_raw = str(r.get(fco_col, "")).strip()
        fco_u = fco_raw.upper()
        if fco_u == "SKIP" and idx_r != wip_idx:
            continue
        raw_m = str(r.get(mod_col, "")).strip()
        raw_t = str(r.get(tool_col, "")).strip()
        canon_t = _match_route_tool_to_canonical(raw_t)
        is_me_flag = is_me_measurement_step(raw_m, canon_t)
        if not is_me_flag:
            mc = map_module_to_issue_code(raw_m)
            if mc in MAJOR_CODE_TO_ZH:
                last_major_code = mc
            eff_major = last_major_code
        else:
            eff_major = last_major_code

        non_skip_steps.append({
            "idx": idx_r,
            "step": st_s,
            "major_code": eff_major,
            "raw_mod": raw_m,
            "is_me": is_me_flag,
            "desc": re.sub(r"\s+", " ", str(r.get(desc_col, "")).strip()),
            "tool": canon_t or re.sub(r"\s+", " ", raw_t),
            "cp": re.sub(r"\s+", " ", str(r.get(cp_col, "")).strip()),
            "fco_raw": fco_raw,
            "fco_u": fco_u,
            "fco_dt": _ppt_parse_dt(fco_raw),
        })

    # 組裝製程單元 (Process Units)：每個非 ME 製程站點 + 緊接其後的所有 ME 量測站點
    # 若晶圓最前段為進貨檢驗 ME 站點 (如 Step 1 Wafer Check)，且當站剛好停在該前置 ME 站，亦保留為前置單元以便顯示
    leading_me_steps = []
    process_units = []
    for sr in non_skip_steps:
        if not sr["is_me"]:
            process_units.append({
                "u_idx": len(process_units),
                "proc_sr": sr,
                "me_srs": [],
                "is_leading_me_only": False,
            })
        else:
            if process_units:
                process_units[-1]["me_srs"].append(sr)
            else:
                leading_me_steps.append(sr)

    # 建立該片晶圓各站點與異常案件之對應表 (同時涵蓋檢出站 step 與歸屬製程站 proc_step)
    cases_by_step = {}
    for c_it in (wafer_cases or []):
        det_st = clean_step(c_it.get("step", ""))
        prc_st = clean_step(c_it.get("proc_step", ""))
        if det_st:
            cases_by_step.setdefault(det_st, []).append(c_it)
        if prc_st and prc_st != det_st:
            cases_by_step.setdefault(prc_st, []).append(c_it)

    curr_sr = next((sr for sr in non_skip_steps if sr["idx"] == wip_idx), None)
    has_any_checked_out_before = any(
        sr["idx"] < wip_idx and sr["fco_dt"] is not None for sr in non_skip_steps
    )

    if is_shipped:
        ship_dts = [sr["fco_dt"] for sr in non_skip_steps if sr["fco_dt"] is not None]
        ship_tag = f" {ship_dts[-1].month:02d}/{ship_dts[-1].day:02d}" if ship_dts else ""
        wafer_state_tag = f"已出貨{ship_tag}"
        wafer_state_cat = "SHIPPED"
    elif has_scrap:
        st_sc = curr_sr["step"] if curr_sr else ""
        wafer_state_tag = f"已報廢 (Step {st_sc})" if st_sc else "已報廢"
        wafer_state_cat = "SCRAPPED"
    elif is_banked:
        st_bk = curr_sr["step"] if curr_sr else "1"
        if not has_any_checked_out_before:
            wafer_state_tag = f"尚未 Kick-off (Bank @ Step {st_bk})"
            wafer_state_cat = "WAIT_KICKOFF"
        else:
            wafer_state_tag = f"Bank 暫存 (Step {st_bk})"
            wafer_state_cat = "BANK"
    else:
        st_wp = curr_sr["step"] if curr_sr else ""
        if wip_fco_u == "HOLD":
            wafer_state_tag = f"在製中 — HOLD (Step {st_wp})"
        else:
            kind_lbl = "量測站" if (curr_sr and curr_sr["is_me"]) else "製程站"
            wafer_state_tag = f"在製中 — Step {st_wp} ({kind_lbl})"
        wafer_state_cat = "WIP"

    # 根據使用者規範挑選要列出的製程單元 (selected_units_with_role)
    selected_units = []
    if not process_units and leading_me_steps:
        selected_units.append({
            "proc_sr": leading_me_steps[0],
            "me_srs": leading_me_steps[1:],
            "is_leading_me_only": True,
        })
    elif is_shipped:
        # 已出貨：列出最後前一站製程與最終製程站點
        selected_units = process_units[-2:] if len(process_units) >= 2 else list(process_units)
    elif is_banked and not has_any_checked_out_before:
        # 尚未 Kick-off (首站待下線)：列出準備進入的首個製程站點與下一製程站點
        selected_units = process_units[:2]
    else:
        # 在製中 / 中途 Bank / 已報廢：判斷當站屬於哪一個製程單元，以及當站是『製程站點』或『量測站點』
        curr_u_idx = None
        for pu in process_units:
            u_step_idxs = [pu["proc_sr"]["idx"]] + [m["idx"] for m in pu["me_srs"]]
            if wip_idx in u_step_idxs:
                curr_u_idx = pu["u_idx"]
                break

        if curr_u_idx is None:
            # 停在最前段進貨檢驗 ME 站 (Step 1 Wafer Check，尚未進入第一個非 ME 製程站)
            if leading_me_steps:
                lead_unit = {
                    "u_idx": -1,
                    "proc_sr": leading_me_steps[0],
                    "me_srs": [m for m in leading_me_steps[1:]],
                    "is_leading_me_only": True,
                }
                selected_units.append(lead_unit)
            if process_units:
                selected_units.append(process_units[0])
        else:
            if curr_sr and curr_sr["is_me"]:
                # 當站為『量測站點』：列出【剛經過的製程站點（含其後量測站）】以及【準備進入之下一個製程站點】
                selected_units.append(process_units[curr_u_idx])
                if curr_u_idx + 1 < len(process_units):
                    selected_units.append(process_units[curr_u_idx + 1])
                elif curr_u_idx - 1 >= 0:
                    selected_units.insert(0, process_units[curr_u_idx - 1])
            else:
                # 當站為『製程站點』：列出【前一站製程站點】、【目前製程站點】、【後一站製程站點】
                if curr_u_idx - 1 >= 0:
                    selected_units.append(process_units[curr_u_idx - 1])
                selected_units.append(process_units[curr_u_idx])
                if curr_u_idx + 1 < len(process_units):
                    selected_units.append(process_units[curr_u_idx + 1])

    table_rows = []
    for pu in selected_units:
        p_sr = pu["proc_sr"]
        me_list = pu["me_srs"]
        all_u_srs = [p_sr] + list(me_list)
        max_u_idx = max(s["idx"] for s in all_u_srs)
        min_u_idx = min(s["idx"] for s in all_u_srs)

        mod_owner_col = get_fixed_major_mod_owner_label(p_sr["major_code"])

        # 第 2 欄：第 1 行『製程站點』；第 2 行『製程後面的量測站點項目』
        cur_mark_p = " ★當站" if (not is_shipped and p_sr["idx"] == wip_idx) else ""
        line1_proc = f"S{p_sr['step']} {p_sr['desc']}{cur_mark_p}"
        if pu.get("is_leading_me_only"):
            cp_l0 = p_sr["cp"].splitlines()[0].strip() if p_sr["cp"] else ""
            extra_me_parts = []
            for ms in me_list:
                mk = "★" if (not is_shipped and ms["idx"] == wip_idx) else ""
                mc_s = ms["cp"].splitlines()[0].strip() if ms["cp"] else ""
                extra_me_parts.append(f"{mk}S{ms['step']} {mc_s or ms['desc']}")
            if extra_me_parts:
                line2_me = "量測: " + " / ".join(extra_me_parts)
            elif cp_l0:
                line2_me = f"檢驗項目: {cp_l0}"
            else:
                line2_me = "進貨檢驗站點 (無前站製程)"
        else:
            if me_list:
                me_tokens = []
                for ms in me_list:
                    mk = "★" if (not is_shipped and ms["idx"] == wip_idx) else ""
                    cp_1 = ms["cp"].splitlines()[0].strip() if ms["cp"] else ""
                    if cp_1 and cp_1.lower() not in ms["desc"].lower():
                        me_tokens.append(f"{mk}S{ms['step']} {ms['desc']} ({cp_1})")
                    else:
                        me_tokens.append(f"{mk}S{ms['step']} {ms['desc']}")
                line2_me = "量測: " + "；".join(me_tokens)
            else:
                cp_p = p_sr["cp"].splitlines()[0].strip() if p_sr["cp"] else ""
                line2_me = f"檢驗項目: {cp_p}" if cp_p else "量測: 無後接量測站點"

        # 收集此製程單元 (製程站 + 後接量測站) 在該片晶圓上的所有歷史與現存 Issue
        unit_cases = []
        seen_iss_ids = set()
        for s_item in all_u_srs:
            for c_hit in cases_by_step.get(s_item["step"], []):
                iid = str(c_hit.get("issue_id", "")).strip()
                if iid and iid not in seen_iss_ids:
                    seen_iss_ids.add(iid)
                    unit_cases.append(c_hit)

        has_open_unit_case = any(
            normalize_case_track_status(c.get("Status", "Open")) == "Open" for c in unit_cases
        )

        # 第 3 欄：狀態 (嚴格對齊圖例 PASS / HOLD / WAIT)
        if is_shipped or max_u_idx < wip_idx:
            st_badge = "PASS"
        elif min_u_idx <= wip_idx <= max_u_idx:
            if is_banked and not has_any_checked_out_before:
                st_badge = "WAIT"
            elif wip_fco_u in ("HOLD", "SCRP", "BANK") or has_open_unit_case:
                st_badge = "HOLD"
            else:
                st_badge = "WAIT"
        else:
            st_badge = "WAIT"

        # 第 4 欄：基準 → 預估 (`12/07 → 自己填`)；第 5 欄：實際放行 (`自己填` 或實際放行日)
        u_dts = [s["fco_dt"] for s in all_u_srs if s["fco_dt"] is not None]
        prev_dts = [s["fco_dt"] for s in non_skip_steps if s["idx"] < min_u_idx and s["fco_dt"] is not None]
        if u_dts:
            base_mmdd = f"{u_dts[0].month:02d}/{u_dts[0].day:02d}"
        elif min_u_idx <= wip_idx and prev_dts:
            base_mmdd = f"{prev_dts[-1].month:02d}/{prev_dts[-1].day:02d}"
        else:
            base_mmdd = ""

        # 第 6 欄：下一步 / 關聯 ID
        # - 若有過 Issue 列出 Issue ID & EVD ID
        # - 若該 Wafer 目前停留在『量測站』，準備進入之下一個製程站點填入「待前站量測」
        is_wafer_at_me = (wafer_state_cat == "WIP") and (curr_sr is not None) and bool(curr_sr.get("is_me"))
        is_waiting_prev_me_row = is_wafer_at_me and (min_u_idx > wip_idx)

        if unit_cases:
            id_pairs = []
            for uc in unit_cases:
                iss_code = str(uc.get("issue_id", "")).strip()
                evd_code = derive_evd_id_from_issue_id(iss_code, uc.get("Module", ""))
                id_pairs.append(f"{iss_code} & {evd_code}")
            joined_ids = " / ".join(id_pairs)
            next_id_disp = f"{joined_ids} ｜ 待前站量測" if is_waiting_prev_me_row else joined_ids
            has_issue_flag = True
        elif is_waiting_prev_me_row:
            next_id_disp = "待前站量測"
            has_issue_flag = False
        else:
            next_id_disp = "NA"
            has_issue_flag = False

        table_rows.append({
            "col_mod_owner": mod_owner_col,
            "gate_line1": line1_proc,
            "gate_line2": line2_me,
            "status": st_badge,
            "base_mmdd": base_mmdd,
            "col_next_id": next_id_disp,
            "has_issue": has_issue_flag,
        })

    open_cases_w = [c for c in (wafer_cases or []) if normalize_case_track_status(c.get("Status", "Open")) == "Open"]

    return {
        "wid": wid_s,
        "shuttle": shuttle_s,
        "team": team_s,
        "lot_tag": lot_tag_s,
        "state_cat": wafer_state_cat,
        "state_tag": wafer_state_tag,
        "open_issue_cnt": len(open_cases_w),
        "open_action_cnt": len(open_cases_w),
        "rows": table_rows,
    }

def _extract_first_url_from_text(raw_text):
    """從文字（如機台紀錄或 Others）擷取第一個有效網址（自動略過 [img]...[/img] 貼圖連結）"""
    s = re.sub(r"\[img\].*?\[/img\]", " ", str(raw_text or ""), flags=re.DOTALL | re.IGNORECASE)
    m = re.search(r"https?://[^\s<>\"'\)\]]+", s)
    return m.group(0).strip() if m else ""

def _parse_tool_dact_windows_from_case_df(df_case_db, case_db_map=None):
    """
    從 case_center 分頁（包含 TOOL_HIST:: 歷史編輯快照與現有機台狀態）解析各機台的 DACT 停機區間清單：
    回傳 dict: { phys_tid_upper: [ { "start_dt": dt_or_None, "end_dt": dt_or_None, "is_open": bool,
                                      "mod_code": "LI"|"ET"|"TF"|"PK", "mod_zh": ..., "tool_id": ...,
                                      "owner": ..., "recovery_text": ..., "recovery_url": ... }, ... ] }
    """
    snaps_by_dbk = {}
    tool_mod_lookup = {}
    for mod_k, tid_k, tname_k in CASE_CENTER_TOOLS:
        dbk_u = get_case_tool_db_key(tid_k, tname_k).upper()
        tool_mod_lookup[dbk_u] = (mod_k, tid_k, tname_k)
        tool_mod_lookup[tid_k.upper()] = (mod_k, tid_k, tname_k)

    if df_case_db is not None and not df_case_db.empty:
        mod_c = next((c for c in df_case_db.columns if "module" in str(c).lower()), "Module")
        tid_c = next((c for c in df_case_db.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        tname_c = next((c for c in df_case_db.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")
        down_c = next((c for c in df_case_db.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        rec_c = next((c for c in df_case_db.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        upd_c = next((c for c in df_case_db.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")
        st_c = next((c for c in df_case_db.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        oth_c = next((c for c in df_case_db.columns if "other" in str(c).lower() or "其他" in str(c)), "")

        for row_ord, (_, crow) in enumerate(df_case_db.iterrows()):
            raw_tid = str(crow.get(tid_c, "")).strip()
            if not raw_tid or is_abnormal_case_db_key(raw_tid) or is_closure_report_chunk_db_key(raw_tid):
                continue
            if is_tool_history_db_key(raw_tid):
                parent_dbk = parse_tool_history_parent_key(raw_tid)
            else:
                parent_dbk = get_case_tool_db_key(raw_tid, str(crow.get(tname_c, "")).strip()).upper()
            if not parent_dbk:
                continue

            had_d = str(crow.get(down_c, "")).strip().upper() in ["TRUE", "1", "YES", "Y", "DOWN"]
            raw_rec = crow.get(rec_c, "")
            upd_s = str(crow.get(upd_c, "")).strip()
            dts_s = extract_downtime_ts_tag(raw_rec)
            exp_st = str(crow.get(st_c, "")).strip() if st_c else ""
            exp_oth = str(crow.get(oth_c, "")).strip() if oth_c else ""
            st_p, clean_rec_p, clean_oth_p = extract_tool_state_record_and_others(
                raw_rec, explicit_status=exp_st, explicit_others=exp_oth, had_downtime=had_d
            )
            dt_ev = _ppt_parse_dt(upd_s) or _ppt_parse_dt(dts_s)
            snaps_by_dbk.setdefault(parent_dbk, []).append({
                "dt": dt_ev,
                "sort_ts": dt_ev.timestamp() if dt_ev is not None else 0.0,
                "row_ord": row_ord,
                "state": st_p,
                "had_downtime": had_d,
                "module_raw": str(crow.get(mod_c, "")).strip(),
                "tool_record": clean_rec_p,
                "others_record": clean_oth_p,
                "dts_dt": _ppt_parse_dt(dts_s),
            })

    # 若 case_db_map 內有尚未在 df_case_db 出現的即時機台狀態，一併補入
    for dbk_u, inf in (case_db_map or {}).items():
        if is_abnormal_case_db_key(dbk_u) or is_tool_history_db_key(dbk_u):
            continue
        st_p = str(inf.get("tool_state", "UP")).strip().upper()
        upd_s = str(inf.get("updated_at", "")).strip()
        dts_s = str(inf.get("downtime_ts", "")).strip()
        dt_ev = _ppt_parse_dt(upd_s) or _ppt_parse_dt(dts_s)
        existing_snaps = snaps_by_dbk.get(dbk_u.upper(), [])
        if not any((s["state"] == st_p and s["dt"] == dt_ev) for s in existing_snaps):
            snaps_by_dbk.setdefault(dbk_u.upper(), []).append({
                "dt": dt_ev,
                "sort_ts": dt_ev.timestamp() if dt_ev is not None else 0.0,
                "row_ord": 999999,
                "state": st_p,
                "had_downtime": bool(inf.get("had_downtime", False)),
                "module_raw": "",
                "tool_record": str(inf.get("tool_record", "")).strip(),
                "others_record": str(inf.get("others_record", "")).strip(),
                "dts_dt": _ppt_parse_dt(dts_s),
            })

    windows_by_phys_tid = {}
    for dbk_u, s_list in snaps_by_dbk.items():
        s_list.sort(key=lambda x: (0 if x["sort_ts"] > 0 else 1, x["sort_ts"], x["row_ord"]))
        phys_tid = map_case_db_key_to_physical_tid(dbk_u).upper()
        if phys_tid in ME_TOOLS_UPPER_SET:
            continue
        mod_hint, canon_tid, _ = tool_mod_lookup.get(dbk_u, tool_mod_lookup.get(phys_tid, ("", phys_tid, "")))
        mc = map_module_to_issue_code(mod_hint or (s_list[-1]["module_raw"] if s_list else ""))
        m_zh = MAJOR_CODE_TO_ZH.get(mc, mod_hint or mc)
        t_owner = DEFAULT_TOOL_MOD_OWNER_MAP.get(dbk_u) or DEFAULT_TOOL_MOD_OWNER_MAP.get(phys_tid) or ""

        cur_win = None
        for sn in s_list:
            if sn["state"] == "DACT":
                cand_start = sn["dts_dt"] or sn["dt"]
                rec_u = _extract_first_url_from_text(sn["tool_record"]) or _extract_first_url_from_text(sn["others_record"])
                if cur_win is None:
                    cur_win = {
                        "start_dt": cand_start,
                        "end_dt": None,
                        "is_open": True,
                        "mod_code": mc,
                        "mod_zh": m_zh,
                        "tool_id": get_case_tool_badge_label(canon_tid, ""),
                        "db_key": dbk_u,
                        "owner": t_owner,
                        "recovery_url": rec_u,
                        "recovery_text": "",
                    }
                else:
                    if cur_win["start_dt"] is None and cand_start is not None:
                        cur_win["start_dt"] = cand_start
                    if rec_u:
                        cur_win["recovery_url"] = rec_u
            else:
                if cur_win is not None:
                    cur_win["end_dt"] = sn["dt"]
                    cur_win["is_open"] = False
                    rec_u = _extract_first_url_from_text(sn["tool_record"]) or _extract_first_url_from_text(sn["others_record"])
                    if rec_u:
                        cur_win["recovery_url"] = rec_u
                        cur_win["recovery_text"] = rec_u
                    windows_by_phys_tid.setdefault(phys_tid, []).append(cur_win)
                    cur_win = None

        if cur_win is not None:
            if cur_win["recovery_url"]:
                cur_win["recovery_text"] = cur_win["recovery_url"]
            windows_by_phys_tid.setdefault(phys_tid, []).append(cur_win)

    return windows_by_phys_tid

def _fmt_hist_date_short(raw_val, fallback_filed=""):
    """格式化日期為 YYYY/MM/DD（供『發生日 --> 結案日』與時間欄使用）"""
    dt = _ppt_parse_dt(raw_val)
    if dt is not None:
        return dt.strftime("%Y/%m/%d")
    d_f, _ = parse_filed_date_ampm(fallback_filed or raw_val)
    if d_f is not None:
        return d_f.strftime("%Y/%m/%d")
    return ""

def _fmt_hist_datetime_col(dt_obj, raw_fallback="", filed_fallback=""):
    """格式化 History & Evidence 第一欄『日期 / 時間』"""
    if dt_obj is not None:
        if dt_obj.hour == 0 and dt_obj.minute == 0 and dt_obj.second == 0:
            return dt_obj.strftime("%Y/%m/%d")
        return dt_obj.strftime("%Y/%m/%d %H:%M")
    ft_s = format_filed_date_ampm_str(filed_fallback)
    if ft_s:
        return ft_s
    dt2 = _ppt_parse_dt(raw_fallback)
    if dt2 is not None:
        if dt2.hour == 0 and dt2.minute == 0 and dt2.second == 0:
            return dt2.strftime("%Y/%m/%d")
        return dt2.strftime("%Y/%m/%d %H:%M")
    ft_r = format_filed_date_ampm_str(raw_fallback)
    if ft_r:
        return ft_r
    return "—"

def _build_single_wafer_ppt_context(
    wid_s,
    w_grp,
    wafer_cases,
    case_db_map=None,
    df_logs=None,
    df_case_db=None,
    tool_dact_windows=None,
):
    """
    彙整單片 Wafer 之『工程履歷 | 證據、版本與結案追溯』上下文資料：
    1. History & Evidence 以上部分（標題、副標題、4 個流程方塊）維持原表示方式與抓資料邏輯不變。
    2. History & Evidence 僅精選列出以下 4 類關鍵事件，並由上往下依時間先後順序排列：
       (1) 進入下一 Section 前之最後一個 Wafer check 站點
       (2) 有 SPC Group 且有量測 Data 之站點（包含製程站內建量測如 Step 50 DRIE 與 ME 量測站）
       (3) 有 Issue 發生之站點（Defect / SPC OOC / EQP ALM 機台到站 DACT）
       (4) Rework 重工紀錄回報（從 wafer_status 歷史動作與母表 Rework次數 擷取）
    3. 數據與量測項目 & Criteria 分兩行呈現；紀錄之 Owner 統一標示為該站點的 Stage Owner（`{模組} Owner: {Stage Owner}`）。
    """
    step_col = next((c for c in w_grp.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
    mod_col = next((c for c in w_grp.columns if "module" in str(c).lower()), "Module")
    desc_col = next((c for c in w_grp.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
    tool_col = next((c for c in w_grp.columns if "tool" in str(c).lower()), "Process Tool")
    cp_col = next((c for c in w_grp.columns if "check point" in str(c).lower()), "Check point")
    own_col = next((c for c in w_grp.columns if "owner" in str(c).lower()), "Stage Owner")
    fco_col = next((c for c in w_grp.columns if "check out" in str(c).lower()), "Check out Time")
    sh_col = next((c for c in w_grp.columns if "shuttle" in str(c).lower()), "Shuttle Name")
    spc_d_col = next((c for c in w_grp.columns if str(c).strip().lower() == "spc data"), None)
    spc_g_col = next((c for c in w_grp.columns if str(c).strip().lower() in ("spc group", "spc_group")), None)
    tgt_col = next((c for c in w_grp.columns if str(c).strip().lower() == "target"), None)
    ucl_col = next((c for c in w_grp.columns if str(c).strip().lower() == "ucl"), None)
    lcl_col = next((c for c in w_grp.columns if str(c).strip().lower() == "lcl"), None)
    spc_r_col = next((c for c in w_grp.columns if str(c).strip().lower() in ("spc result", "spc_result")), None)
    dd_col = find_defect_desc_col(w_grp.columns)
    rw_col = find_rework_col(w_grp.columns)
    tech_col = find_tech_col(w_grp.columns)

    w_grp = w_grp.reset_index(drop=True)
    total_rows = len(w_grp)
    shuttle_s = extract_first_non_empty(w_grp, sh_col) or extract_lot_id_tag(wid_s) or "—"
    lot_tag_s = extract_lot_id_tag(wid_s) or shuttle_s
    tech_s = extract_wafer_tech(w_grp, tech_col)
    is_15 = is_tsv15_wafer(tech_s, w_grp, step_col)
    sub_steps = [clean_step(x) for x in w_grp[step_col] if "." in clean_step(x)]
    is_15_eff = is_15 and (len(sub_steps) == 0)

    lot_owner = ""
    for _, r0 in w_grp.iterrows():
        if clean_step(r0.get(step_col, "")) == "1":
            lot_owner = str(r0.get(own_col, "")).strip()
            break
    if not lot_owner:
        lot_owner = extract_first_non_empty(w_grp, own_col) or "—"

    # 判定晶圓目前 WIP 停留列 wip_idx
    has_scrap = False
    wip_idx = total_rows
    for idx_r, r in w_grp.iterrows():
        if str(r.get(fco_col, "")).strip().upper() == "SCRP":
            has_scrap = True
            wip_idx = idx_r
            break
    if not has_scrap:
        for idx_r, r in w_grp.iterrows():
            if str(r.get(fco_col, "")).strip().upper() in ("", "NAN", "INPR", "HOLD", "BANK"):
                wip_idx = idx_r
                break

    # 從 wafer_status 擷取各站點歷史時間與 Rework 事件清單
    step_log_times = {}
    rework_log_events = []
    if df_logs is not None and not df_logs.empty:
        lw_cols = [c for c in df_logs.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
        ls_col = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
        la_col = next((c for c in df_logs.columns if str(c).strip().lower() == "action"), "Action")
        lt_col = next((c for c in df_logs.columns if "check out" in str(c).lower() or "time" in str(c).lower() or "時間" in str(c)), "Check out Time")
        lr_col = find_log_record_col(df_logs.columns)
        lrw_col = find_rework_col(df_logs.columns)
        if lw_cols and ls_col in df_logs.columns:
            sub_l = df_logs[df_logs[lw_cols[0]].astype(str).str.strip().str.upper() == str(wid_s).strip().upper()]
            for _, lr in sub_l.iterrows():
                sc_l = clean_step(lr.get(ls_col, ""))
                raw_t_l = str(lr.get(lt_col, "")).strip() if lt_col in sub_l.columns else ""
                dt_l = _ppt_parse_dt(raw_t_l)
                if sc_l and dt_l is not None:
                    step_log_times.setdefault(sc_l, []).append(dt_l)
                act_l = str(lr.get(la_col, "")).strip().upper() if la_col in sub_l.columns else ""
                if act_l == "REWORK":
                    rec_l = strip_tool_log_tags_for_plain_table(str(lr.get(lr_col, "")).strip()) if lr_col in sub_l.columns else ""
                    cnt_l = parse_rework_int(lr.get(lrw_col, "")) if (lrw_col and lrw_col in sub_l.columns) else 0
                    rework_log_events.append({
                        "step": sc_l,
                        "dt": dt_l,
                        "raw_time": raw_t_l,
                        "record": rec_l,
                        "rw_cnt": cnt_l,
                    })
            for sc_k in step_log_times:
                step_log_times[sc_k].sort()

    # 建立該片 Wafer 各站點與異常案件對應查表
    ooc_case_by_step = {}
    def_cases_by_step = {}
    for c_it in (wafer_cases or []):
        st_c = clean_step(c_it.get("step", ""))
        if not st_c:
            continue
        if str(c_it.get("case_kind", "")).upper() == "OOC":
            ooc_case_by_step[st_c] = c_it
        else:
            def_cases_by_step.setdefault(st_c, []).append(c_it)

    if tool_dact_windows is None:
        tool_dact_windows = _parse_tool_dact_windows_from_case_df(df_case_db, case_db_map=case_db_map)

    step_lookup_by_clean = {}
    non_skip_rows_meta = []
    last_major_code = ""

    for idx_r, r in w_grp.iterrows():
        st_s = clean_step(r.get(step_col, "")) or str(idx_r + 1)
        fco_raw = str(r.get(fco_col, "")).strip()
        fco_u = fco_raw.upper()
        raw_m = str(r.get(mod_col, "")).strip()
        raw_t = str(r.get(tool_col, "")).strip()
        canon_t = _match_route_tool_to_canonical(raw_t)
        own_s = str(r.get(own_col, "")).strip()

        is_me_flag = is_me_measurement_step(raw_m, canon_t)
        if not is_me_flag:
            mc_own = map_module_to_issue_code(raw_m)
            if fco_u != "SKIP" and mc_own in MAJOR_CODE_TO_ZH:
                last_major_code = mc_own
            eff_major = mc_own if mc_own in MAJOR_CODE_TO_ZH else (last_major_code or "LI")
            after_proc_m = eff_major
        else:
            eff_major = last_major_code or "LI"
            after_proc_m = last_major_code

        desc_clean = re.sub(r"\s+", " ", str(r.get(desc_col, "")).strip())
        is_wc_flag = ("wafer check" in desc_clean.lower())

        sr_meta = {
            "idx": idx_r,
            "step": st_s,
            "major_code": eff_major,
            "after_proc_major": after_proc_m,
            "raw_mod": raw_m,
            "is_me": is_me_flag,
            "is_wafer_check": is_wc_flag,
            "section": _ppt_get_section_name(st_s, is_15_eff),
            "desc": desc_clean,
            "tool": canon_t or re.sub(r"\s+", " ", raw_t),
            "canon_tool": canon_t,
            "cp": re.sub(r"\s+", " ", str(r.get(cp_col, "")).strip()),
            "owner": own_s,
            "fco_raw": fco_raw,
            "fco_u": fco_u,
            "fco_dt": _ppt_parse_dt(fco_raw),
            "spc_data": str(r.get(spc_d_col, "") if spc_d_col else "").strip(),
            "spc_group": str(r.get(spc_g_col, "") if spc_g_col else "").strip(),
            "target": str(r.get(tgt_col, "") if tgt_col else "").strip(),
            "ucl": str(r.get(ucl_col, "") if ucl_col else "").strip(),
            "lcl": str(r.get(lcl_col, "") if lcl_col else "").strip(),
            "spc_result_raw": str(r.get(spc_r_col, "") if spc_r_col else "").strip(),
            "defect_desc": str(r.get(dd_col, "") if dd_col else "").strip(),
            "rework_cnt": parse_rework_int(r.get(rw_col, "")) if rw_col else 0,
        }
        step_lookup_by_clean[st_s] = sr_meta
        if fco_u != "SKIP" or idx_r == wip_idx:
            non_skip_rows_meta.append(sr_meta)

    def _format_stage_owner_line(mod_zh_str, stage_owner_val, fallback_owner=""):
        eff_own = str(stage_owner_val or "").strip() or str(fallback_owner or "").strip()
        if eff_own:
            return f"{mod_zh_str} Owner: {eff_own}" if mod_zh_str else f"Stage Owner: {eff_own}"
        return f"{mod_zh_str} Owner" if mod_zh_str else "Stage Owner"

    # 找出「進入下一 Section 前之最後一個 Wafer Check」站點集合
    # （對每一個後面還有下一個 Section 的區間，取該區間內最後一個非 SKIP 的 Wafer Check 站點）
    boundary_wafer_check_steps = set()
    sec_runs = []
    for sr in non_skip_rows_meta:
        if not sec_runs or sec_runs[-1][0] != sr["section"]:
            sec_runs.append((sr["section"], [sr]))
        else:
            sec_runs[-1][1].append(sr)
    for run_i, (sec_nm, sr_list_sec) in enumerate(sec_runs):
        has_next_section = (run_i < len(sec_runs) - 1)
        if not has_next_section:
            continue
        wc_in_sec = [s for s in sr_list_sec if s["is_wafer_check"]]
        if wc_in_sec:
            boundary_wafer_check_steps.add(wc_in_sec[-1]["step"])

    # 1. 上方 4 個流程方塊（保持原表示方式與抓資料邏輯不變）
    open_cases_all = [c for c in (wafer_cases or []) if normalize_case_track_status(c.get("Status", "Open")) == "Open"]
    closed_cases_all = [c for c in (wafer_cases or []) if normalize_case_track_status(c.get("Status", "Open")) == "Close"]
    iss_ids = [c["issue_id"] for c in (wafer_cases or [])]
    iss_box_sub = ("、".join(iss_ids[:2]) + (f" 等 {len(iss_ids)} 件" if len(iss_ids) > 2 else "")) if iss_ids else "—"
    act_ids = [c["act_id"] for c in (wafer_cases or [])]
    act_box_sub = ("、".join(act_ids[:2]) + (f" 等 {len(act_ids)} 件" if len(act_ids) > 2 else "")) if act_ids else "—"
    evd_box_sub = f"Open {len(open_cases_all)} / Close {len(closed_cases_all)}｜驗證核准"

    history_events = []

    # =====================================================================
    # 2A. 量測與過關檢驗列 — 僅列出符合以下任一條件之站點：
    #     (1) 進入下一 Section 前之 Wafer check (`st_s in boundary_wafer_check_steps`)
    #     (2) 有 SPC Group 且有量測 Data (`bool(sr["spc_group"]) and bool(sr["spc_data"])`)
    #     (3) 該量測/檢驗站點有 Issue 發生 (`ooc_hit` 或 `def_hits`)
    #     且將【數據】與【量測項目 & Criteria】明確分成上下兩行；紀錄 Owner 標示為該站 Stage Owner。
    # =====================================================================
    for pos_m, sr in enumerate(non_skip_rows_meta):
        st_s = sr["step"]
        ooc_hit = ooc_case_by_step.get(st_s)
        def_hits = def_cases_by_step.get(st_s, [])

        is_pre_next_sec_wc = (st_s in boundary_wafer_check_steps)
        is_spc_with_data = bool(sr["spc_group"]) and bool(sr["spc_data"])
        has_station_issue = bool(ooc_hit or def_hits)

        if not (is_pre_next_sec_wc or is_spc_with_data or has_station_issue):
            continue

        # 若是進入下一 Section 前的 Wafer Check，需已實際過站或已有檢驗結果才列出（避免未來尚未走到的空白站預先出現）
        has_checked_out = (sr["idx"] < wip_idx) or (sr["fco_dt"] is not None)
        has_meas_input = bool(sr["spc_data"] or sr["spc_result_raw"] or has_station_issue)
        if not (has_checked_out or has_meas_input):
            continue

        auto_spc_ev = evaluate_spc_result_value(
            sr["spc_data"], sr["spc_group"], sr["target"], sr["ucl"], sr["lcl"]
        )
        saved_res_u = sr["spc_result_raw"].upper()
        eff_res_u = auto_spc_ev.upper() if auto_spc_ev else saved_res_u

        if ooc_hit or def_hits or eff_res_u in ("OOC", "DEFECT", "FAIL", "NG"):
            pf_label = "Fail"
        else:
            pf_label = "Pass"

        mc_me = sr["after_proc_major"] or sr["major_code"] or "LI"
        m_zh_me = MAJOR_CODE_TO_ZH.get(mc_me, sr["raw_mod"] or mc_me)

        # 第 1 行：量測數據（若有 SPC OOC 則一併標註對應 Issue ID）
        if sr["spc_data"]:
            meas_val_disp = sr["spc_data"]
        elif pf_label == "Fail" and def_hits:
            first_dt = str(def_hits[0].get("Defect Type", "")).strip()
            first_dd = str(def_hits[0].get("defect_desc", "")).strip()
            meas_val_disp = first_dd or (first_dt if first_dt != "待分類" else "Defect")
        else:
            meas_val_disp = pf_label

        line1_data_str = (
            f"{meas_val_disp} | {ooc_hit['issue_id']}"
            if (ooc_hit and ooc_hit.get("issue_id"))
            else meas_val_disp
        )

        # 第 2 行：量測項目 & Criteria（與上方數據明確分行）
        item_parts = []
        if sr["desc"]:
            item_parts.append(sr["desc"])
        if sr["cp"] and sr["cp"].lower() not in sr["desc"].lower():
            item_parts.append(sr["cp"])
        has_criteria_in_cp = ("criteria" in sr["cp"].lower()) or ("±" in sr["cp"]) or ("<" in sr["cp"]) or (">" in sr["cp"])
        if not has_criteria_in_cp and (sr["lcl"] or sr["ucl"] or sr["target"]):
            spec_segs = []
            if sr["target"]:
                spec_segs.append(f"Target:{sr['target']}")
            if sr["lcl"] != "" or sr["ucl"] != "":
                spec_segs.append(f"Spec:{sr['lcl']}~{sr['ucl']}")
            if spec_segs:
                item_parts.append(f"({', '.join(spec_segs)})")
        line2_item_crit_str = " ".join(item_parts).strip() or "Measurement"

        me_dt = sr["fco_dt"]
        if me_dt is None and st_s in step_log_times:
            me_dt = step_log_times[st_s][-1]
        if me_dt is None:
            for back_k in range(pos_m - 1, -1, -1):
                if non_skip_rows_meta[back_k]["fco_dt"] is not None:
                    me_dt = non_skip_rows_meta[back_k]["fco_dt"]
                    break

        owner_ln = _format_stage_owner_line(m_zh_me, sr["owner"], fallback_owner=lot_owner)
        appr_ln = "[量測 Pass]" if pf_label == "Pass" else "[量測異常]"

        history_events.append({
            "kind": "MEAS",
            "type_order": 1,
            "sort_ts": (me_dt.timestamp() if me_dt is not None else 0.0),
            "step_num": _ppt_step_to_int(st_s),
            "col_time": _fmt_hist_datetime_col(me_dt, raw_fallback=sr["fco_raw"]),
            "col_id": f"Step{st_s} Measurement",
            "col_event": f"{m_zh_me}/{pf_label}",
            "is_fail_event": (pf_label == "Fail"),
            "evd_mode": "two_line",
            "evd_line1": line1_data_str,
            "evd_line2": line2_item_crit_str,
            "evd_url": "",
            "evd_is_muted": False,
            "owner_line": owner_ln,
            "appr_line": appr_ln,
        })

    # =====================================================================
    # 2B. 有 Issue 發生站點 — 【SPC OOC Issue & Defect Issue】
    #     - 關聯 ID: `issue ID & 對應 action ID`
    #     - 事件 / 原值 → 新值: `模組 | 發生日 --> 結案日`
    #     - 證據 ID / 版本 / 原始資料連結: 第 1 行 `EVD ID`，第 2 行 `檔案連結`
    #     - 記錄 / 核准: 統一標示該站點之 Stage Owner
    # =====================================================================
    for c_it in (wafer_cases or []):
        c_iss = str(c_it.get("issue_id", "")).strip()
        c_act = str(c_it.get("act_id", "")).strip()
        c_evd = derive_evd_id_from_issue_id(c_iss, c_it.get("Module", ""))
        c_st = normalize_case_track_status(c_it.get("Status", "Open"))
        mc_c = map_module_to_issue_code(c_it.get("Module", ""))
        m_zh_c = MAJOR_CODE_TO_ZH.get(mc_c, str(c_it.get("Module", "")))

        sort_dt = _ppt_parse_dt(c_it.get("detect_time_raw", ""))
        if sort_dt is None:
            d_f, ap_f = parse_filed_date_ampm(c_it.get("filed_time", ""))
            if d_f is not None:
                sort_dt = datetime.datetime.combine(d_f, datetime.time(9 if ap_f != "PM" else 14, 0))
        if sort_dt is None:
            st_c_clean = clean_step(c_it.get("step", ""))
            if st_c_clean in step_log_times:
                sort_dt = step_log_times[st_c_clean][-1]

        occur_d_str = (
            _fmt_hist_date_short(c_it.get("filed_time", ""))
            or _fmt_hist_date_short(c_it.get("detect_time_raw", ""))
            or (sort_dt.strftime("%Y/%m/%d") if sort_dt is not None else "待確認")
        )
        if c_st == "Close":
            close_d_str = (
                _fmt_hist_date_short(c_it.get("updated_at", ""))
                or _fmt_hist_date_short(c_it.get("reentry_time_raw", ""))
                or occur_d_str
            )
        else:
            close_d_str = "Open"

        event_issue_txt = f"{m_zh_c} | {occur_d_str} --> {close_d_str}"

        cr_meta = c_it.get("closure_meta") or {}
        has_cr = has_valid_closure_report(cr_meta)
        cr_url_link = ""
        if has_cr:
            if str(cr_meta.get("mode", "")).lower() == "url" and str(cr_meta.get("url", "")).strip():
                cr_url_link = str(cr_meta["url"]).strip()
                link_disp = cr_url_link
            else:
                link_disp = str(cr_meta.get("name") or "已上傳結案報告").strip()
            evd_mode_c = "two_line"
            evd_l1_c = c_evd
            evd_l2_c = link_disp
        else:
            evd_mode_c = "single"
            evd_l1_c = ""
            evd_l2_c = f"{c_evd} | 尚無檔案連結"

        det_st_clean = clean_step(c_it.get("step") or "")
        prc_st_clean = clean_step(c_it.get("proc_step") or "")
        det_sr = step_lookup_by_clean.get(det_st_clean)
        prc_sr = step_lookup_by_clean.get(prc_st_clean)
        stage_owner_c = (
            str(c_it.get("detect_owner", "")).strip()
            or (det_sr["owner"] if (det_sr and det_sr.get("owner")) else "")
            or (prc_sr["owner"] if (prc_sr and prc_sr.get("owner")) else "")
            or lot_owner
        )
        owner_line_s = _format_stage_owner_line(m_zh_c, stage_owner_c, fallback_owner=lot_owner)
        app_line2 = "[已結案核准]" if c_st == "Close" else "[Open 立案追蹤中]"

        history_events.append({
            "kind": "ISSUE",
            "type_order": 2,
            "sort_ts": (sort_dt.timestamp() if sort_dt is not None else 0.0),
            "step_num": _ppt_step_to_int(c_it.get("step", "1")),
            "col_time": _fmt_hist_datetime_col(
                sort_dt,
                raw_fallback=c_it.get("detect_time_raw", ""),
                filed_fallback=c_it.get("filed_time", ""),
            ),
            "col_id": f"{c_iss} & {c_act}" if (c_iss and c_act) else (c_iss or c_act),
            "col_event": event_issue_txt,
            "is_fail_event": (c_st != "Close"),
            "evd_mode": evd_mode_c,
            "evd_line1": evd_l1_c,
            "evd_line2": evd_l2_c,
            "evd_text": evd_l2_c,
            "evd_url": cr_url_link,
            "evd_is_muted": (not has_cr),
            "owner_line": owner_line_s,
            "appr_line": app_line2,
        })

    # =====================================================================
    # 2C. 有 Issue 發生站點 — 【EQP ALM / Wafer 到站時機台 DACT】
    #     - 關聯 ID: `停機ID`（如 `DACT-ET-01`）
    #     - 事件 / 原值 → 新值: `模組 | 發生日 --> 結案日`
    #     - 證據 ID / 版本 / 原始資料連結: `復機驗證檔`（若無則留空）
    #     - 記錄 / 核准: 該到站製程站點之 Stage Owner
    # =====================================================================
    dact_mod_seq = {}
    recorded_dact_sigs = set()
    tw_tz_now = datetime.timezone(datetime.timedelta(hours=8))
    now_naive_tw = datetime.datetime.now(tw_tz_now).replace(tzinfo=None)

    for pos_d, sr in enumerate(non_skip_rows_meta):
        if sr["is_me"] or sr["idx"] > wip_idx:
            continue
        if sr["idx"] == wip_idx and sr["fco_u"] in ("BANK", "SCRP"):
            continue
        phys_tid_u = map_case_db_key_to_physical_tid(sr["canon_tool"] or sr["tool"]).upper()
        if not phys_tid_u or phys_tid_u in ME_TOOLS_UPPER_SET:
            continue
        cand_wins = tool_dact_windows.get(phys_tid_u, [])
        if not cand_wins:
            continue

        prev_co_dt = None
        for back_k in range(pos_d - 1, -1, -1):
            if non_skip_rows_meta[back_k]["fco_dt"] is not None:
                prev_co_dt = non_skip_rows_meta[back_k]["fco_dt"]
                break
        log_dts_here = step_log_times.get(sr["step"], [])
        arr_dt = prev_co_dt or (log_dts_here[0] if log_dts_here else None) or sr["fco_dt"]
        if sr["idx"] == wip_idx:
            dep_dt = now_naive_tw
            if arr_dt is None:
                arr_dt = now_naive_tw
        else:
            dep_dt = sr["fco_dt"] or (log_dts_here[-1] if log_dts_here else arr_dt)

        matched_win = None
        for w_dact in cand_wins:
            w_s = w_dact.get("start_dt")
            w_e = w_dact.get("end_dt")
            if sr["idx"] == wip_idx and w_dact.get("is_open"):
                matched_win = w_dact
                break
            if arr_dt is not None and dep_dt is not None and w_s is not None:
                eff_we = w_e if w_e is not None else now_naive_tw
                lo_a, hi_d = min(arr_dt, dep_dt), max(arr_dt, dep_dt)
                if w_s <= hi_d and eff_we >= lo_a:
                    matched_win = w_dact
                    break

        if matched_win is None:
            continue

        win_sig = (sr["step"], phys_tid_u, matched_win.get("start_dt"))
        if win_sig in recorded_dact_sigs:
            continue
        recorded_dact_sigs.add(win_sig)

        mc_d = matched_win.get("mod_code") or sr["major_code"] or "ET"
        m_zh_d = MAJOR_CODE_TO_ZH.get(mc_d, matched_win.get("mod_zh") or mc_d)
        dact_mod_seq[mc_d] = dact_mod_seq.get(mc_d, 0) + 1
        dact_id_str = f"DACT-{mc_d}-{dact_mod_seq[mc_d]:02d}"

        ev_dt_d = arr_dt or matched_win.get("start_dt")
        occ_d = (
            matched_win["start_dt"].strftime("%Y/%m/%d")
            if matched_win.get("start_dt") is not None
            else (ev_dt_d.strftime("%Y/%m/%d") if ev_dt_d is not None else "—")
        )
        if matched_win.get("end_dt") is not None and not matched_win.get("is_open"):
            cls_d = matched_win["end_dt"].strftime("%Y/%m/%d")
        else:
            cls_d = "停機中"

        rec_file_txt = str(matched_win.get("recovery_text", "")).strip()
        rec_file_url = str(matched_win.get("recovery_url", "")).strip()

        t_own_d = sr["owner"] or matched_win.get("owner") or lot_owner
        owner_ln_d = _format_stage_owner_line(m_zh_d, t_own_d, fallback_owner=lot_owner)
        appr_ln_d = "[停機處理中]" if matched_win.get("is_open") else "[已復機核准]"

        history_events.append({
            "kind": "DACT",
            "type_order": 0,
            "sort_ts": (ev_dt_d.timestamp() if ev_dt_d is not None else 0.0),
            "step_num": _ppt_step_to_int(sr["step"]),
            "col_time": _fmt_hist_datetime_col(ev_dt_d),
            "col_id": dact_id_str,
            "col_event": f"{m_zh_d} | {occ_d} --> {cls_d}",
            "is_fail_event": bool(matched_win.get("is_open")),
            "evd_mode": ("prefix_link" if rec_file_url else "single"),
            "evd_prefix": "",
            "evd_text": rec_file_txt,
            "evd_url": rec_file_url,
            "evd_is_muted": False,
            "owner_line": owner_ln_d,
            "appr_line": appr_ln_d,
        })

    # =====================================================================
    # 2D. 【Rework 重工回報】
    #     - 優先從 wafer_status 歷史紀錄擷取每一筆 `Action == 'Rework'` 事件
    #     - 若母表站點填有 `Rework次數 > 0` 但 wafer_status 無對應紀錄（例如事後於 Edit Data 補登），亦自動補列回報
    #     - 記錄 / 核准: 該觸發/重工站點之 Stage Owner
    # =====================================================================
    covered_rw_steps = set()
    for rw_idx, rw_ev in enumerate(rework_log_events, start=1):
        st_from = rw_ev["step"] or ""
        rec_raw = rw_ev["record"] or ""
        rw_num = rw_ev["rw_cnt"]
        if rw_num <= 0:
            m_rn = re.search(r"Rework\s*#(\d+)", rec_raw, flags=re.IGNORECASE)
            rw_num = int(m_rn.group(1)) if m_rn else rw_idx

        m_tgt = re.search(r"Step\s*([0-9]+(?:\.[0-9]+)?)\s*(?:➔|->|-->)\s*Step\s*([0-9]+(?:\.[0-9]+)?)", rec_raw, flags=re.IGNORECASE)
        if m_tgt:
            st_a = clean_step(m_tgt.group(1)) or st_from
            st_b = clean_step(m_tgt.group(2))
            jump_desc = f"Step{st_a} --> Step{st_b}"
            covered_rw_steps.update({st_a, st_b})
        else:
            st_a = st_from
            st_b = st_from
            jump_desc = f"Step{st_a} 本站重工" if st_a else "Rework"
            if st_a:
                covered_rw_steps.add(st_a)

        # 剝除開頭的 `[Rework #1 | Step X ➔ Step Y]` 標籤以取出乾淨的重工原因
        clean_reason = re.sub(r"^\s*\[Rework[^\]]*\]\s*", "", rec_raw, flags=re.IGNORECASE).strip()

        sr_from = step_lookup_by_clean.get(st_a) or step_lookup_by_clean.get(st_b)
        mc_rw = (sr_from["after_proc_major"] or sr_from["major_code"]) if sr_from else "LI"
        m_zh_rw = MAJOR_CODE_TO_ZH.get(mc_rw, (sr_from["raw_mod"] if sr_from else mc_rw))
        own_rw = (sr_from["owner"] if sr_from else "") or lot_owner
        owner_ln_rw = _format_stage_owner_line(m_zh_rw, own_rw, fallback_owner=lot_owner)

        sr_tgt = step_lookup_by_clean.get(st_b) if st_b else sr_from
        is_rw_done = bool(sr_tgt and (sr_tgt["idx"] < wip_idx or sr_tgt["fco_dt"] is not None))
        appr_ln_rw = f"[Rework #{rw_num} 已完成]" if is_rw_done else f"[Rework #{rw_num} 執行中]"

        evd_l1_rw = f"Rework #{rw_num}" + (f" | {clean_reason}" if clean_reason else "")
        evd_l2_rw = f"{sr_tgt['desc']} ({sr_tgt['tool']})".strip() if (sr_tgt and sr_tgt.get("desc")) else ""

        history_events.append({
            "kind": "REWORK",
            "type_order": 3,
            "sort_ts": (rw_ev["dt"].timestamp() if rw_ev["dt"] is not None else 0.0),
            "step_num": _ppt_step_to_int(st_a or "1"),
            "col_time": _fmt_hist_datetime_col(rw_ev["dt"], raw_fallback=rw_ev["raw_time"]),
            "col_id": f"Step{st_a} Rework" if st_a else f"Rework #{rw_num}",
            "col_event": f"{m_zh_rw} | {jump_desc}",
            "is_fail_event": (not is_rw_done),
            "evd_mode": ("two_line" if evd_l2_rw else "single"),
            "evd_line1": evd_l1_rw,
            "evd_line2": evd_l2_rw,
            "evd_text": evd_l1_rw,
            "evd_url": "",
            "evd_is_muted": False,
            "owner_line": owner_ln_rw,
            "appr_line": appr_ln_rw,
        })

    # 若母表有站點填了 Rework次數 > 0，但 wafer_status 完全無 Rework log，自動合併連續重工區間進行回報
    if not rework_log_events:
        manual_rw_runs = []
        for sr in non_skip_rows_meta:
            if sr["rework_cnt"] > 0 and sr["step"] not in covered_rw_steps:
                if manual_rw_runs and (sr["idx"] - manual_rw_runs[-1][-1]["idx"] <= 1) and (sr["rework_cnt"] == manual_rw_runs[-1][-1]["rework_cnt"]):
                    manual_rw_runs[-1].append(sr)
                else:
                    manual_rw_runs.append([sr])
        for m_run in manual_rw_runs:
            sr_first, sr_last = m_run[0], m_run[-1]
            rw_c_val = sr_last["rework_cnt"]
            mc_mrw = sr_last["after_proc_major"] or sr_last["major_code"] or "LI"
            m_zh_mrw = MAJOR_CODE_TO_ZH.get(mc_mrw, sr_last["raw_mod"] or mc_mrw)
            jump_mrw = (
                f"Step{sr_last['step']} --> Step{sr_first['step']}"
                if sr_first["step"] != sr_last["step"]
                else f"Step{sr_last['step']} 本站重工"
            )
            dt_mrw = sr_last["fco_dt"] or sr_first["fco_dt"]
            is_mrw_done = (sr_last["idx"] < wip_idx) or (sr_last["fco_dt"] is not None)
            history_events.append({
                "kind": "REWORK",
                "type_order": 3,
                "sort_ts": (dt_mrw.timestamp() if dt_mrw is not None else 0.0),
                "step_num": _ppt_step_to_int(sr_last["step"]),
                "col_time": _fmt_hist_datetime_col(dt_mrw, raw_fallback=sr_last["fco_raw"]),
                "col_id": f"Step{sr_last['step']} Rework",
                "col_event": f"{m_zh_mrw} | {jump_mrw}",
                "is_fail_event": (not is_mrw_done),
                "evd_mode": "two_line",
                "evd_line1": f"Rework次數: {rw_c_val}",
                "evd_line2": f"{sr_first['desc']} ({sr_first['tool']})".strip(),
                "evd_text": f"Rework次數: {rw_c_val}",
                "evd_url": "",
                "evd_is_muted": False,
                "owner_line": _format_stage_owner_line(m_zh_mrw, sr_last["owner"] or sr_first["owner"], fallback_owner=lot_owner),
                "appr_line": f"[Rework #{rw_c_val} 已完成]" if is_mrw_done else f"[Rework #{rw_c_val} 執行中]",
            })

    # 由上往下以時間先後順序排列（無時間戳記者排至後段並按站點順序排列）
    history_events.sort(
        key=lambda e: (
            0 if e["sort_ts"] > 0 else 1,
            e["sort_ts"],
            e["step_num"],
            e.get("type_order", 1),
        )
    )

    return {
        "wid": wid_s,
        "shuttle": shuttle_s,
        "lot_tag": lot_tag_s,
        "lot_owner": lot_owner,
        "open_issue_cnt": len(open_cases_all),
        "open_action_cnt": len(open_cases_all),
        "flow_boxes": [
            ("Lot / Wafer", f"{shuttle_s} / {wid_s}"),
            ("Issue / EQP / Risk", iss_box_sub),
            ("Action", act_box_sub),
            ("Evidence / Closure", evd_box_sub),
        ],
        "history_events": history_events,
    }

def _set_plan_est_runs_cell(cell, base_mmdd, font_size=9.5, navy_rgb=(21, 58, 85), gray_rgb=(150, 150, 150)):
    """設定『基準 → 預估』儲存格文字：基準日深色 + `→ ` + `自己填` 淺灰色"""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.06)
    cell.margin_right = Inches(0.06)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER

    r1 = p.add_run()
    if base_mmdd:
        r1.text = f"{base_mmdd} → "
        _ppt_set_run_font(r1, font_size=font_size, bold=False, color=navy_rgb)
    else:
        r1.text = "自己填 → "
        _ppt_set_run_font(r1, font_size=font_size, bold=False, color=gray_rgb)

    r2 = p.add_run()
    r2.text = "自己填"
    _ppt_set_run_font(r2, font_size=font_size, bold=False, color=gray_rgb)

def _draw_shuttle_integration_overview_slides(prs, shuttle_ctx, upd_date_str):
    """
    依最新指定『製程整合進度總覽 | 四大模組』格式繪製整個團隊 (Shuttle) 所有 Wafer 進度投影片：
    - 副標題：團隊 : X  |  Shuttle : Y  |  Lot ID: Z  |  更新 : YYYY/MM/DD  |  整合 Owner : 漢鼎
    - 雙 KPI 卡片：未結案 Issue、未完成 Action
    - 固定分頁順序：
        * 第一頁：在製中 Wafer
        * 第二頁：已出貨 Wafer
        * 第三頁：Bank 中 Wafer
        * （若該團隊有已報廢 Wafer 則自動附加於第四頁，確保不遺漏）
    - 各分類內若晶圓較多超過單頁高度時，會自動換頁延續後再進入下一分類頁。
    """
    NAVY = (21, 58, 85)
    TEAL = (0, 125, 131)
    RED_ACC = (184, 64, 57)
    AMB_ACC = (173, 118, 38)
    GOLD = (196, 154, 55)
    CARD_BG = (241, 245, 247)
    DARK = (33, 37, 41)
    SLATE_SUB = (73, 80, 87)
    GRAY_HINT = (150, 150, 150)

    wafer_entries = shuttle_ctx.get("wafer_entries") or []
    team_disp = shuttle_ctx.get("team", "—") or "—"
    shuttle_disp = shuttle_ctx.get("shuttle", "—") or "—"
    lot_id_disp = shuttle_ctx.get("lot_ids_str", "—") or "—"
    open_iss_tot = int(shuttle_ctx.get("open_issue_cnt", 0) or 0)
    open_act_tot = int(shuttle_ctx.get("open_action_cnt", 0) or 0)

    wip_entries = [we for we in wafer_entries if we.get("state_cat") == "WIP"]
    ship_entries = [we for we in wafer_entries if we.get("state_cat") == "SHIPPED"]
    bank_entries = [we for we in wafer_entries if we.get("state_cat") in ("WAIT_KICKOFF", "BANK")]
    scrap_entries = [we for we in wafer_entries if we.get("state_cat") == "SCRAPPED"]

    category_sections = [
        ("在製中 Wafer", wip_entries, "目前此團隊 (Shuttle) 無在製中 Wafer。"),
        ("已出貨 Wafer", ship_entries, "目前此團隊 (Shuttle) 尚無已出貨 Wafer。"),
        ("Bank 中 Wafer", bank_entries, "目前此團隊 (Shuttle) 無 Bank 中 Wafer。"),
    ]
    if scrap_entries:
        category_sections.append(("已報廢 Wafer", scrap_entries, "目前無已報廢 Wafer。"))

    # 依單頁可用垂直空間 (y: 2.84 ~ 7.30，共 4.46 吋) 將各分類獨立分頁（不同分類絕不混頁）
    MAX_SLIDE_Y = 7.30
    START_Y = 2.84
    AVAIL_H = MAX_SLIDE_Y - START_Y

    pages_plan = []  # [(cat_title, total_cat_cnt, cat_sub_pg, cat_sub_tot, page_entries, empty_msg), ...]
    for cat_title, cat_list, emp_msg in category_sections:
        if not cat_list:
            pages_plan.append((cat_title, 0, 1, 1, [], emp_msg))
            continue
        sub_chunks = []
        cur_p = []
        cur_h = 0.0
        for w_ent in cat_list:
            n_r = max(1, len(w_ent.get("rows") or []))
            est_h = 0.27 + 0.34 + n_r * 0.48 + 0.14
            if cur_p and (cur_h + est_h > AVAIL_H):
                sub_chunks.append(cur_p)
                cur_p = [w_ent]
                cur_h = est_h
            else:
                cur_p.append(w_ent)
                cur_h += est_h
        if cur_p:
            sub_chunks.append(cur_p)
        for s_idx, ch in enumerate(sub_chunks, start=1):
            pages_plan.append((cat_title, len(cat_list), s_idx, len(sub_chunks), ch, emp_msg))

    total_pages = len(pages_plan)
    col_ws = [1.68, 3.55, 1.05, 1.62, 1.15, 3.32]  # 總寬 12.37 吋，對齊金色橫線 (0.48 ~ 12.85)

    status_pill_map = {
        "PASS": ((231, 243, 238), (36, 130, 67)),
        "HOLD": ((251, 237, 234), (198, 88, 24)),
        "WAIT": ((238, 242, 246), (33, 37, 41)),
    }
    wafer_tag_color_map = {
        "SHIPPED": (25, 135, 84),
        "WIP": (13, 110, 253),
        "WAIT_KICKOFF": (108, 117, 125),
        "BANK": (108, 117, 125),
        "SCRAPPED": (201, 42, 42),
    }

    for pg_no, (cat_title, cat_tot_cnt, sub_pg, sub_tot, page_entries, emp_msg) in enumerate(pages_plan, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        main_t = "製程整合進度總覽 | 四大模組" + (f" ({pg_no}/{total_pages})" if total_pages > 1 else "")
        _add_niar_template_header(
            slide,
            main_t,
            [
                ("團隊 : ", False, (0, 0, 0)),
                (team_disp, True, DARK),
                ("   |   Shuttle : ", False, (0, 0, 0)),
                (shuttle_disp, True, DARK),
                ("   |   Lot ID: ", False, (0, 0, 0)),
                (lot_id_disp, True, DARK),
                ("   |   更新 : ", False, (0, 0, 0)),
                (upd_date_str, False, DARK),
                ("   |   整合 Owner : ", False, (0, 0, 0)),
                (FIXED_INTEGRATION_OWNER, True, DARK),
            ],
            gold_rgb=GOLD,
            navy_rgb=NAVY,
        )

        # 雙 KPI 統計卡片：未結案 Issue、未完成 Action
        kpi_specs = [
            (str(open_iss_tot), "未結案 Issue", RED_ACC),
            (str(open_act_tot), "未完成 Action", AMB_ACC),
        ]
        card_w = 2.96
        card_h = 0.72
        card_gap = 0.18
        card_y = 1.54
        for idx_k, (val_str, lbl_str, acc_rgb) in enumerate(kpi_specs):
            cx = 0.48 + idx_k * (card_w + card_gap)
            bg_sh = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(cx), Inches(card_y), Inches(card_w), Inches(card_h)
            )
            bg_sh.fill.solid()
            bg_sh.fill.fore_color.rgb = RGBColor(*CARD_BG)
            bg_sh.line.fill.background()

            bar_sh = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(cx), Inches(card_y), Inches(0.055), Inches(card_h)
            )
            bar_sh.fill.solid()
            bar_sh.fill.fore_color.rgb = RGBColor(*acc_rgb)
            bar_sh.line.fill.background()

            val_w = 0.85
            tb_v = slide.shapes.add_textbox(Inches(cx + 0.14), Inches(card_y + 0.09), Inches(val_w), Inches(0.52))
            tb_v.text_frame.word_wrap = False
            tb_v.text_frame.margin_left = tb_v.text_frame.margin_right = tb_v.text_frame.margin_top = tb_v.text_frame.margin_bottom = 0
            rv = tb_v.text_frame.paragraphs[0].add_run()
            rv.text = val_str
            _ppt_set_run_font(rv, font_size=23, bold=True, color=acc_rgb)

            tb_l = slide.shapes.add_textbox(
                Inches(cx + 0.16 + val_w), Inches(card_y + 0.19), Inches(card_w - val_w - 0.22), Inches(0.36)
            )
            tb_l.text_frame.word_wrap = False
            tb_l.text_frame.margin_left = tb_l.text_frame.margin_right = tb_l.text_frame.margin_top = tb_l.text_frame.margin_bottom = 0
            rl = tb_l.text_frame.paragraphs[0].add_run()
            rl.text = lbl_str
            _ppt_set_run_font(rl, font_size=13, bold=True, color=NAVY)

        # 區段標題（附加本頁分類：在製中 Wafer / 已出貨 Wafer / Bank 中 Wafer）與右側三狀態圖例
        sec_y = 2.42
        sec_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.48), Inches(sec_y), Inches(0.055), Inches(0.27)
        )
        sec_bar.fill.solid()
        sec_bar.fill.fore_color.rgb = RGBColor(*TEAL)
        sec_bar.line.fill.background()

        tb_sec = slide.shapes.add_textbox(Inches(0.61), Inches(sec_y - 0.04), Inches(6.60), Inches(0.34))
        tb_sec.text_frame.margin_left = tb_sec.text_frame.margin_top = 0
        p_sec = tb_sec.text_frame.paragraphs[0]
        r_sec = p_sec.add_run()
        r_sec.text = "目前工序、交期與放行條件"
        _ppt_set_run_font(r_sec, font_size=15.5, bold=True, color=NAVY)

        sub_pg_tag = f" {sub_pg}/{sub_tot}" if sub_tot > 1 else ""
        r_cat = p_sec.add_run()
        r_cat.text = f"  ｜  {cat_title} ({cat_tot_cnt} 片{sub_pg_tag})"
        _ppt_set_run_font(r_cat, font_size=13.0, bold=True, color=TEAL)

        tb_leg = slide.shapes.add_textbox(Inches(7.30), Inches(sec_y - 0.02), Inches(5.55), Inches(0.32))
        tb_leg.text_frame.margin_left = tb_leg.text_frame.margin_right = tb_leg.text_frame.margin_top = 0
        p_leg = tb_leg.text_frame.paragraphs[0]
        p_leg.alignment = PP_ALIGN.RIGHT
        leg_items = [
            ("PASS 放行", (36, 130, 67)),
            ("HOLD 暫停", (198, 88, 24)),
            ("WAIT 待前站", (20, 20, 20)),
        ]
        for idx_lg, (lg_txt, lg_rgb) in enumerate(leg_items):
            if idx_lg > 0:
                r_sp = p_leg.add_run()
                r_sp.text = "    "
                _ppt_set_run_font(r_sp, font_size=11.5, bold=True, color=DARK)
            r_lg = p_leg.add_run()
            r_lg.text = lg_txt
            _ppt_set_run_font(r_lg, font_size=11.5, bold=True, color=lg_rgb)

        if not page_entries:
            emp_box = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.48), Inches(2.96), Inches(12.37), Inches(0.76)
            )
            emp_box.fill.solid()
            emp_box.fill.fore_color.rgb = RGBColor(*CARD_BG)
            emp_box.line.color.rgb = RGBColor(218, 224, 230)
            emp_box.line.width = Pt(1.0)
            emp_box.vertical_anchor = MSO_ANCHOR.MIDDLE
            p_em = emp_box.text_frame.paragraphs[0]
            p_em.alignment = PP_ALIGN.CENTER
            r_emp = p_em.add_run()
            r_emp.text = emp_msg
            _ppt_set_run_font(r_emp, font_size=12.0, bold=False, color=GRAY_HINT)
            continue

        # 依據本頁包含之 Wafer 數量與總列數，彈性微調列高與間距，讓版面飽滿且不溢出
        tot_rows_page = sum(max(1, len(we.get("rows") or [])) for we in page_entries)
        n_tbls_page = len(page_entries)
        if n_tbls_page == 1 and tot_rows_page <= 3:
            lbl_h, hdr_h, data_row_h, blk_gap, f_base = 0.30, 0.42, 0.64, 0.18, 10.2
        elif tot_rows_page <= 5 and n_tbls_page <= 2:
            lbl_h, hdr_h, data_row_h, blk_gap, f_base = 0.27, 0.36, 0.54, 0.15, 9.6
        else:
            fixed_overhead = n_tbls_page * (0.25 + 0.32 + 0.12)
            rem_for_rows = max(1.20, AVAIL_H - fixed_overhead)
            lbl_h, hdr_h, blk_gap, f_base = 0.25, 0.32, 0.12, 8.9
            data_row_h = min(0.48, max(0.36, rem_for_rows / float(max(1, tot_rows_page))))

        curr_y = START_Y
        hdr_txts = ["模組 / 負責人", "目前工序 / 品質關卡", "狀態", "基準 → 預估", "實際放行", "下一步 / 關聯 ID"]
        hdr_aligns = [PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.LEFT]

        for we in page_entries:
            w_rows = we.get("rows") or []
            n_r = max(1, len(w_rows))

            # Wafer ID 獨立表格標題列
            tb_wl = slide.shapes.add_textbox(Inches(0.48), Inches(curr_y), Inches(12.37), Inches(lbl_h))
            tf_wl = tb_wl.text_frame
            tf_wl.word_wrap = True
            tf_wl.margin_left = tf_wl.margin_right = tf_wl.margin_top = tf_wl.margin_bottom = 0
            p_wl = tf_wl.paragraphs[0]
            rw_id = p_wl.add_run()
            rw_id.text = we["wid"]
            _ppt_set_run_font(rw_id, font_size=12.5, bold=True, color=(0, 0, 0))

            if we.get("state_tag"):
                rw_st = p_wl.add_run()
                rw_st.text = f"   （{we['state_tag']}）"
                st_cat_rgb = wafer_tag_color_map.get(we.get("state_cat", ""), SLATE_SUB)
                _ppt_set_run_font(rw_st, font_size=10.2, bold=True, color=st_cat_rgb)

            curr_y += lbl_h

            t_sh = slide.shapes.add_table(
                1 + n_r,
                6,
                Inches(0.48),
                Inches(curr_y),
                Inches(sum(col_ws)),
                Inches(hdr_h + n_r * data_row_h),
            )
            tbl = t_sh.table
            t_pr = tbl._tbl.tblPr
            st_el = t_pr.find(qn("a:tableStyleId"))
            if st_el is not None:
                t_pr.remove(st_el)

            for ci, cw in enumerate(col_ws):
                tbl.columns[ci].width = Inches(cw)
            tbl.rows[0].height = Inches(hdr_h)

            for ci, h_txt in enumerate(hdr_txts):
                hc = tbl.cell(0, ci)
                hc.fill.solid()
                hc.fill.fore_color.rgb = RGBColor(*NAVY)
                _ppt_set_custom_borders(hc, top_c="FFFFFF", bottom_c="FFFFFF", left_c="FFFFFF", right_c="FFFFFF", width_emu="12700")
                _ppt_set_cell_text(hc, h_txt, font_size=max(9.5, f_base), bold=True, color=(255, 255, 255), align=hdr_aligns[ci])
                hc.margin_left = Inches(0.08)

            for r_idx, r_data in enumerate(w_rows, start=1):
                tbl.rows[r_idx].height = Inches(data_row_h)
                base_bg = (255, 255, 255) if (r_idx % 2 == 1) else (246, 248, 250)
                st_code = r_data["status"]
                st_bg, st_fg = status_pill_map.get(st_code, ((241, 245, 247), DARK))

                for ci in range(6):
                    dc = tbl.cell(r_idx, ci)
                    dc.fill.solid()
                    dc.fill.fore_color.rgb = RGBColor(*(st_bg if ci == 2 else base_bg))
                    _ppt_set_custom_borders(dc, top_c="FFFFFF", bottom_c="E9ECEF", left_c="FFFFFF", right_c="FFFFFF", width_emu="12700")

                # Col 0: 模組 / 負責人 (固定：黃光 [育德]、蝕刻 [祐名]、薄膜 [博任]、封裝 [沛伶])
                _ppt_set_cell_text(tbl.cell(r_idx, 0), r_data["col_mod_owner"], font_size=f_base, bold=True, color=(0, 0, 0), align=PP_ALIGN.LEFT)
                tbl.cell(r_idx, 0).margin_left = Inches(0.08)

                # Col 1: 目前工序 / 品質關卡 (第 1 行製程站點、第 2 行後接量測站點項目)
                _set_two_line_styled_cell(
                    tbl.cell(r_idx, 1),
                    line1_txt=r_data["gate_line1"],
                    line1_rgb=DARK,
                    line1_bold=False,
                    line2_txt=r_data["gate_line2"],
                    line2_rgb=SLATE_SUB,
                    line2_bold=False,
                    font_size=max(8.6, f_base - 0.3),
                )

                # Col 2: 狀態 (PASS / HOLD / WAIT)
                _ppt_set_cell_text(tbl.cell(r_idx, 2), st_code, font_size=f_base, bold=True, color=st_fg, align=PP_ALIGN.CENTER)

                # Col 3: 基準 → 預估 (`MM/DD → 自己填`)
                _set_plan_est_runs_cell(
                    tbl.cell(r_idx, 3),
                    base_mmdd=r_data.get("base_mmdd", ""),
                    font_size=max(8.8, f_base - 0.2),
                    navy_rgb=NAVY,
                    gray_rgb=GRAY_HINT,
                )

                # Col 4: 實際放行 (`自己填`)
                _ppt_set_cell_text(tbl.cell(r_idx, 4), "自己填", font_size=max(8.8, f_base - 0.2), bold=False, color=GRAY_HINT, align=PP_ALIGN.CENTER)

                # Col 5: 下一步 / 關聯 ID (`ISS-XX-01 & EVD-XX-01`、`待前站量測` 或 `NA`)
                nxt_txt = r_data["col_next_id"]
                if r_data.get("has_issue"):
                    nxt_col_rgb = RED_ACC
                    nxt_bold = True
                elif nxt_txt == "待前站量測":
                    nxt_col_rgb = NAVY
                    nxt_bold = True
                else:
                    nxt_col_rgb = DARK
                    nxt_bold = False
                _ppt_set_cell_text(
                    tbl.cell(r_idx, 5),
                    nxt_txt,
                    font_size=max(8.8, f_base - 0.2),
                    bold=nxt_bold,
                    color=nxt_col_rgb,
                    align=PP_ALIGN.LEFT,
                )
                tbl.cell(r_idx, 5).margin_left = Inches(0.08)

            curr_y += hdr_h + n_r * data_row_h + blk_gap

def _set_two_line_styled_cell(cell, line1_txt, line1_rgb, line1_bold, line2_txt, line2_rgb, line2_bold, font_size=9.5, hyperlink_line2=""):
    """設定雙行不同顏色/超連結之儲存格文字 (供『目前工序/品質關卡』、『證據 ID / 連結』與『記錄 / 核准』使用)"""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.08)
    cell.margin_right = Inches(0.06)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.LEFT
    r1 = p1.add_run()
    r1.text = str(line1_txt or "")
    _ppt_set_run_font(r1, font_size=font_size, bold=line1_bold, color=line1_rgb)

    if str(line2_txt or "").strip():
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.LEFT
        r2 = p2.add_run()
        r2.text = str(line2_txt)
        _ppt_set_run_font(r2, font_size=max(8.3, font_size - 0.5), bold=line2_bold, color=line2_rgb)
        if hyperlink_line2:
            try:
                r2.hyperlink.address = hyperlink_line2
            except Exception:
                pass

def _set_prefix_and_link_cell(cell, prefix_txt, main_txt, prefix_rgb, main_rgb, prefix_bold=True, font_size=9.2, hyperlink_url=""):
    """設定單段或多段『EVD ID | 檔案連結』或純文字儲存格（支援超連結與留空）"""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.08)
    cell.margin_right = Inches(0.06)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT

    if not str(prefix_txt or "").strip() and not str(main_txt or "").strip():
        r_empty = p.add_run()
        r_empty.text = ""
        _ppt_set_run_font(r_empty, font_size=font_size, bold=False, color=main_rgb)
        return

    if str(prefix_txt or ""):
        r_pre = p.add_run()
        r_pre.text = str(prefix_txt)
        _ppt_set_run_font(r_pre, font_size=font_size, bold=prefix_bold, color=prefix_rgb)

    if str(main_txt or ""):
        r_m = p.add_run()
        r_m.text = str(main_txt)
        _ppt_set_run_font(r_m, font_size=font_size, bold=False, color=main_rgb)
        if hyperlink_url:
            try:
                r_m.hyperlink.address = hyperlink_url
            except Exception:
                pass

def _draw_wafer_engineering_history_slides(prs, ctx, upd_date_str, custom_owner=""):
    """
    依最新指定『工程履歷 | 證據、版本與結案追溯』格式繪製投影片：
    1. History & Evidence 以上部分（主標題、副標題、4 個流程方塊）維持原表示方式與抓資料邏輯不變。
    2. History & Evidence 表格（5 欄黑框格線：日期/時間、關聯 ID、事件/原值→新值、證據 ID/版本/原始資料連結、記錄/核准）：
       僅列出：① 進入下一 Section 前 Wafer check、② 有 SPC Group 且有量測 Data、③ Issue 發生站點 (Defect/SPC OOC/EQP ALM)、④ Rework 回報；
       數據與量測項目 & Criteria 上下分行，記錄欄標示 Stage Owner，單頁放不完自動分頁。
    """
    NAVY = (21, 58, 85)
    TEAL = (0, 125, 131)
    GOLD = (196, 154, 55)
    BOX_BG = (241, 245, 247)
    BOX_BD = (214, 222, 229)
    ZEBRA_BG = (244, 247, 249)
    SLATE_SUB = (82, 100, 117)
    DARK = (33, 37, 41)
    RED_ACC = (184, 64, 57)
    ORANGE_RW = (217, 72, 15)
    GRAY_HINT = (150, 150, 150)
    LINK_BLUE = (13, 110, 253)

    owner_show = custom_owner.strip() if str(custom_owner or "").strip() else "明道"
    events = ctx.get("history_events") or []

    # 計算每筆紀錄預估列高以自動分頁（雙行量測/長連結每頁最多 6~7 列，確保不超出頁面底部 y=7.25"）
    AVAIL_TBL_H = 4.10
    ev_chunks = []
    cur_chunk = []
    cur_h_sum = 0.0
    for ev in events:
        evd_total_len = len(str(ev.get("evd_line1", "")) + str(ev.get("evd_line2", "")) + str(ev.get("evd_text", "")))
        est_rh = 0.66 if evd_total_len > 56 else 0.56
        if cur_chunk and (len(cur_chunk) >= 7 or (cur_h_sum + est_rh > AVAIL_TBL_H)):
            ev_chunks.append(cur_chunk)
            cur_chunk = [ev]
            cur_h_sum = est_rh
        else:
            cur_chunk.append(ev)
            cur_h_sum += est_rh
    if cur_chunk or not ev_chunks:
        ev_chunks.append(cur_chunk)

    tot_pages = len(ev_chunks)

    for pg_idx, ev_chunk in enumerate(ev_chunks, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        title_s = "工程履歷 | 證據、版本與結案追溯" + (f" ({pg_idx}/{tot_pages})" if tot_pages > 1 else "")
        _add_niar_template_header(
            slide,
            title_s,
            [
                ("Shuttle : ", False, (0, 0, 0)),
                (ctx["shuttle"], True, DARK),
                ("     |     Wafer ID : ", False, (0, 0, 0)),
                (ctx["wid"], True, DARK),
                ("     |     更新日 : ", False, (0, 0, 0)),
                (upd_date_str, False, DARK),
                ("     |     整合 Owner : ", False, (0, 0, 0)),
                (owner_show, True, DARK),
            ],
            gold_rgb=GOLD,
            navy_rgb=NAVY,
        )

        # History & Evidence 以上 4 個流程方塊：維持原樣不變
        bw = 2.85
        bh = 0.72
        bgap = 0.323
        by = 1.56
        for idx_b, (b_title, b_sub) in enumerate(ctx["flow_boxes"]):
            bx = 0.48 + idx_b * (bw + bgap)
            b_sh = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bh)
            )
            b_sh.fill.solid()
            b_sh.fill.fore_color.rgb = RGBColor(*BOX_BG)
            b_sh.line.color.rgb = RGBColor(*BOX_BD)
            b_sh.line.width = Pt(0.9)
            b_sh.vertical_anchor = MSO_ANCHOR.MIDDLE

            tf_b = b_sh.text_frame
            tf_b.word_wrap = True
            tf_b.margin_left = tf_b.margin_right = Inches(0.08)
            tf_b.margin_top = tf_b.margin_bottom = Inches(0.04)
            p1 = tf_b.paragraphs[0]
            p1.alignment = PP_ALIGN.CENTER
            p1.space_after = Pt(2)
            r1 = p1.add_run()
            r1.text = b_title
            _ppt_set_run_font(r1, font_size=12.2, bold=True, color=NAVY)

            p2 = tf_b.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            r2 = p2.add_run()
            r2.text = b_sub
            _ppt_set_run_font(r2, font_size=10.0, bold=False, color=SLATE_SUB)

            if idx_b < 3:
                arr_sh = slide.shapes.add_shape(
                    MSO_SHAPE.RIGHT_ARROW,
                    Inches(bx + bw + 0.066),
                    Inches(by + 0.27),
                    Inches(0.19),
                    Inches(0.18),
                )
                arr_sh.fill.solid()
                arr_sh.fill.fore_color.rgb = RGBColor(*TEAL)
                arr_sh.line.fill.background()

        # Section: History & Evidence
        sec1_y = 2.44
        sec1_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.48), Inches(sec1_y), Inches(0.055), Inches(0.26)
        )
        sec1_bar.fill.solid()
        sec1_bar.fill.fore_color.rgb = RGBColor(*TEAL)
        sec1_bar.line.fill.background()

        tb_sec1 = slide.shapes.add_textbox(Inches(0.60), Inches(sec1_y - 0.04), Inches(7.50), Inches(0.32))
        tb_sec1.text_frame.margin_left = tb_sec1.text_frame.margin_top = 0
        r_sec1 = tb_sec1.text_frame.paragraphs[0].add_run()
        r_sec1.text = "History & Evidence"
        _ppt_set_run_font(r_sec1, font_size=15.0, bold=True, color=NAVY)

        col_ws_1 = [1.50, 2.05, 2.75, 4.02, 2.05]  # 總寬 12.37 吋，對齊上方金色分隔線 (0.48 ~ 12.85)
        n_ev = max(1, len(ev_chunk))
        hdr_h_1 = 0.40
        if n_ev <= 3:
            row_h_1 = 0.72
            f_cell = 9.5
        elif n_ev <= 5:
            row_h_1 = 0.62
            f_cell = 9.2
        else:
            row_h_1 = min(0.58, max(0.50, AVAIL_TBL_H / float(n_ev)))
            f_cell = 8.9
        tbl1_y = 2.78

        t_sh1 = slide.shapes.add_table(
            1 + n_ev, 5, Inches(0.48), Inches(tbl1_y), Inches(sum(col_ws_1)), Inches(hdr_h_1 + n_ev * row_h_1)
        )
        tbl1 = t_sh1.table
        t_pr1 = tbl1._tbl.tblPr
        st_el1 = t_pr1.find(qn("a:tableStyleId"))
        if st_el1 is not None:
            t_pr1.remove(st_el1)

        for ci, cw in enumerate(col_ws_1):
            tbl1.columns[ci].width = Inches(cw)
        tbl1.rows[0].height = Inches(hdr_h_1)

        hdr_txts_1 = ["日期 / 時間", "關聯 ID", "事件 / 原值 → 新值", "證據 ID / 版本 / 原始資料連結", "記錄 / 核准"]
        for ci, h_txt in enumerate(hdr_txts_1):
            hc = tbl1.cell(0, ci)
            hc.fill.solid()
            hc.fill.fore_color.rgb = RGBColor(*NAVY)
            _ppt_set_cell_border(hc, border_color="000000", border_width="9525")
            _ppt_set_cell_text(hc, h_txt, font_size=10.3, bold=True, color=(255, 255, 255), align=PP_ALIGN.LEFT)
            hc.margin_left = Inches(0.08)

        if not ev_chunk:
            tbl1.rows[1].height = Inches(row_h_1)
            for ci in range(5):
                ec1 = tbl1.cell(1, ci)
                ec1.fill.solid()
                ec1.fill.fore_color.rgb = RGBColor(255, 255, 255)
                _ppt_set_cell_border(ec1, border_color="000000", border_width="9525")
            tbl1.cell(1, 0).merge(tbl1.cell(1, 4))
            _ppt_set_cell_text(
                tbl1.cell(1, 0),
                "此晶圓目前尚無過關 Wafer Check、SPC 量測數據、Issue 或 Rework 紀錄",
                font_size=9.5,
                bold=False,
                color=GRAY_HINT,
                align=PP_ALIGN.CENTER,
            )
        else:
            for r_idx, ev in enumerate(ev_chunk, start=1):
                tbl1.rows[r_idx].height = Inches(row_h_1)
                row_bg = (255, 255, 255) if (r_idx % 2 == 1) else ZEBRA_BG
                for ci in range(5):
                    dc_b = tbl1.cell(r_idx, ci)
                    dc_b.fill.solid()
                    dc_b.fill.fore_color.rgb = RGBColor(*row_bg)
                    _ppt_set_cell_border(dc_b, border_color="000000", border_width="9525")

                ev_kind = ev.get("kind", "MEAS")

                # Col 0: 日期 / 時間
                _ppt_set_cell_text(tbl1.cell(r_idx, 0), ev["col_time"], font_size=f_cell, bold=True, color=NAVY, align=PP_ALIGN.LEFT)
                tbl1.cell(r_idx, 0).margin_left = Inches(0.08)

                # Col 1: 關聯 ID (`Step__ Measurement` / `ISS & ACT` / `DACT-XX-01` / `Step__ Rework`)
                if ev_kind in ("ISSUE", "DACT"):
                    id_col_rgb = RED_ACC
                    id_bold = True
                elif ev_kind == "REWORK":
                    id_col_rgb = ORANGE_RW
                    id_bold = True
                else:
                    id_col_rgb = DARK
                    id_bold = False
                _ppt_set_cell_text(
                    tbl1.cell(r_idx, 1),
                    ev["col_id"],
                    font_size=f_cell,
                    bold=id_bold,
                    color=id_col_rgb,
                    align=PP_ALIGN.LEFT,
                )
                tbl1.cell(r_idx, 1).margin_left = Inches(0.08)

                # Col 2: 事件 / 原值 → 新值
                if ev.get("is_fail_event"):
                    ev_col_rgb = RED_ACC if ev_kind != "REWORK" else ORANGE_RW
                elif ev_kind == "REWORK":
                    ev_col_rgb = ORANGE_RW
                else:
                    ev_col_rgb = DARK
                _ppt_set_cell_text(
                    tbl1.cell(r_idx, 2),
                    ev["col_event"],
                    font_size=f_cell,
                    bold=(bool(ev.get("is_fail_event")) or ev_kind == "REWORK"),
                    color=ev_col_rgb,
                    align=PP_ALIGN.LEFT,
                )
                tbl1.cell(r_idx, 2).margin_left = Inches(0.08)

                # Col 3: 證據 ID / 版本 / 原始資料連結（支援雙行：第 1 行數據或 EVD ID、第 2 行量測項目&Criteria 或連結）
                if ev.get("evd_mode") == "two_line":
                    if ev_kind == "ISSUE":
                        l1_rgb = NAVY
                        l1_b = True
                        l2_rgb = LINK_BLUE if ev.get("evd_url") else DARK
                    elif ev_kind == "REWORK":
                        l1_rgb = DARK
                        l1_b = True
                        l2_rgb = SLATE_SUB
                    else:
                        l1_rgb = RED_ACC if ev.get("is_fail_event") else NAVY
                        l1_b = True
                        l2_rgb = SLATE_SUB
                    _set_two_line_styled_cell(
                        tbl1.cell(r_idx, 3),
                        line1_txt=ev.get("evd_line1", ""),
                        line1_rgb=l1_rgb,
                        line1_bold=l1_b,
                        line2_txt=ev.get("evd_line2", ""),
                        line2_rgb=l2_rgb,
                        line2_bold=False,
                        font_size=max(8.8, f_cell - 0.1),
                        hyperlink_line2=ev.get("evd_url", ""),
                    )
                elif ev.get("evd_mode") == "prefix_link":
                    _set_prefix_and_link_cell(
                        tbl1.cell(r_idx, 3),
                        prefix_txt=ev.get("evd_prefix", ""),
                        main_txt=ev.get("evd_text", ""),
                        prefix_rgb=NAVY,
                        main_rgb=(LINK_BLUE if ev.get("evd_url") else DARK),
                        prefix_bold=True,
                        font_size=max(8.7, f_cell - 0.2),
                        hyperlink_url=ev.get("evd_url", ""),
                    )
                else:
                    evd_fg = GRAY_HINT if ev.get("evd_is_muted") else DARK
                    _set_prefix_and_link_cell(
                        tbl1.cell(r_idx, 3),
                        prefix_txt="",
                        main_txt=ev.get("evd_text", ""),
                        prefix_rgb=NAVY,
                        main_rgb=evd_fg,
                        prefix_bold=False,
                        font_size=max(8.7, f_cell - 0.2),
                        hyperlink_url="",
                    )

                # Col 4: 記錄 / 核准（統一標示該站點 Stage Owner）
                appr_rgb = (
                    RED_ACC
                    if (ev.get("is_fail_event") and ev_kind != "REWORK")
                    else (ORANGE_RW if ev_kind == "REWORK" else SLATE_SUB)
                )
                _set_two_line_styled_cell(
                    tbl1.cell(r_idx, 4),
                    line1_txt=ev["owner_line"],
                    line1_rgb=DARK,
                    line1_bold=False,
                    line2_txt=ev["appr_line"],
                    line2_rgb=appr_rgb,
                    line2_bold=False,
                    font_size=max(8.7, f_cell - 0.2),
                )

def _classify_wafer_state_cat_fast(grp_df, fco_col):
    """快速分類單片 Wafer 目前所屬狀態：'WIP' (在製中) / 'SHIPPED' (已出貨) / 'BANK' (Bank中) / 'SCRAPPED' (已報廢)"""
    if grp_df is None or grp_df.empty or fco_col not in grp_df.columns:
        return "WIP"
    fco_vals = [str(v or "").strip().upper() for v in grp_df[fco_col].tolist()]
    if "SCRP" in fco_vals:
        return "SCRAPPED"
    for fv in fco_vals:
        if fv in ("", "NAN", "INPR", "HOLD", "BANK"):
            return "BANK" if fv == "BANK" else "WIP"
    return "SHIPPED"

PPTX_P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
PPTX_SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"

def _format_shuttle_lot_section_name(shuttle_str, wid_str, grp_df=None):
    """組裝工程履歷專用 PowerPoint 分節名稱：`Shuttle/Lot`（如 `T18-C14B/Lot7`）"""
    sh_clean = str(shuttle_str or "").strip() or "未命名Shuttle"
    lot_clean = extract_lot_id_tag(wid_str)
    if not lot_clean and grp_df is not None and not grp_df.empty:
        prod_c = next((c for c in grp_df.columns if "product type" in str(c).lower()), None)
        if prod_c:
            lot_clean = extract_first_non_empty(grp_df, prod_c)
    lot_clean = str(lot_clean or "").strip()
    if lot_clean and lot_clean.upper() != sh_clean.upper():
        return f"{sh_clean}/{lot_clean}"
    return sh_clean

def _apply_pptx_native_sections(prs, raw_section_groups):
    """
    於 PowerPoint 檔案 (`ppt/presentation.xml`) 寫入原生分節 (`p14:sectionLst`)：
    - 自動將連續相同名稱的分節合併為同一節
    - 開啟 PPT 時左側縮圖窗格即自動呈現可收合之分節標題（如 `T18-C14A` 或 `T18-C14B/Lot7`）
    """
    if not raw_section_groups:
        return
    merged_groups = []
    for sec_nm, sids in raw_section_groups:
        clean_sids = [int(sid) for sid in (sids or []) if sid is not None]
        if not clean_sids:
            continue
        nm_str = str(sec_nm or "").strip() or "Section"
        if merged_groups and merged_groups[-1][0] == nm_str:
            merged_groups[-1][1].extend(clean_sids)
        else:
            merged_groups.append((nm_str, list(clean_sids)))

    if not merged_groups:
        return

    try:
        from lxml import etree
        pres_el = prs._element
        ext_lst = pres_el.find(qn("p:extLst"))
        if ext_lst is None:
            ext_lst = etree.SubElement(pres_el, qn("p:extLst"))
        for old_ext in list(ext_lst.findall(qn("p:ext"))):
            if old_ext.get("uri") == PPTX_SECTION_EXT_URI:
                ext_lst.remove(old_ext)

        ext_el = etree.SubElement(ext_lst, qn("p:ext"))
        ext_el.set("uri", PPTX_SECTION_EXT_URI)

        sec_lst = etree.SubElement(
            ext_el,
            f"{{{PPTX_P14_NS}}}sectionLst",
            nsmap={"p14": PPTX_P14_NS},
        )
        for sec_name, slide_ids in merged_groups:
            sec_el = etree.SubElement(sec_lst, f"{{{PPTX_P14_NS}}}section")
            sec_el.set("name", sec_name)
            sec_el.set("id", "{" + str(uuid.uuid4()).upper() + "}")
            sld_id_lst = etree.SubElement(sec_el, f"{{{PPTX_P14_NS}}}sldIdLst")
            for sid in slide_ids:
                sld_id_el = etree.SubElement(sld_id_lst, f"{{{PPTX_P14_NS}}}sldId")
                sld_id_el.set("id", str(sid))
    except Exception:
        pass

def generate_wafer_integration_or_history_pptx_bytes(
    df_route,
    df_logs=None,
    df_case_db=None,
    ooc_cases_list=None,
    defect_cases_list=None,
    case_db_map=None,
    selected_shuttles=None,
    selected_wafers=None,
    history_wafers=None,
    template_mode="overview",
    upd_date_str="",
    custom_owner="",
):
    """
    產出可編輯 PowerPoint (.pptx) 並自動建立 PowerPoint 原生分節 (Section)：
    - template_mode == 'overview' : 『製程整合進度總覽 | 四大模組』
      依所選團隊 (Shuttle) 匯總並以【Shuttle】名稱建立 PowerPoint 分節（如 `T18-C14A`），
      固定分頁：第 1 頁在製中、第 2 頁已出貨、第 3 頁 Bank 中 Wafer。
    - template_mode == 'history'  : 『工程履歷 | 證據、版本與結案追溯』
      預設涵蓋在製品 (WIP) & 已出貨 (SHIPPED) 之晶圓，依【Shuttle/Lot】建立 PowerPoint 分節（如 `T18-C14B/Lot7`），
      匯出黃光/蝕刻/薄膜後量測、SPC OOC & Defect Issue、以及到站機台 DACT 時間軸，一頁放不完自動分頁。
    - template_mode == 'both'     : 每個團隊先建立【Shuttle】分節產出『製程整合進度總覽』，再建立【Shuttle/Lot】分節產出『工程履歷』。
    """
    prs = Presentation()
    _ppt_apply_default_jhenghei_theme(prs)
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    if not upd_date_str:
        tw_tz_p = datetime.timezone(datetime.timedelta(hours=8))
        upd_date_str = datetime.datetime.now(tw_tz_p).strftime("%Y/%m/%d")

    if df_logs is None:
        df_logs, _ = fetch_route_data_via_csv("wafer_status")
    if df_case_db is None:
        df_case_db, _ = fetch_route_data_via_csv("case_center")

    if ooc_cases_list is None or defect_cases_list is None or case_db_map is None:
        sc_ooc, sc_def, sc_tmap = _scan_route_and_case_db_for_ppt(df_route, df_case_db)
        if ooc_cases_list is None:
            ooc_cases_list = sc_ooc
        if defect_cases_list is None:
            defect_cases_list = sc_def
        if case_db_map is None:
            case_db_map = sc_tmap

    tool_dact_windows = _parse_tool_dact_windows_from_case_df(df_case_db, case_db_map=case_db_map)

    wafer_col = next((c for c in df_route.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
    sh_col = next((c for c in df_route.columns if "shuttle" in str(c).lower()), "Shuttle Name")
    fco_col = next((c for c in df_route.columns if "check out" in str(c).lower()), "Check out Time")

    cases_by_wid = {}
    for c_it in list(defect_cases_list or []) + list(ooc_cases_list or []):
        w_u = str(c_it.get("wafer_id", "")).strip().upper()
        if w_u:
            cases_by_wid.setdefault(w_u, []).append(c_it)
    for w_u in cases_by_wid:
        cases_by_wid[w_u].sort(key=lambda c: _ppt_step_to_int(c.get("step", "1")))

    groups_by_wid = {}
    state_cat_by_wid = {}
    wid_to_shuttle_map = {}
    wafers_by_shuttle = {}
    shuttle_order = []
    if df_route is not None and not df_route.empty and wafer_col in df_route.columns:
        for wid_v, grp_df in df_route.groupby(wafer_col, sort=False):
            ws = str(wid_v).strip()
            if not ws:
                continue
            wu = ws.upper()
            groups_by_wid[wu] = (ws, grp_df)
            state_cat_by_wid[wu] = _classify_wafer_state_cat_fast(grp_df, fco_col)
            sh_s = extract_first_non_empty(grp_df, sh_col) or extract_lot_id_tag(ws) or "未命名Shuttle"
            wid_to_shuttle_map[wu] = sh_s
            if sh_s not in wafers_by_shuttle:
                wafers_by_shuttle[sh_s] = []
                shuttle_order.append(sh_s)
            wafers_by_shuttle[sh_s].append(ws)

    for sh_k in wafers_by_shuttle:
        wafers_by_shuttle[sh_k].sort(key=_wafer_lot_sort_tuple)
    shuttle_order.sort(
        key=lambda sh: min((_wafer_lot_sort_tuple(w) for w in wafers_by_shuttle[sh]), default=(999999, 999999, sh))
    )
    shuttle_rank_map = {sh: idx for idx, sh in enumerate(shuttle_order)}

    pptx_section_groups = []

    # 1. 工程履歷單獨模式 (預設輸出所有『在製品 WIP & 已出貨 SHIPPED』晶圓，並以 `Shuttle/Lot` 建立 PowerPoint 分節)
    if template_mode == "history":
        if selected_wafers is not None:
            raw_hist_targets = [w for w in selected_wafers if str(w).strip().upper() in groups_by_wid]
        else:
            raw_hist_targets = [
                groups_by_wid[wu][0]
                for wu, st_cat in state_cat_by_wid.items()
                if st_cat in ("WIP", "SHIPPED")
            ]

        hist_targets = sorted(
            raw_hist_targets,
            key=lambda w: (
                shuttle_rank_map.get(wid_to_shuttle_map.get(str(w).strip().upper(), ""), 9999),
                _wafer_lot_sort_tuple(w),
            ),
        )

        hist_owner_eff = custom_owner.strip() if str(custom_owner or "").strip() else "明道"
        for target_w in hist_targets:
            tu = str(target_w).strip().upper()
            if tu not in groups_by_wid:
                continue
            canon_wid, w_grp = groups_by_wid[tu]
            w_cases = cases_by_wid.get(tu, [])
            ctx_h = _build_single_wafer_ppt_context(
                canon_wid,
                w_grp,
                w_cases,
                case_db_map=case_db_map,
                df_logs=df_logs,
                df_case_db=df_case_db,
                tool_dact_windows=tool_dact_windows,
            )
            before_cnt = len(prs.slides)
            _draw_wafer_engineering_history_slides(prs, ctx_h, upd_date_str, custom_owner=hist_owner_eff)
            added_sids = [prs.slides[i].slide_id for i in range(before_cnt, len(prs.slides))]
            if added_sids:
                sec_lbl = _format_shuttle_lot_section_name(ctx_h.get("shuttle", ""), canon_wid, grp_df=w_grp)
                pptx_section_groups.append((sec_lbl, added_sids))

    # 2. 製程整合進度總覽 (以 `Shuttle` 分節) 或 兩者皆產生 (`Shuttle` + `Shuttle/Lot` 分節)
    else:
        allowed_w_set = (
            {str(w).strip().upper() for w in selected_wafers if str(w).strip()}
            if selected_wafers is not None
            else None
        )
        if selected_shuttles is not None:
            target_shuttles = [sh for sh in selected_shuttles if sh in wafers_by_shuttle]
        elif allowed_w_set is not None:
            target_shuttles = [
                sh for sh in shuttle_order
                if any(w.upper() in allowed_w_set for w in wafers_by_shuttle.get(sh, []))
            ]
        else:
            target_shuttles = list(shuttle_order)

        hist_filter_set = (
            {str(w).strip().upper() for w in history_wafers if str(w).strip()}
            if history_wafers is not None
            else None
        )
        hist_owner_eff = custom_owner.strip() if str(custom_owner or "").strip() else "明道"

        for sh_name in target_shuttles:
            w_list_in_sh = wafers_by_shuttle.get(sh_name, [])
            if allowed_w_set is not None:
                w_list_in_sh = [w for w in w_list_in_sh if w.upper() in allowed_w_set]
            if not w_list_in_sh:
                continue

            wafer_entries = []
            teams_seen = []
            lots_seen = []
            tot_open_iss = 0
            tot_open_act = 0

            for w_id_item in w_list_in_sh:
                wu = w_id_item.upper()
                if wu not in groups_by_wid:
                    continue
                canon_wid, w_grp = groups_by_wid[wu]
                w_cases = cases_by_wid.get(wu, [])
                ent = _build_wafer_process_units_overview_entry(canon_wid, w_grp, w_cases)
                wafer_entries.append(ent)
                if ent["team"] and ent["team"] != "—" and ent["team"] not in teams_seen:
                    teams_seen.append(ent["team"])
                if ent["lot_tag"] and ent["lot_tag"] != "—" and ent["lot_tag"] not in lots_seen:
                    lots_seen.append(ent["lot_tag"])
                tot_open_iss += ent["open_issue_cnt"]
                tot_open_act += ent["open_action_cnt"]

            if wafer_entries:
                shuttle_ctx = {
                    "shuttle": sh_name,
                    "team": " / ".join(teams_seen) if teams_seen else "—",
                    "lot_ids_str": " / ".join(lots_seen) if lots_seen else "—",
                    "open_issue_cnt": tot_open_iss,
                    "open_action_cnt": tot_open_act,
                    "wafer_entries": wafer_entries,
                }
                before_ov_cnt = len(prs.slides)
                _draw_shuttle_integration_overview_slides(prs, shuttle_ctx, upd_date_str)
                ov_sids = [prs.slides[i].slide_id for i in range(before_ov_cnt, len(prs.slides))]
                if ov_sids:
                    pptx_section_groups.append((sh_name, ov_sids))

            if template_mode == "both":
                for w_id_item in w_list_in_sh:
                    wu = w_id_item.upper()
                    if hist_filter_set is not None:
                        if wu not in hist_filter_set:
                            continue
                    else:
                        if state_cat_by_wid.get(wu) not in ("WIP", "SHIPPED"):
                            continue
                    if wu not in groups_by_wid:
                        continue
                    canon_wid, w_grp = groups_by_wid[wu]
                    w_cases = cases_by_wid.get(wu, [])
                    ctx_h = _build_single_wafer_ppt_context(
                        canon_wid,
                        w_grp,
                        w_cases,
                        case_db_map=case_db_map,
                        df_logs=df_logs,
                        df_case_db=df_case_db,
                        tool_dact_windows=tool_dact_windows,
                    )
                    before_h_cnt = len(prs.slides)
                    _draw_wafer_engineering_history_slides(prs, ctx_h, upd_date_str, custom_owner=hist_owner_eff)
                    h_sids = [prs.slides[i].slide_id for i in range(before_h_cnt, len(prs.slides))]
                    if h_sids:
                        sec_lbl_h = _format_shuttle_lot_section_name(sh_name, canon_wid, grp_df=w_grp)
                        pptx_section_groups.append((sec_lbl_h, h_sids))

    if len(prs.slides) == 0:
        sl_empty = prs.slides.add_slide(prs.slide_layouts[6])
        _add_niar_template_header(
            sl_empty,
            "製程整合進度總覽 | 四大模組",
            [("目前所選條件下無符合之晶圓資料", False, (120, 120, 120))],
        )
    else:
        _apply_pptx_native_sections(prs, pptx_section_groups)

    buf = BytesIO()
    prs.save(buf)
    return buf.getvalue()

@st.dialog("📽️ 產生晶圓整合進度 / 工程履歷簡報 (.pptx)", width="large")
def show_wafer_integration_history_ppt_dialog(
    ooc_cases_list=None,
    defect_cases_list=None,
    case_db_map=None,
    default_search_wid="",
):
    if not HAS_PPTX_GEN:
        st.error("⚠️ 雲端環境尚未安裝 `python-pptx` 套件，請於 `requirements.txt` 加入 `python-pptx` 後重新部署。")
        return

    df_r_dlg, _ = fetch_route_data_via_csv("route_template")
    if df_r_dlg is None or df_r_dlg.empty:
        st.error("目前無法讀取雲端母表資料，請稍後再試。")
        return

    df_l_dlg, _ = fetch_route_data_via_csv("wafer_status")
    df_c_dlg, _ = fetch_route_data_via_csv("case_center")

    if ooc_cases_list is None or defect_cases_list is None or case_db_map is None:
        sc_ooc, sc_def, sc_tmap = _scan_route_and_case_db_for_ppt(df_r_dlg, df_c_dlg)
        if ooc_cases_list is None:
            ooc_cases_list = sc_ooc
        if defect_cases_list is None:
            defect_cases_list = sc_def
        if case_db_map is None:
            case_db_map = sc_tmap

    w_col = next((c for c in df_r_dlg.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
    sh_col = next((c for c in df_r_dlg.columns if "shuttle" in str(c).lower()), "Shuttle Name")
    team_col = next((c for c in df_r_dlg.columns if "customer" in str(c).lower() or "團隊" in str(c)), "Customer")
    fco_col = next((c for c in df_r_dlg.columns if "check out" in str(c).lower()), "Check out Time")

    canon_wid_lookup = {}
    shuttle_meta_map = {}
    wid_to_shuttle = {}
    wid_to_state_cat = {}
    for wid_raw, grp_df in df_r_dlg.groupby(w_col, sort=False):
        ws = str(wid_raw).strip()
        if not ws:
            continue
        wu = ws.upper()
        canon_wid_lookup[wu] = ws
        sh_s = extract_first_non_empty(grp_df, sh_col) or extract_lot_id_tag(ws) or "未命名Shuttle"
        tm_s = extract_first_non_empty(grp_df, team_col)
        lt_s = extract_lot_id_tag(ws)
        st_cat_w = _classify_wafer_state_cat_fast(grp_df, fco_col)
        wid_to_state_cat[wu] = st_cat_w

        info = shuttle_meta_map.setdefault(
            sh_s,
            {"wafers": [], "teams": [], "lots": [], "wip_cnt": 0, "ship_cnt": 0, "bank_cnt": 0, "scrap_cnt": 0},
        )
        info["wafers"].append(ws)
        if tm_s and tm_s not in info["teams"]:
            info["teams"].append(tm_s)
        if lt_s and lt_s not in info["lots"]:
            info["lots"].append(lt_s)
        if st_cat_w == "WIP":
            info["wip_cnt"] += 1
        elif st_cat_w == "SHIPPED":
            info["ship_cnt"] += 1
        elif st_cat_w == "BANK":
            info["bank_cnt"] += 1
        elif st_cat_w == "SCRAPPED":
            info["scrap_cnt"] += 1
        wid_to_shuttle[wu] = sh_s

    if not shuttle_meta_map:
        st.info("目前雲端母表尚無任何晶圓資料可供匯出。")
        return

    for sh_k in shuttle_meta_map:
        shuttle_meta_map[sh_k]["wafers"].sort(key=_wafer_lot_sort_tuple)
    sorted_shuttles = sorted(
        shuttle_meta_map.keys(),
        key=lambda sh: min((_wafer_lot_sort_tuple(w) for w in shuttle_meta_map[sh]["wafers"]), default=(999999, 999999, sh)),
    )
    sh_rank_dlg = {sh: idx for idx, sh in enumerate(sorted_shuttles)}

    def _shuttle_lot_wafer_sort_key(w_name):
        wu = str(w_name).strip().upper()
        return (sh_rank_dlg.get(wid_to_shuttle.get(wu, ""), 9999), _wafer_lot_sort_tuple(w_name))

    # 彙整在製品 (WIP) & 已出貨 (SHIPPED) 及異常案件晶圓清單
    wip_only_wids = sorted(
        [canon_wid_lookup[wu] for wu, sc in wid_to_state_cat.items() if sc == "WIP"],
        key=_shuttle_lot_wafer_sort_key,
    )
    shipped_only_wids = sorted(
        [canon_wid_lookup[wu] for wu, sc in wid_to_state_cat.items() if sc == "SHIPPED"],
        key=_shuttle_lot_wafer_sort_key,
    )
    wip_and_shipped_wids = sorted(
        [canon_wid_lookup[wu] for wu, sc in wid_to_state_cat.items() if sc in ("WIP", "SHIPPED")],
        key=_shuttle_lot_wafer_sort_key,
    )

    def_wid_set = {
        str(c_d.get("wafer_id", "")).strip().upper()
        for c_d in (defect_cases_list or [])
        if str(c_d.get("wafer_id", "")).strip().upper() in canon_wid_lookup
    }
    ooc_wid_set = {
        str(c_o.get("wafer_id", "")).strip().upper()
        for c_o in (ooc_cases_list or [])
        if str(c_o.get("wafer_id", "")).strip().upper() in canon_wid_lookup
    }
    all_case_u_set = def_wid_set | ooc_wid_set
    case_wids = sorted(
        [canon_wid_lookup[wu] for wu in all_case_u_set if wid_to_state_cat.get(wu) in ("WIP", "SHIPPED")]
        or [canon_wid_lookup[wu] for wu in all_case_u_set],
        key=_shuttle_lot_wafer_sort_key,
    )

    top_intro_box = st.container()

    tpl_choice = st.radio(
        "1️⃣ 選擇簡報範本",
        options=[
            "📊 製程整合進度總覽 | 四大模組",
            "📜 工程履歷 | 證據、版本與結案追溯",
            "📑 兩者皆產生（團隊製程整合總覽 + 在製&已出貨工程履歷）",
        ],
        index=0,
        key="cc_wafer_ppt_tpl_radio",
    )
    if tpl_choice.startswith("📊"):
        tpl_mode = "overview"
        file_prefix = "TSRI_製程整合進度總覽"
    elif tpl_choice.startswith("📜"):
        tpl_mode = "history"
        file_prefix = "TSRI_工程履歷"
    else:
        tpl_mode = "both"
        file_prefix = "TSRI_製程整合總覽與工程履歷"

    tw_tz_d = datetime.timezone(datetime.timedelta(hours=8))
    today_d = datetime.datetime.now(tw_tz_d).date()

    # =========================================================================
    # 模式 A：選到『📜 工程履歷 | 證據、版本與結案追溯』
    #         ➔ 預設挑選所有【在製品 (WIP) & 已出貨 (SHIPPED)】晶圓，並以 Shuttle/Lot 分章節
    # =========================================================================
    if tpl_mode == "history":
        with top_intro_box:
            st.markdown(
                "依 **`Shuttle/Lot`** 自動建立 PowerPoint 分節，輸出 **在製品 (WIP) & 已出貨 (Shipped)** 晶圓之工程履歷（單片內容超過一頁時自動分頁）：\n"
                "- **History & Evidence 精選時間軸**（依時間先後排列，數據與量測項目&Criteria分行，Owner 標示為 Stage Owner）：僅列出 **① 進入下一 Section 前 Wafer check**、**② 有 SPC Group 且有量測 Data 站點**、**③ 有 Issue 發生站點 (Defect / SPC OOC / EQP ALM)**、**④ Rework 重工回報**。"
            )

        avail_hist_pool = wip_and_shipped_wids if wip_and_shipped_wids else sorted(canon_wid_lookup.values(), key=_shuttle_lot_wafer_sort_key)
        if not avail_hist_pool:
            st.info("目前系統內尚無任何在製中或已出貨晶圓可供匯出。")
            return

        srch_u = str(default_search_wid or "").strip().upper()
        srch_matched = [w for w in avail_hist_pool if srch_u and srch_u in w.upper()]

        scope_opts = [f"📦 全部在製品 & 已出貨 ({len(wip_and_shipped_wids)} 片)"]
        if wip_only_wids:
            scope_opts.append(f"🟢 僅在製品 WIP ({len(wip_only_wids)} 片)")
        if shipped_only_wids:
            scope_opts.append(f"🚚 僅已出貨 Shipped ({len(shipped_only_wids)} 片)")
        if case_wids:
            scope_opts.append(f"⚠️ 僅含異常案件晶圓 ({len(case_wids)} 片)")
        if srch_matched:
            scope_opts.append(f"🔎 目前搜尋符合晶圓 ({len(srch_matched)} 片)")

        picked_scope = st.radio(
            "2️⃣ 快速篩選工程履歷晶圓範圍",
            options=scope_opts,
            index=0,
            horizontal=True,
            key="cc_wafer_ppt_scope_radio",
        )

        if picked_scope.startswith("🟢"):
            default_w_list = wip_only_wids
        elif picked_scope.startswith("🚚"):
            default_w_list = shipped_only_wids
        elif picked_scope.startswith("⚠️"):
            default_w_list = [w for w in case_wids if w in avail_hist_pool] or case_wids
        elif picked_scope.startswith("🔎"):
            default_w_list = srch_matched
        else:
            default_w_list = avail_hist_pool

        def _fmt_hist_wid_opt(w_nm):
            wu = w_nm.upper()
            sh_lbl = wid_to_shuttle.get(wu, "")
            sc_lbl = "在製中" if wid_to_state_cat.get(wu) == "WIP" else ("已出貨" if wid_to_state_cat.get(wu) == "SHIPPED" else "其他")
            return f"{w_nm} ({sh_lbl}｜{sc_lbl})" if sh_lbl else f"{w_nm} ({sc_lbl})"

        ms_pool = list(dict.fromkeys(avail_hist_pool + default_w_list))
        selected_wids = st.multiselect(
            "確認欲輸出工程履歷之 Wafer ID（可自由增減，簡報將依 Shuttle/Lot 自動分節，超出一頁自動分頁）：",
            options=ms_pool,
            default=default_w_list,
            format_func=_fmt_hist_wid_opt,
            key=f"cc_hist_wafer_ppt_ms_{picked_scope}",
        )

        c_opt1, c_opt2 = st.columns(2)
        with c_opt1:
            picked_upd_date = st.date_input("📅 簡報更新日", value=today_d, key="cc_wafer_ppt_upd_dt")
        with c_opt2:
            custom_owner_in = st.text_input(
                "👤 整合 Owner（工程履歷預設固定為 明道）",
                value="明道",
                placeholder="明道",
                key="cc_wafer_ppt_owner_in",
            )

        if not selected_wids:
            st.warning("請至少選擇 1 片 Wafer ID 以產生工程履歷簡報。")
            return

        pptx_out_bytes = generate_wafer_integration_or_history_pptx_bytes(
            df_r_dlg,
            df_logs=df_l_dlg,
            df_case_db=df_c_dlg,
            ooc_cases_list=ooc_cases_list,
            defect_cases_list=defect_cases_list,
            case_db_map=case_db_map,
            selected_wafers=selected_wids,
            template_mode="history",
            upd_date_str=picked_upd_date.strftime("%Y/%m/%d"),
            custom_owner=custom_owner_in,
        )

        dl_dt_str = picked_upd_date.strftime("%Y%m%d")
        st.download_button(
            label=f"⬇️ 下載 {file_prefix} ({len(selected_wids)} 片在製/已出貨 Wafer .pptx)",
            data=pptx_out_bytes,
            file_name=f"{file_prefix}_{dl_dt_str}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
            use_container_width=True,
            key="cc_wafer_ppt_final_dl_btn",
        )
        return

    # =========================================================================
    # 模式 B：選到『📊 製程整合進度總覽』或『📑 兩者皆產生』➔ 呈現左圖介面，預設挑選有在製中 (WIP) 的型號，並以 Shuttle 分節
    # =========================================================================
    with top_intro_box:
        st.markdown(
            "依指定 **『製程整合進度總覽 | 四大模組』** 格式產出原生可編輯 PowerPoint 簡報：\n"
            "- **固定負責人**：整合 Owner `漢鼎` ｜ 黃光 `[育德]`、蝕刻 `[祐名]`、薄膜 `[博任]`、封裝 `[沛伶]`\n"
            "- **分節與分頁配置**：自動以 **`Shuttle`** 建立 PowerPoint 分節（若同時輸出工程履歷則以 **`Shuttle/Lot`** 分節），各 Shuttle 內依序產生 **第 1 頁：在製中 Wafer**、**第 2 頁：已出貨 Wafer**、**第 3 頁：Bank 中 Wafer**。"
        )

    def _fmt_shuttle_opt(sh_k):
        inf = shuttle_meta_map[sh_k]
        tm_part = f" ｜ {'/'.join(inf['teams'])}" if inf["teams"] else ""
        lt_part = f" ({'/'.join(inf['lots'])})" if inf["lots"] else ""
        stat_segs = [f"在製 {inf['wip_cnt']}", f"出貨 {inf['ship_cnt']}", f"Bank {inf['bank_cnt']}"]
        if inf["scrap_cnt"] > 0:
            stat_segs.append(f"報廢 {inf['scrap_cnt']}")
        return f"{sh_k}{lt_part}{tm_part} — 共 {len(inf['wafers'])} 片 ({' / '.join(stat_segs)})"

    wip_shuttles = [sh for sh in sorted_shuttles if shuttle_meta_map[sh]["wip_cnt"] > 0]
    def_pick_shuttles = wip_shuttles if wip_shuttles else [sorted_shuttles[-1]]

    sh_scope_mode = st.radio(
        "2️⃣ 選擇要輸出的團隊 / 型號 (Shuttle)",
        options=["🎯 指定單一或多個團隊 (Shuttle)", f"🌐 全部團隊 ({len(sorted_shuttles)} 個 Shuttles)"],
        index=0,
        horizontal=True,
        key="cc_wafer_ppt_sh_mode",
    )

    if sh_scope_mode.startswith("🌐"):
        picked_shuttles = list(sorted_shuttles)
    else:
        picked_shuttles = st.multiselect(
            "選擇團隊 / Shuttle（預設自動挑選目前有在製中 Wafer 的型號）：",
            options=sorted_shuttles,
            default=def_pick_shuttles,
            format_func=_fmt_shuttle_opt,
            key="cc_wafer_ppt_sh_ms",
        )

    if not picked_shuttles:
        st.warning("請至少選擇 1 個團隊 (Shuttle) 以產生簡報。")
        return

    avail_wids_in_picked = []
    for sh_k in picked_shuttles:
        avail_wids_in_picked.extend(shuttle_meta_map[sh_k]["wafers"])

    with st.expander(f"🔍 預覽 / 微調所選團隊內涵蓋之 Wafer ID（共 {len(avail_wids_in_picked)} 片，預設全選）", expanded=False):
        selected_wids = st.multiselect(
            "涵蓋 Wafer 清單（包含在製中 / 已出貨 / Bank 中 / 已報廢）：",
            options=avail_wids_in_picked,
            default=avail_wids_in_picked,
            key=f"cc_wafer_ppt_wids_{'_'.join(picked_shuttles)[:48]}",
        )

    if not selected_wids:
        st.warning("請至少保留 1 片 Wafer ID 以產生簡報。")
        return

    hist_wids_for_both = None
    hist_owner_for_both = "明道"
    if tpl_mode == "both":
        picked_u_set = {w.upper() for w in selected_wids}
        wip_ship_in_picked = [w for w in wip_and_shipped_wids if w.upper() in picked_u_set]
        if wip_ship_in_picked:
            hist_wids_for_both = st.multiselect(
                "📜 工程履歷輸出之在製品 & 已出貨 Wafer ID（依 Shuttle/Lot 分節）：",
                options=wip_ship_in_picked,
                default=wip_ship_in_picked,
                key=f"cc_both_hist_wids_{'_'.join(picked_shuttles)[:40]}",
            )
        c_opt1, c_opt2, c_opt3 = st.columns(3)
        with c_opt1:
            picked_upd_date = st.date_input("📅 簡報更新日", value=today_d, key="cc_wafer_ppt_upd_dt")
        with c_opt2:
            st.text_input("👤 整合總覽 Owner（固定）", value=FIXED_INTEGRATION_OWNER, disabled=True, key="cc_wafer_ppt_fixed_owner_disp")
        with c_opt3:
            hist_owner_for_both = st.text_input("👤 工程履歷 Owner", value="明道", key="cc_wafer_ppt_owner_both_in")
    else:
        c_opt1, c_opt2 = st.columns(2)
        with c_opt1:
            picked_upd_date = st.date_input("📅 簡報更新日", value=today_d, key="cc_wafer_ppt_upd_dt")
        with c_opt2:
            st.text_input(
                "👤 整合 Owner（固定為 漢鼎）",
                value=FIXED_INTEGRATION_OWNER,
                disabled=True,
                key="cc_wafer_ppt_fixed_owner_disp",
            )

    pptx_out_bytes = generate_wafer_integration_or_history_pptx_bytes(
        df_r_dlg,
        df_logs=df_l_dlg,
        df_case_db=df_c_dlg,
        ooc_cases_list=ooc_cases_list,
        defect_cases_list=defect_cases_list,
        case_db_map=case_db_map,
        selected_shuttles=picked_shuttles,
        selected_wafers=selected_wids,
        history_wafers=hist_wids_for_both,
        template_mode=tpl_mode,
        upd_date_str=picked_upd_date.strftime("%Y/%m/%d"),
        custom_owner=hist_owner_for_both,
    )

    dl_dt_str = picked_upd_date.strftime("%Y%m%d")
    sh_tag = re.sub(r"[^A-Za-z0-9_-]", "", picked_shuttles[0]) if len(picked_shuttles) == 1 else f"{len(picked_shuttles)}Shuttles"
    st.download_button(
        label=f"⬇️ 下載 {file_prefix} ({len(picked_shuttles)} 個團隊 / 共 {len(selected_wids)} 片 Wafer .pptx)",
        data=pptx_out_bytes,
        file_name=f"{file_prefix}_{sh_tag}_{dl_dt_str}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        type="primary",
        use_container_width=True,
        key="cc_wafer_ppt_final_dl_btn",
    )

def _clean_md_html(raw_html):
    """移除 HTML 多行字串每行前導空白，徹底杜絕 Markdown CommonMark 因縮排 >= 4 空白誤判為程式碼區塊"""
    return "\n".join(ln.lstrip() for ln in str(raw_html).splitlines() if ln.strip())

@optional_fragment
def render_case_center_fragment(
    module_summary_rows,
    tool_detail_map,
    tool_wip_wafers_map,
    case_db_map,
    ooc_cases_list=None,
    defect_cases_list=None,
    abnormal_case_db_map=None,
    route_err_msg="",
    legacy_crpt_cnt=0,
):
    if ooc_cases_list is None:
        ooc_cases_list = []
    if defect_cases_list is None:
        defect_cases_list = []
    if abnormal_case_db_map is None:
        abnormal_case_db_map = {}

    cc_h1, cc_h_flt, cc_h_ppt, cc_h2 = st.columns([2.15, 1.10, 1.15, 0.85], vertical_alignment="center")
    with cc_h1:
        st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.2rem;'>Case Center</div>", unsafe_allow_html=True)
    with cc_h_flt:
        view_mode = st.selectbox(
            "case_center_view_filter",
            options=["機況", "SPC OOC Case", "Defect Case"],
            key="case_center_view_mode",
            label_visibility="collapsed",
        )
    with cc_h_ppt:
        active_srch_hint = (
            st.session_state.get("cc_defect_wid_search_input", "")
            if st.session_state.get("case_center_view_mode") == "Defect Case"
            else (
                st.session_state.get("cc_ooc_wid_search_input", "")
                if st.session_state.get("case_center_view_mode") == "SPC OOC Case"
                else ""
            )
        )
        if st.button("📽️ 生成整合/履歷 PPT", key="cc_top_open_wafer_ppt_dlg_btn", use_container_width=True):
            show_wafer_integration_history_ppt_dialog(
                ooc_cases_list=ooc_cases_list,
                defect_cases_list=defect_cases_list,
                case_db_map=case_db_map,
                default_search_wid=active_srch_hint,
            )
    with cc_h2:
        if st.button("Refresh Data", use_container_width=True, key="case_center_refresh"):
            clear_all_caches_and_overrides()
            st.session_state.case_tool_table_ver += 1
            st.rerun()

    if route_err_msg:
        st.warning(f"⚠️ 目前無法連線讀取雲端母表計算即時 WIP：{route_err_msg}")

    if int(legacy_crpt_cnt or 0) > 0:
        cr_b1, cr_b2, cr_b3 = st.columns([3.8, 1.55, 1.35], vertical_alignment="center")
        with cr_b1:
            st.warning(
                f"🧹 偵測到雲端 `case_center` 分頁內尚有 **`{legacy_crpt_cnt}`** 列舊版結案報告分段編碼 (`::CRPT::`)。"
                " 可一鍵將舊報告自動轉存至 Google Drive 並將試算表分段列全數清除："
            )
        with cr_b2:
            if st.button("☁️ 轉存 Drive 並清除分段列", key="cc_migrate_all_crpt_btn", type="primary", use_container_width=True):
                st.session_state.cc_legacy_crpt_maintenance_action = "migrate_and_clean"
                st.rerun()
        with cr_b3:
            if st.button("🗑️ 直接清除所有分段列", key="cc_purge_all_crpt_btn", use_container_width=True):
                st.session_state.cc_legacy_crpt_maintenance_action = "purge_only"
                st.rerun()

    if (
        st.session_state.case_notepad_open
        and "case_center_save_action" not in st.session_state
        and "abnormal_case_save_action" not in st.session_state
    ):
        st.session_state.case_notepad_open = False
        st.session_state.case_tool_table_ver += 1

    ver_cur = st.session_state.case_tool_table_ver

    # 建立連續整數索引對應表 (避免機台名稱含空白如 "Film Laminator" / "TSV OM" 或底線被 Markdown 吃掉而無法匹配按鈕)
    pill_lookup_map = {}
    pill_seq_idx = 0
    for m_row in module_summary_rows:
        m_nm = str(m_row["Module"])
        t_list = tool_detail_map.get(m_nm, [])
        for offset_p, t_pill in enumerate(m_row.get("_tool_pills", [])):
            t_pill["_p_idx"] = pill_seq_idx
            if offset_p < len(t_list):
                pill_lookup_map[pill_seq_idx] = (m_nm, t_list[offset_p])
            pill_seq_idx += 1

    # 隱藏觸發按鈕池：涵蓋 Module 切換、機台色塊、機況明細列、SPC OOC / Defect Case 列與單頁 Defect Report 匯出按鈕
    clicked_from_pill = None
    clicked_abnormal_case = None
    clicked_report_case = None
    clicked_closure_report_case = None
    try:
        hidden_ctx = st.container(key="cc_hidden_triggers_box")
    except TypeError:
        hidden_ctx = st.container()

    with hidden_ctx:
        for m_idx, m_row in enumerate(module_summary_rows):
            m_nm = str(m_row["Module"])
            if st.button(f"CCMOD-{m_idx}", key=f"cc_hid_mod_{m_idx}"):
                if st.session_state.case_selected_module == m_nm:
                    st.session_state.case_selected_module = ""
                else:
                    st.session_state.case_selected_module = m_nm
                st.session_state.case_tool_table_ver += 1
                ver_cur = st.session_state.case_tool_table_ver

        for p_idx, (m_nm_p, t_it_p) in pill_lookup_map.items():
            if st.button(f"CCPILL-{p_idx}", key=f"cc_hid_pill_{p_idx}_{ver_cur}"):
                if st.session_state.case_selected_module != m_nm_p:
                    st.session_state.case_selected_module = m_nm_p
                    st.session_state.case_tool_table_ver += 1
                    ver_cur = st.session_state.case_tool_table_ver
                clicked_from_pill = (m_nm_p, t_it_p)

        active_mod_for_btns = st.session_state.case_selected_module
        if view_mode == "機況" and active_mod_for_btns:
            for b_idx, t_it_b in enumerate(tool_detail_map.get(active_mod_for_btns, [])):
                if st.button(f"CCTOOL-{b_idx}", key=f"cc_hid_tool_{b_idx}_{ver_cur}"):
                    clicked_from_pill = (active_mod_for_btns, t_it_b)
        elif view_mode == "SPC OOC Case":
            for o_idx, o_case in enumerate(ooc_cases_list):
                if st.button(f"CCOOC-{o_idx}", key=f"cc_hid_ooc_{o_idx}_{ver_cur}"):
                    clicked_abnormal_case = o_case
                if st.button(f"CCRPTOOC-{o_idx}", key=f"cc_hid_rptooc_{o_idx}_{ver_cur}"):
                    clicked_report_case = o_case
                if st.button(f"CCCRPTOOC-{o_idx}", key=f"cc_hid_crptooc_{o_idx}_{ver_cur}"):
                    clicked_closure_report_case = o_case
        elif view_mode == "Defect Case":
            for d_idx, d_case in enumerate(defect_cases_list):
                if st.button(f"CCDEF-{d_idx}", key=f"cc_hid_def_{d_idx}_{ver_cur}"):
                    clicked_abnormal_case = d_case
                if st.button(f"CCRPTDEF-{d_idx}", key=f"cc_hid_rptdef_{d_idx}_{ver_cur}"):
                    clicked_report_case = d_case
                if st.button(f"CCCRPTDEF-{d_idx}", key=f"cc_hid_crptdef_{d_idx}_{ver_cur}"):
                    clicked_closure_report_case = d_case

    st.markdown(
        "<div style='font-size: 16px; font-weight: bold; margin-bottom: 6px;'>"
        "📌 Module 總表 <span style='font-size: 12.5px; font-weight: normal; color: #6c757d;'>"
        "（點擊任一列左側核取方塊或列空白處，下方即自動切換顯示該 Module 所屬機台清單；直接點擊右側機台色塊可快速開啟 NotePad）</span></div>",
        unsafe_allow_html=True,
    )

    sel_mod_curr = st.session_state.case_selected_module

    mod_sum_parts = [
        """
        <style>
        .st-key-cc_hidden_triggers_box,
        div[class*="st-key-cc_hid_mod_"],
        div[class*="st-key-cc_hid_pill_"],
        div[class*="st-key-cc_hid_tool_"],
        div[class*="st-key-cc_hid_ooc_"],
        div[class*="st-key-cc_hid_def_"],
        div[class*="st-key-cc_hid_rptooc_"],
        div[class*="st-key-cc_hid_rptdef_"],
        div[class*="st-key-cc_hid_crptooc_"],
        div[class*="st-key-cc_hid_crptdef_"] {
            position: fixed !important;
            left: -9999px !important;
            top: 0px !important;
            width: 1px !important;
            height: 1px !important;
            min-height: 0px !important;
            overflow: hidden !important;
            opacity: 0 !important;
            margin: 0px !important;
            padding: 0px !important;
            z-index: -1 !important;
        }
        .cc-mod-sum-wrap {
            width: 100%;
            overflow-x: auto;
            border-radius: 8px;
            border: 1px solid #e6eaf1;
            background: #ffffff;
            margin-bottom: 4px;
        }
        table.cc-mod-sum-table {
            width: 100%;
            min-width: 1140px;
            border-collapse: collapse;
            font-family: 'Microsoft JhengHei', 'Segoe UI', sans-serif;
            font-size: 13.5px;
            color: #212529;
        }
        table.cc-mod-sum-table thead th {
            background-color: #f8f9fa;
            color: #6c757d;
            font-weight: 600;
            font-size: 13px;
            padding: 8px 12px;
            border-bottom: 1px solid #e6eaf1;
            border-right: 1px solid #eef0f2;
            text-align: left;
            white-space: nowrap;
        }
        table.cc-mod-sum-table thead th.cc-th-status {
            text-align: center;
            font-size: 16.5px;
            font-weight: 600;
            color: #212529;
            letter-spacing: 0.8px;
            border-right: none;
        }
        table.cc-mod-sum-table tbody tr {
            border-bottom: 1px solid #eef0f2;
            cursor: pointer;
            user-select: none;
            transition: background-color 0.12s ease;
        }
        table.cc-mod-sum-table tbody tr:last-child {
            border-bottom: none;
        }
        table.cc-mod-sum-table tbody tr:hover td:not(.cc-ms-down-td):not(.cc-ms-sel-td) {
            background-color: #f1f7ff;
        }
        table.cc-mod-sum-table tbody td {
            padding: 6px 12px;
            height: 36px;
            vertical-align: middle;
            border-right: 1px solid #eef0f2;
        }
        table.cc-mod-sum-table tbody td:last-child {
            border-right: none;
        }
        .cc-ms-chk {
            width: 16px;
            height: 16px;
            border-radius: 4px;
            border: 1.5px solid #adb5bd;
            background: #ffffff;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            font-size: 11px;
            line-height: 1;
            color: transparent;
            margin: 0 auto;
            cursor: pointer;
            transition: all 0.12s ease;
        }
        table.cc-mod-sum-table tbody tr:hover .cc-ms-chk:not(.checked) {
            border-color: #0d6efd;
        }
        .cc-ms-chk.checked {
            background: #0d6efd;
            border-color: #0d6efd;
            color: #ffffff;
            font-weight: bold;
        }
        .cc-pill-grid {
            display: grid;
            grid-template-columns: repeat(6, minmax(106px, 138px));
            gap: 16px;
            align-items: center;
            justify-content: start;
            padding: 1px 8px;
        }
        .cc-tool-pill {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            height: 24px;
            padding: 0 8px;
            border-radius: 5px;
            border: 1px solid #262626;
            font-family: 'Calibri', 'Segoe UI', 'Microsoft JhengHei', sans-serif;
            font-size: 12.5px;
            font-weight: 700;
            letter-spacing: 0.2px;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            user-select: none;
            cursor: pointer;
            transition: transform 0.1s ease, box-shadow 0.12s ease, filter 0.12s ease;
        }
        .cc-tool-pill:hover {
            transform: translateY(-1px);
            box-shadow: 0 2px 5px rgba(0, 0, 0, 0.2);
            filter: brightness(1.03);
        }
        .cc-pill-up {
            background-color: #92d050;
            color: #ffffff;
            text-shadow: 0 0.5px 1px rgba(0, 0, 0, 0.18);
        }
        .cc-pill-dact {
            background-color: #c00000;
            color: #ffffff;
        }
        .cc-pill-pm {
            background-color: #ffc000;
            color: #212529;
        }
        </style>
        <div class="cc-mod-sum-wrap">
        <table class="cc-mod-sum-table">
            <thead>
                <tr>
                    <th style="width: 38px; text-align: center; padding: 8px 6px;"></th>
                    <th style="width: 86px;">Module</th>
                    <th style="width: 102px;">當站Wafer數</th>
                    <th style="width: 148px;">本週停機</th>
                    <th style="width: 86px; text-align: center;">SPC OOC</th>
                    <th style="width: 96px; text-align: center;">Defect Case</th>
                    <th class="cc-th-status">模組機台狀態</th>
                </tr>
            </thead>
            <tbody>
        """
    ]

    for m_idx, m_row in enumerate(module_summary_rows):
        m_nm = str(m_row["Module"])
        wip_cnt = int(m_row.get("當站Wafer數", 0))
        down_str = str(m_row.get("本週停機", "")).strip()
        ooc_cnt = int(m_row.get("SPC OOC", 0))
        def_cnt = int(m_row.get("Defect Case", 0))
        ooc_details = m_row.get("_ooc_details", [])
        def_details = m_row.get("_defect_details", [])
        is_sel = (m_nm == sel_mod_curr)
        has_active_dact = bool(m_row.get("_has_active_dact", False))

        chk_cls = "cc-ms-chk checked" if is_sel else "cc-ms-chk"
        sel_td_cls = " class='cc-ms-sel-td'" if is_sel else ""
        sel_td_style = "background-color:#e7f1ff; color:#0d6efd; font-weight:bold;" if is_sel else ""

        if has_active_dact and down_str:
            down_td_cls = " class='cc-ms-down-td'"
            down_bg = "#e7f1ff" if is_sel else "#fff5f5"
            down_style = f"background-color:{down_bg}; color:#c92a2a; font-weight:bold;"
        else:
            down_td_cls = sel_td_cls
            down_style = sel_td_style

        if ooc_cnt > 0:
            ooc_td_cls = " class='cc-ms-down-td'"
            ooc_bg = "#e7f1ff" if is_sel else "#fff5f5"
            ooc_style = f"text-align:center; font-variant-numeric:tabular-nums; background-color:{ooc_bg}; color:#c92a2a; font-weight:bold;"
        else:
            ooc_td_cls = sel_td_cls
            ooc_style = f"text-align:center; font-variant-numeric:tabular-nums; {sel_td_style}"

        if def_cnt > 0:
            def_td_cls = " class='cc-ms-down-td'"
            def_bg = "#e7f1ff" if is_sel else "#fff5f5"
            def_style = f"text-align:center; font-variant-numeric:tabular-nums; background-color:{def_bg}; color:#c92a2a; font-weight:bold;"
        else:
            def_td_cls = sel_td_cls
            def_style = f"text-align:center; font-variant-numeric:tabular-nums; {sel_td_style}"

        ooc_tip_attr = f" title='{html_lib.escape('SPC OOC 明細：' + '；'.join(ooc_details))}'" if ooc_details else ""
        def_tip_attr = f" title='{html_lib.escape('Defect Case 明細：' + '；'.join(def_details))}'" if def_details else ""

        pills_html_list = []
        for t_pill in m_row.get("_tool_pills", []):
            p_lbl = t_pill["label"]
            p_state = str(t_pill.get("state", "UP")).upper()
            p_idx = t_pill["_p_idx"]
            p_tname = t_pill.get("tool_name", "")
            p_wip = int(t_pill.get("wip", 0))
            if p_state == "DACT":
                p_cls = "cc-tool-pill cc-pill-dact"
            elif p_state == "PM":
                p_cls = "cc-tool-pill cc-pill-pm"
            else:
                p_cls = "cc-tool-pill cc-pill-up"

            tip_txt = f"[{p_state}] {p_lbl} ({p_tname}) ｜ 當站 WIP: {p_wip} 片（點擊直接開啟機台 NotePad）"
            p_target_key = f"cc_hid_pill_{p_idx}_{ver_cur}"
            p_target_lbl = f"CCPILL-{p_idx}"
            pills_html_list.append(
                f"<span class='{p_cls}' data-cc-target-key='{p_target_key}' data-cc-target-lbl='{p_target_lbl}' "
                f"title='{html_lib.escape(tip_txt)}'>{html_lib.escape(p_lbl)}</span>"
            )

        m_target_key = f"cc_hid_mod_{m_idx}"
        m_target_lbl = f"CCMOD-{m_idx}"
        mod_sum_parts.append(
            f"<tr class='cc-mod-sum-tr' data-cc-target-key='{m_target_key}' data-cc-target-lbl='{m_target_lbl}' "
            f"title='點擊切換至 {html_lib.escape(m_nm)} 機台明細'>"
            f"<td style='text-align:center; padding:6px;'>"
            f"<span class='{chk_cls}'>✓</span></td>"
            f"<td{sel_td_cls} style='{sel_td_style}'>{html_lib.escape(m_nm)}</td>"
            f"<td{sel_td_cls} style='text-align:right; font-variant-numeric:tabular-nums; {sel_td_style}'>{wip_cnt}</td>"
            f"<td{down_td_cls} style='{down_style}'>{html_lib.escape(down_str)}</td>"
            f"<td{ooc_td_cls}{ooc_tip_attr} style='{ooc_style}'>{ooc_cnt}</td>"
            f"<td{def_td_cls}{def_tip_attr} style='{def_style}'>{def_cnt}</td>"
            f"<td><div class='cc-pill-grid'>{''.join(pills_html_list)}</div></td>"
            f"</tr>"
        )

    mod_sum_parts.append("</tbody></table></div>")
    st.markdown(_clean_md_html("".join(mod_sum_parts)), unsafe_allow_html=True)

    active_mod = st.session_state.case_selected_module
    st.markdown("---")

    detail_common_css = """
    <style>
    .cc-detail-wrap {
        width: 100%;
        overflow-x: auto;
        margin-top: 6px;
        border-radius: 8px;
        border: 1px solid #dee2e6;
        background: #ffffff;
    }
    table.cc-detail-table {
        width: 100%;
        min-width: 980px;
        border-collapse: collapse;
        font-family: 'Microsoft JhengHei', sans-serif;
        font-size: 14px;
        color: #212529;
    }
    table.cc-detail-table thead th {
        background-color: #f8f9fa;
        color: #495057;
        font-weight: bold;
        font-size: 13.5px;
        padding: 11px 14px;
        border-bottom: 1px solid #dee2e6;
        border-right: 1px solid #eef0f2;
        text-align: left;
        white-space: nowrap;
    }
    table.cc-detail-table thead th:last-child {
        border-right: none;
    }
    table.cc-detail-table tbody tr {
        border-bottom: 1px solid #dee2e6;
        cursor: pointer;
        transition: background-color 0.12s ease;
    }
    table.cc-detail-table tbody tr:last-child {
        border-bottom: none;
    }
    table.cc-detail-table tbody tr:hover td:not(.cc-shared-td):not(.cc-state-td) {
        background-color: #f1f7ff !important;
    }
    table.cc-detail-table tbody tr.cc-tr-down {
        background-color: #fff8f8;
    }
    table.cc-detail-table tbody tr.cc-tr-down:hover td:not(.cc-shared-td):not(.cc-state-td) {
        background-color: #ffecec !important;
    }
    table.cc-detail-table tbody td {
        padding: 14px 14px;
        height: 150px;
        vertical-align: top;
        border-right: 1px solid #eef0f2;
        line-height: 1.75;
    }
    table.cc-detail-table tbody td.cc-shared-td {
        background-color: #ffffff;
        border-bottom: 1px solid #dee2e6;
    }
    table.cc-detail-table tbody td:last-child {
        border-right: none;
    }
    table.cc-case-wide-table {
        min-width: 1540px;
    }
    .cc-crpt-dl-btn {
        cursor: pointer;
        padding: 6px 10px;
        border-radius: 6px;
        border: 1px solid #198754;
        background-color: #e6f4ea;
        color: #146c43;
        font-family: 'Microsoft JhengHei', sans-serif;
        font-size: 12px;
        font-weight: 700;
        white-space: nowrap;
        display: inline-block;
        text-decoration: none;
        transition: all 0.14s ease;
    }
    .cc-crpt-dl-btn:hover {
        background-color: #198754;
        color: #ffffff;
    }
    .cc-crpt-up-hint {
        cursor: pointer;
        padding: 5px 10px;
        border-radius: 6px;
        border: 1px dashed #adb5bd;
        background-color: #f8f9fa;
        color: #6c757d;
        font-family: 'Microsoft JhengHei', sans-serif;
        font-size: 12px;
        font-weight: 600;
        white-space: nowrap;
        display: inline-block;
        transition: all 0.14s ease;
    }
    .cc-crpt-up-hint:hover {
        border-color: #0d6efd;
        color: #0d6efd;
        background-color: #e7f5ff;
    }
    .cc-td-box {
        min-height: 120px;
        word-break: break-word;
    }
    .cc-rpt-dl-btn {
        cursor: pointer;
        padding: 7px 12px;
        border-radius: 6px;
        border: 1px solid #123552;
        background-color: #123552;
        color: #ffffff;
        font-family: 'Microsoft JhengHei', sans-serif;
        font-size: 12.5px;
        font-weight: 700;
        white-space: nowrap;
        box-shadow: 0 1px 3px rgba(0,0,0,0.12);
        transition: all 0.14s ease;
    }
    .cc-rpt-dl-btn:hover {
        background-color: #0d6efd;
        border-color: #0d6efd;
        transform: translateY(-1px);
        box-shadow: 0 3px 7px rgba(13,110,253,0.25);
    }
    </style>
    """

    case_status_cell_styles = {
        "Open": "background-color:#dc3545; color:#ffffff; font-weight:900; font-size:13.5px; letter-spacing:0.4px;",
        "Close": "background-color:#6c757d; color:#ffffff; font-weight:900; font-size:13.5px; letter-spacing:0.4px;",
    }

    if view_mode == "機況":
        if not active_mod:
            st.info("👆 請勾選上方 Module 總表任一列左側核取方塊（或直接點擊機台色塊），即可於此處展開該模組所屬機台明細。")
        else:
            st.markdown(
                f"<div style='font-size: 17px; font-weight: bold; margin-bottom: 8px;'>"
                f"🛠️ <span style='color: #0d6efd;'>{html_lib.escape(active_mod)}</span> 機台明細與機況紀錄 "
                f"<span style='font-size: 12.5px; font-weight: normal; color: #6c757d;'>"
                f"（直接點擊下方任一機台列，即可彈出 NotePad 視窗更新機況、停機時數、機台紀錄、Others 與 Ctrl+V 貼上截圖）</span></div>",
                unsafe_allow_html=True,
            )

            sub_tools = tool_detail_map.get(active_mod, [])
            if sub_tools:
                table_parts = [
                    detail_common_css,
                    """
                    <div class="cc-detail-wrap">
                    <table class="cc-detail-table">
                        <thead>
                            <tr>
                                <th style="width: 6%; text-align: center;">Module</th>
                                <th style="width: 10%; text-align: center;">Tool ID</th>
                                <th style="width: 13%;">Tool Name</th>
                                <th style="width: 7%; text-align: center;">機況</th>
                                <th style="width: 5%; text-align: center;">WIP</th>
                                <th style="width: 39%;">機台紀錄</th>
                                <th style="width: 20%;">Others</th>
                            </tr>
                        </thead>
                        <tbody>
                    """,
                ]

                state_cell_styles = {
                    "UP": "background-color:#28a745; color:#ffffff; font-weight:900; font-size:14.5px; letter-spacing:0.5px;",
                    "DACT": "background-color:#dc3545; color:#ffffff; font-weight:900; font-size:14.5px; letter-spacing:0.5px;",
                    "PM": "background-color:#ffc107; color:#212529; font-weight:900; font-size:14.5px; letter-spacing:0.5px;",
                }

                idx_t = 0
                total_sub = len(sub_tools)
                while idx_t < total_sub:
                    grp_tid = sub_tools[idx_t]["Tool ID"]
                    grp_end = idx_t + 1
                    while grp_end < total_sub and sub_tools[grp_end]["Tool ID"] == grp_tid:
                        grp_end += 1
                    grp_span = grp_end - idx_t
                    grp_slice = sub_tools[idx_t:grp_end]

                    # 僅當目前機況為 DACT 時才將列背景與文字反紅；若機況已復歸為 UP (僅本週曾有停機紀錄)，維持白底黑字不反紅
                    grp_any_down = any(
                        str(it.get("機況", "UP")).strip().upper() == "DACT"
                        for it in grp_slice
                    )

                    for offset_i, t_item in enumerate(grp_slice):
                        abs_sub_idx = idx_t + offset_i
                        tid_c = t_item["Tool ID"]
                        tname_c = t_item["Tool Name"]
                        wip_c = int(t_item.get("WIP", 0))
                        raw_rec = str(t_item.get("_raw_record", ""))
                        raw_oth = str(t_item.get("_raw_others", ""))
                        row_state = str(t_item.get("機況", "UP")).strip().upper()
                        if row_state not in ("UP", "DACT", "PM"):
                            row_state = "UP"
                        row_had_down = bool(t_item.get("_had_down", False))
                        row_hrs_s = str(t_item.get("_down_hrs", "0"))
                        row_is_down = (row_state == "DACT")

                        tr_cls = "cc-clickable-tr cc-tr-down" if row_is_down else "cc-clickable-tr"
                        row_txt_style = "color:#c92a2a; font-weight:bold;" if row_is_down else "color:#212529;"
                        shared_txt_style = "color:#c92a2a; font-weight:bold;" if grp_any_down else "color:#212529;"
                        shared_bg_style = "background-color:#fff8f8;" if grp_any_down else "background-color:#ffffff;"
                        wip_style = "color:#0d6efd; font-weight:bold; font-size:15px;" if wip_c > 0 else "color:#6c757d;"
                        st_cell_css = state_cell_styles.get(row_state, state_cell_styles["UP"])

                        down_badge_html = ""
                        if row_had_down:
                            if row_is_down:
                                down_badge_html = (
                                    f"<div style='margin-bottom:8px;'>"
                                    f"<span style='background:#ffe3e3; color:#c92a2a; font-weight:bold; "
                                    f"padding:3px 9px; border-radius:4px; font-size:13px; display:inline-block;'>"
                                    f"🔴 本週停機 {html_lib.escape(row_hrs_s)}h"
                                    f"</span></div>"
                                )
                            else:
                                down_badge_html = (
                                    f"<div style='margin-bottom:8px;'>"
                                    f"<span style='background:#f1f3f5; color:#495057; border:1px solid #dee2e6; font-weight:600; "
                                    f"padding:2px 9px; border-radius:4px; font-size:13px; display:inline-block;'>"
                                    f"⏱️ 本週停機 {html_lib.escape(row_hrs_s)}h"
                                    f"</span></div>"
                                )
                        rec_html = down_badge_html + render_case_rich_html(raw_rec)
                        if row_state in ("DACT", "PM") and not raw_rec.strip():
                            rec_html = down_badge_html + "<span style='color:#c92a2a;'>(點擊補充機況與維修/保養進度)</span>"

                        others_html = render_case_rich_html(raw_oth)
                        row_target_key = f"cc_hid_tool_{abs_sub_idx}_{ver_cur}"
                        row_target_lbl = f"CCTOOL-{abs_sub_idx}"
                        span_attr = f" rowspan='{grp_span}'" if grp_span > 1 else ""
                        shared_cls = " class='cc-shared-td'" if grp_span > 1 else ""

                        row_cells = [
                            f"<tr class='{tr_cls}' data-cc-target-key='{row_target_key}' data-cc-btn='{row_target_lbl}' "
                            f"title='點擊此列編輯 {html_lib.escape(tid_c)} ({html_lib.escape(tname_c)}) 機台紀錄'>"
                        ]
                        if offset_i == 0:
                            row_cells.append(
                                f"<td{shared_cls}{span_attr} style='text-align:center; vertical-align:middle; {shared_bg_style} {shared_txt_style}'>{html_lib.escape(active_mod)}</td>"
                            )
                            row_cells.append(
                                f"<td{shared_cls}{span_attr} style='text-align:center; font-weight:bold; vertical-align:middle; {shared_bg_style} {shared_txt_style}'>{html_lib.escape(tid_c)}</td>"
                            )

                        row_cells.append(f"<td style='vertical-align:middle; {row_txt_style}'>{html_lib.escape(tname_c)}</td>")
                        row_cells.append(
                            f"<td class='cc-state-td' style='text-align:center; vertical-align:middle; border-bottom:1px solid #dee2e6; {st_cell_css}'>{html_lib.escape(row_state)}</td>"
                        )

                        if offset_i == 0:
                            row_cells.append(
                                f"<td{shared_cls}{span_attr} style='text-align:center; vertical-align:middle; {shared_bg_style} {wip_style}'>{wip_c}</td>"
                            )

                        row_cells.append(f"<td><div class='cc-td-box'>{rec_html}</div></td>")
                        row_cells.append(f"<td><div class='cc-td-box'>{others_html}</div></td>")
                        row_cells.append("</tr>")
                        table_parts.append("".join(row_cells))

                    idx_t = grp_end

                table_parts.append("</tbody></table></div>")
                st.markdown(_clean_md_html("".join(table_parts)), unsafe_allow_html=True)

    elif view_mode == "SPC OOC Case":
        mod_scope_lbl = f"<span style='color:#0d6efd;'>{html_lib.escape(active_mod)}</span>" if active_mod else "<span style='color:#0d6efd;'>全部模組 (All Modules)</span>"
        ooc_h1, ooc_h_srch = st.columns([5.60, 1.55], vertical_alignment="center")
        with ooc_h1:
            st.markdown(
                f"<div style='font-size: 17px; font-weight: bold; padding-bottom: 2px;'>"
                f"📉 {mod_scope_lbl} — SPC OOC Case 追蹤明細 "
                f"<span style='font-size: 12.5px; font-weight: normal; color: #6c757d;'>"
                f"（點擊列可編輯立案時間、Status、Feedback 與結案報告）</span></div>",
                unsafe_allow_html=True,
            )
        with ooc_h_srch:
            ooc_wid_q_raw = st.text_input(
                "ooc_case_wid_search",
                placeholder="🔎 輸入搜尋 Wafer ID...",
                key="cc_ooc_wid_search_input",
                label_visibility="collapsed",
            )
        ooc_wid_q = str(ooc_wid_q_raw or "").strip().upper()
        vis_ooc_pairs = [
            (orig_i, c)
            for orig_i, c in enumerate(ooc_cases_list)
            if (not active_mod or c["Module"] == active_mod)
            and (not ooc_wid_q or ooc_wid_q in str(c.get("wafer_id", "")).strip().upper())
        ]
        if not vis_ooc_pairs:
            if ooc_wid_q:
                other_mod_hits_o = [
                    c for c in ooc_cases_list
                    if ooc_wid_q in str(c.get("wafer_id", "")).strip().upper()
                ]
                if active_mod and other_mod_hits_o:
                    st.info(
                        f"🔎 目前 **{active_mod}** 模組查無 Wafer ID 包含「`{ooc_wid_q_raw.strip()}`」的 SPC OOC Case。"
                        f"（💡 其他模組共有 {len(other_mod_hits_o)} 件符合，再次點擊上方 Module 總表 `{active_mod}` 取消勾選即可檢視全部模組）"
                    )
                else:
                    st.info(f"🔎 查無 Wafer ID 包含「`{ooc_wid_q_raw.strip()}`」的 SPC OOC Case 紀錄。")
            elif active_mod and ooc_cases_list:
                st.info(f"🎉 目前 **{active_mod}** 模組無任何 SPC OOC Case。（💡 其他模組共有 {len(ooc_cases_list)} 件，可點擊上方 Module 總表切換模組，或再次點擊 `{active_mod}` 取消勾選以檢視全部模組案件）")
            else:
                st.success("🎉 目前無任何 SPC OOC Case 紀錄。")
        else:
            ooc_parts = [
                detail_common_css,
                """
                <div class="cc-detail-wrap">
                <table class="cc-detail-table cc-case-wide-table">
                    <thead>
                        <tr>
                            <th style="width: 6%; text-align: center;">Issue ID</th>
                            <th style="width: 6.5%; text-align: center;">Wafer ID</th>
                            <th style="width: 6.5%; text-align: center;">立案時間</th>
                            <th style="width: 4.5%; text-align: center;">Module</th>
                            <th style="width: 8%;">製程Section</th>
                            <th style="width: 9%;">製程步驟</th>
                            <th style="width: 5.5%; text-align: center;">Tool ID</th>
                            <th style="width: 6.5%;">Tool Name</th>
                            <th style="width: 5.5%; text-align: center;">Status</th>
                            <th style="width: 9.5%;">SPC Group</th>
                            <th style="width: 11.5%;">Feedback</th>
                            <th style="width: 10%;">SPC Chart</th>
                            <th style="width: 5.5%; text-align: center;">Defect Report</th>
                            <th style="width: 5.5%; text-align: center;">結案報告</th>
                        </tr>
                    </thead>
                    <tbody>
                """,
            ]
            for o_idx, oc in vis_ooc_pairs:
                c_iss = oc.get("issue_id", "")
                c_mod = oc["Module"]
                c_psec = oc.get("proc_section", "")
                c_pstep = oc.get("proc_step", "")
                c_pdesc = oc.get("proc_step_desc", "")
                c_tid = oc["Tool ID"]
                c_tname = oc["Tool Name"]
                c_st = normalize_case_track_status(oc.get("Status", "Open"))
                c_grp = oc.get("spc_group", "")
                c_wid = oc.get("wafer_id", "")
                c_ftime = oc.get("filed_time", "")
                c_step = oc.get("step", "")
                c_desc = oc.get("step_desc", "")
                c_val = oc.get("spc_val", "")
                c_tgt = oc.get("target_str", "")
                c_ucl = oc.get("ucl_str", "")
                c_lcl = oc.get("lcl_str", "")
                raw_fb = str(oc.get("_raw_feedback", "")).strip()
                cr_meta_o = oc.get("closure_meta") or {}

                st_css = case_status_cell_styles.get(c_st, case_status_cell_styles["Open"])
                fb_html = (
                    render_case_rich_html(raw_fb)
                    if raw_fb
                    else "<span style='color:#adb5bd;'>(點擊填寫 Feedback 分析對策 / Ctrl+V 貼圖，並更新 Status 與立案時間)</span>"
                )
                iss_cell_html = (
                    f"<div style='font-weight:900; color:#123552; background:#e7f5ff; border:1px solid #a5d8ff; "
                    f"border-radius:5px; padding:3px 8px; display:inline-block; font-size:12.5px;'>"
                    f"{html_lib.escape(c_iss)}</div>"
                )
                wid_cell_html = (
                    f"<div style='font-size:13px; font-weight:700; color:#212529;'>{html_lib.escape(c_wid)}</div>"
                )
                ftime_cell_html = render_filed_time_cell_html(c_ftime)
                det_sub_html = (
                    f"<div style='font-size:11px; color:#868e96; margin-top:3px;'>量測: S{html_lib.escape(c_step)} {html_lib.escape(c_desc)}</div>"
                    if str(c_pstep) != str(c_step) else ""
                )
                pstep_cell_html = (
                    f"<div style='font-weight:700; color:#212529; font-size:13px;'>Step {html_lib.escape(c_pstep)}</div>"
                    f"<div style='font-size:12px; color:#495057;'>{html_lib.escape(c_pdesc)}</div>"
                    f"{det_sub_html}"
                )
                grp_cell_html = (
                    f"<div style='font-weight:bold; color:#212529; font-size:13.5px; margin-bottom:3px;'>{html_lib.escape(c_grp)}</div>"
                    f"<div style='font-size:12px; color:#495057;'>實測: <b style='color:#c92a2a;'>{html_lib.escape(c_val)}</b></div>"
                    f"<div style='font-size:11.5px; color:#868e96;'>Spec: {html_lib.escape(c_lcl)} ~ {html_lib.escape(c_ucl)} (T:{html_lib.escape(c_tgt)})</div>"
                )
                chart_svg_html = oc.get("_chart_svg", "")
                t_key_ooc = f"cc_hid_ooc_{o_idx}_{ver_cur}"
                t_lbl_ooc = f"CCOOC-{o_idx}"
                rpt_key_ooc = f"cc_hid_rptooc_{o_idx}_{ver_cur}"
                rpt_lbl_ooc = f"CCRPTOOC-{o_idx}"
                rpt_btn_html = (
                    f"<button type='button' class='cc-no-row-open cc-rpt-dl-btn' "
                    f"data-cc-target-key='{rpt_key_ooc}' data-cc-target-lbl='{rpt_lbl_ooc}' "
                    f"title='點擊直接下載 {html_lib.escape(c_iss)} 可編輯單頁 PowerPoint 簡報 (.pptx)'>"
                    f"📥 輸出 PPT</button>"
                )

                cr_mode_o = str(cr_meta_o.get("mode", ""))
                cr_name_o = str(cr_meta_o.get("name") or "結案報告").strip()
                short_cr_o = (cr_name_o[:12] + "..") if len(cr_name_o) > 14 else cr_name_o
                evd_id_o = derive_evd_id_from_issue_id(c_iss, c_mod)
                evd_badge_o = (
                    f"<div style='font-weight:800; color:#0b7285; background:#e3fafc; border:1px solid #99e9f2; "
                    f"border-radius:4px; padding:1px 6px; font-size:11px; display:inline-block; margin-bottom:4px;'>"
                    f"{html_lib.escape(evd_id_o)}</div><br>"
                )
                if cr_mode_o == "url" and str(cr_meta_o.get("url", "")).strip():
                    cr_cell_html = (
                        f"{evd_badge_o}"
                        f"<a class='cc-no-row-open cc-crpt-dl-btn' href='{html_lib.escape(str(cr_meta_o['url']))}' "
                        f"target='_blank' title='點擊於新分頁開啟結案報告 ({html_lib.escape(evd_id_o)})：{html_lib.escape(cr_name_o)}'>🔗 開啟報告</a>"
                        f"<div style='font-size:10.5px; color:#495057; margin-top:3px; word-break:break-all;'>{html_lib.escape(short_cr_o)}</div>"
                    )
                    cr_td_cls = " class='cc-no-row-open'"
                elif cr_mode_o == "chunks":
                    crpt_key_ooc = f"cc_hid_crptooc_{o_idx}_{ver_cur}"
                    crpt_lbl_ooc = f"CCCRPTOOC-{o_idx}"
                    cr_cell_html = (
                        f"{evd_badge_o}"
                        f"<button type='button' class='cc-no-row-open cc-crpt-dl-btn' "
                        f"data-cc-target-key='{crpt_key_ooc}' data-cc-target-lbl='{crpt_lbl_ooc}' "
                        f"title='點擊下載已上傳結案報告 ({html_lib.escape(evd_id_o)})：{html_lib.escape(cr_name_o)}'>📄 下載報告</button>"
                        f"<div style='font-size:10.5px; color:#495057; margin-top:3px; word-break:break-all;' title='點擊列可替換結案報告'>{html_lib.escape(short_cr_o)}</div>"
                    )
                    cr_td_cls = ""
                else:
                    cr_cell_html = "<span class='cc-crpt-up-hint' title='點擊開啟編輯視窗上傳結案報告檔案或貼上連結'>📤 上傳報告</span>"
                    cr_td_cls = ""

                ooc_parts.append(
                    f"<tr class='cc-clickable-tr' data-cc-target-key='{t_key_ooc}' data-cc-btn='{t_lbl_ooc}' "
                    f"title='點擊編輯 {html_lib.escape(c_iss)} ({html_lib.escape(c_wid)} Step {html_lib.escape(c_step)}) 立案時間、Feedback、Status 與結案報告'>"
                    f"<td style='text-align:center; vertical-align:middle;'>{iss_cell_html}</td>"
                    f"<td style='text-align:center; vertical-align:middle;'>{wid_cell_html}</td>"
                    f"<td style='text-align:center; vertical-align:middle;'>{ftime_cell_html}</td>"
                    f"<td style='text-align:center; vertical-align:middle;'>{html_lib.escape(c_mod)}</td>"
                    f"<td style='vertical-align:middle; font-weight:600; color:#123552;'>{html_lib.escape(c_psec)}</td>"
                    f"<td style='vertical-align:middle;'>{pstep_cell_html}</td>"
                    f"<td style='text-align:center; font-weight:bold; vertical-align:middle;'>{html_lib.escape(c_tid)}</td>"
                    f"<td style='vertical-align:middle;'>{html_lib.escape(c_tname)}</td>"
                    f"<td class='cc-state-td' style='text-align:center; vertical-align:middle; border-bottom:1px solid #dee2e6; {st_css}'>{html_lib.escape(c_st)}</td>"
                    f"<td style='vertical-align:middle;'>{grp_cell_html}</td>"
                    f"<td><div class='cc-td-box'>{fb_html}</div></td>"
                    f"<td style='vertical-align:middle; padding:8px;'>{chart_svg_html}</td>"
                    f"<td class='cc-no-row-open' style='text-align:center; vertical-align:middle;'>{rpt_btn_html}</td>"
                    f"<td{cr_td_cls} style='text-align:center; vertical-align:middle;'>{cr_cell_html}</td>"
                    f"</tr>"
                )
            ooc_parts.append("</tbody></table></div>")
            st.markdown(_clean_md_html("".join(ooc_parts)), unsafe_allow_html=True)

    elif view_mode == "Defect Case":
        mod_scope_lbl = f"<span style='color:#0d6efd;'>{html_lib.escape(active_mod)}</span>" if active_mod else "<span style='color:#0d6efd;'>全部模組 (All Modules)</span>"
        dc_h_title, dc_h_search, dc_h_export = st.columns([4.75, 1.45, 1.35], vertical_alignment="center")
        with dc_h_title:
            st.markdown(
                f"<div style='font-size: 17px; font-weight: bold; padding-bottom: 2px;'>"
                f"🔍 {mod_scope_lbl} — Defect Case 追蹤明細 "
                f"<span style='font-size: 12.5px; font-weight: normal; color: #6c757d;'>"
                f"（點擊列可編輯立案時間、Status、Feedback 與結案報告；右側可匯出總表 Excel）</span></div>",
                unsafe_allow_html=True,
            )
        with dc_h_search:
            def_wid_q_raw = st.text_input(
                "defect_case_wid_search",
                placeholder="🔎 輸入搜尋 Wafer ID...",
                key="cc_defect_wid_search_input",
                label_visibility="collapsed",
            )
        with dc_h_export:
            tw_tz_xl = datetime.timezone(datetime.timedelta(hours=8))
            xl_dt_tag = datetime.datetime.now(tw_tz_xl).strftime("%Y%m%d")
            xlsx_total_bytes = generate_total_defect_cases_excel_bytes(defect_cases_list)
            st.download_button(
                label="📊 輸出總 Defect Excel",
                data=xlsx_total_bytes,
                file_name=f"TSRI_Total_Defect_Cases_{xl_dt_tag}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="cc_export_total_defect_xlsx_btn",
                use_container_width=True,
            )

        def_wid_q = str(def_wid_q_raw or "").strip().upper()
        vis_def_pairs = [
            (orig_i, c)
            for orig_i, c in enumerate(defect_cases_list)
            if (not active_mod or c["Module"] == active_mod)
            and (not def_wid_q or def_wid_q in str(c.get("wafer_id", "")).strip().upper())
        ]
        if not vis_def_pairs:
            if def_wid_q:
                other_mod_hits_d = [
                    c for c in defect_cases_list
                    if def_wid_q in str(c.get("wafer_id", "")).strip().upper()
                ]
                if active_mod and other_mod_hits_d:
                    st.info(
                        f"🔎 目前 **{active_mod}** 模組查無 Wafer ID 包含「`{def_wid_q_raw.strip()}`」的 Defect Case。"
                        f"（💡 其他模組共有 {len(other_mod_hits_d)} 件符合，再次點擊上方 Module 總表 `{active_mod}` 取消勾選即可檢視全部模組）"
                    )
                else:
                    st.info(f"🔎 查無 Wafer ID 包含「`{def_wid_q_raw.strip()}`」的 Defect Case 紀錄。")
            elif active_mod and defect_cases_list:
                st.info(f"🎉 目前 **{active_mod}** 模組無任何 Defect Case。（💡 其他模組共有 {len(defect_cases_list)} 件，可點擊上方 Module 總表切換模組，或再次點擊 `{active_mod}` 取消勾選以檢視全部模組案件）")
            else:
                st.success("🎉 目前無任何 Defect Case 紀錄。")
        else:
            def_parts = [
                detail_common_css,
                """
                <div class="cc-detail-wrap">
                <table class="cc-detail-table cc-case-wide-table">
                    <thead>
                        <tr>
                            <th style="width: 6%; text-align: center;">Issue ID</th>
                            <th style="width: 6.5%; text-align: center;">Wafer ID</th>
                            <th style="width: 6.5%; text-align: center;">立案時間</th>
                            <th style="width: 4.5%; text-align: center;">Module</th>
                            <th style="width: 8%;">製程Section</th>
                            <th style="width: 9%;">製程步驟</th>
                            <th style="width: 5.5%; text-align: center;">Tool ID</th>
                            <th style="width: 6.5%;">Tool Name</th>
                            <th style="width: 5.5%; text-align: center;">Status</th>
                            <th style="width: 9.5%;">Defect Type</th>
                            <th style="width: 11.5%;">Feedback</th>
                            <th style="width: 10%; text-align: center;">Defect圖片</th>
                            <th style="width: 5.5%; text-align: center;">Defect Report</th>
                            <th style="width: 5.5%; text-align: center;">結案報告</th>
                        </tr>
                    </thead>
                    <tbody>
                """,
            ]
            for d_idx, dc in vis_def_pairs:
                c_iss = dc.get("issue_id", "")
                c_mod = dc["Module"]
                c_psec = dc.get("proc_section", "")
                c_pstep = dc.get("proc_step", "")
                c_pdesc = dc.get("proc_step_desc", "")
                c_tid = dc["Tool ID"]
                c_tname = dc["Tool Name"]
                c_st = normalize_case_track_status(dc.get("Status", "Open"))
                c_dtype = str(dc.get("Defect Type", "")).strip() or "待分類"
                c_wid = dc.get("wafer_id", "")
                c_ftime = dc.get("filed_time", "")
                c_step = dc.get("step", "")
                c_desc = dc.get("step_desc", "")
                c_def_desc = str(dc.get("defect_desc", "")).strip()
                raw_fb = str(dc.get("_raw_feedback", "")).strip()
                raw_img = str(dc.get("defect_img_url", "")).strip()
                cr_meta_d = dc.get("closure_meta") or {}

                st_css = case_status_cell_styles.get(c_st, case_status_cell_styles["Open"])
                fb_html = (
                    render_case_rich_html(raw_fb)
                    if raw_fb
                    else "<span style='color:#adb5bd;'>(點擊填寫 Feedback 分析對策 / Ctrl+V 貼圖，並修改立案時間、Status 與 Defect Type)</span>"
                )
                iss_cell_html = (
                    f"<div style='font-weight:900; color:#123552; background:#e7f5ff; border:1px solid #a5d8ff; "
                    f"border-radius:5px; padding:3px 8px; display:inline-block; font-size:12.5px;'>"
                    f"{html_lib.escape(c_iss)}</div>"
                )
                wid_cell_html = (
                    f"<div style='font-size:13px; font-weight:700; color:#212529;'>{html_lib.escape(c_wid)}</div>"
                )
                ftime_cell_html = render_filed_time_cell_html(c_ftime)
                sub_i_d = int(dc.get("sub_defect_idx", 1) or 1)
                sub_tot_d = int(dc.get("sub_defect_total", 1) or 1)
                sub_badge_html = (
                    f" <span style='background:#edf2ff; color:#364fc7; border:1px solid #bac8ff; border-radius:4px; "
                    f"padding:0px 5px; font-size:10.5px; font-weight:700;'>同站 {sub_i_d}/{sub_tot_d}</span>"
                    if sub_tot_d > 1 else ""
                )
                if str(c_pstep) != str(c_step):
                    det_sub_html = (
                        f"<div style='font-size:11px; color:#868e96; margin-top:3px;'>"
                        f"檢驗: S{html_lib.escape(c_step)} {html_lib.escape(c_desc)}{sub_badge_html}</div>"
                    )
                elif sub_tot_d > 1:
                    det_sub_html = f"<div style='margin-top:3px;'>{sub_badge_html}</div>"
                else:
                    det_sub_html = ""
                pstep_cell_html = (
                    f"<div style='font-weight:700; color:#212529; font-size:13px;'>Step {html_lib.escape(c_pstep)}</div>"
                    f"<div style='font-size:12px; color:#495057;'>{html_lib.escape(c_pdesc)}</div>"
                    f"{det_sub_html}"
                )
                dd_sub_html = (
                    f"<div style='font-size:12px; color:#212529; margin-top:4px; line-height:1.45;'>"
                    f"📝 {html_lib.escape(c_def_desc)}</div>"
                    if c_def_desc else ""
                )
                dtype_cell_html = (
                    f"<div style='margin-bottom:4px;'><span style='background:#fff3cd; color:#664d03; border:1px solid #ffecb5; "
                    f"font-weight:bold; padding:2px 9px; border-radius:4px; font-size:12.5px; display:inline-block;'>"
                    f"{html_lib.escape(c_dtype)}</span></div>"
                    f"{dd_sub_html}"
                )
                parsed_def_imgs = parse_result_image_urls(raw_img)
                if parsed_def_imgs:
                    thumb_w = 180 if len(parsed_def_imgs) == 1 else 108
                    thumb_h = 132 if len(parsed_def_imgs) == 1 else 90
                    img_cell_html = render_multi_images_gallery_html(
                        raw_img, max_w=thumb_w, max_h=thumb_h, extra_cls="cc-no-row-open"
                    )
                else:
                    img_cell_html = (
                        "<div style='color:#adb5bd; font-size:12px; text-align:center; padding-top:36px;'>"
                        "尚無站點圖片<br><span style='font-size:10.5px;'>(由異常站點 Result 自動帶入)</span></div>"
                    )

                t_key_def = f"cc_hid_def_{d_idx}_{ver_cur}"
                t_lbl_def = f"CCDEF-{d_idx}"
                rpt_key_def = f"cc_hid_rptdef_{d_idx}_{ver_cur}"
                rpt_lbl_def = f"CCRPTDEF-{d_idx}"
                rpt_btn_html = (
                    f"<button type='button' class='cc-no-row-open cc-rpt-dl-btn' "
                    f"data-cc-target-key='{rpt_key_def}' data-cc-target-lbl='{rpt_lbl_def}' "
                    f"title='點擊直接下載 {html_lib.escape(c_iss)} 可編輯單頁 PowerPoint 簡報 (.pptx)'>"
                    f"📥 輸出 PPT</button>"
                )

                cr_mode_d = str(cr_meta_d.get("mode", ""))
                cr_name_d = str(cr_meta_d.get("name") or "結案報告").strip()
                short_cr_d = (cr_name_d[:12] + "..") if len(cr_name_d) > 14 else cr_name_d
                evd_id_d = derive_evd_id_from_issue_id(c_iss, c_mod)
                evd_badge_d = (
                    f"<div style='font-weight:800; color:#0b7285; background:#e3fafc; border:1px solid #99e9f2; "
                    f"border-radius:4px; padding:1px 6px; font-size:11px; display:inline-block; margin-bottom:4px;'>"
                    f"{html_lib.escape(evd_id_d)}</div><br>"
                )
                if cr_mode_d == "url" and str(cr_meta_d.get("url", "")).strip():
                    cr_cell_html = (
                        f"{evd_badge_d}"
                        f"<a class='cc-no-row-open cc-crpt-dl-btn' href='{html_lib.escape(str(cr_meta_d['url']))}' "
                        f"target='_blank' title='點擊於新分頁開啟結案報告 ({html_lib.escape(evd_id_d)})：{html_lib.escape(cr_name_d)}'>🔗 開啟報告</a>"
                        f"<div style='font-size:10.5px; color:#495057; margin-top:3px; word-break:break-all;'>{html_lib.escape(short_cr_d)}</div>"
                    )
                    cr_td_cls = " class='cc-no-row-open'"
                elif cr_mode_d == "chunks":
                    crpt_key_def = f"cc_hid_crptdef_{d_idx}_{ver_cur}"
                    crpt_lbl_def = f"CCCRPTDEF-{d_idx}"
                    cr_cell_html = (
                        f"{evd_badge_d}"
                        f"<button type='button' class='cc-no-row-open cc-crpt-dl-btn' "
                        f"data-cc-target-key='{crpt_key_def}' data-cc-target-lbl='{crpt_lbl_def}' "
                        f"title='點擊下載已上傳結案報告 ({html_lib.escape(evd_id_d)})：{html_lib.escape(cr_name_d)}'>📄 下載報告</button>"
                        f"<div style='font-size:10.5px; color:#495057; margin-top:3px; word-break:break-all;' title='點擊列可替換結案報告'>{html_lib.escape(short_cr_d)}</div>"
                    )
                    cr_td_cls = ""
                else:
                    cr_cell_html = "<span class='cc-crpt-up-hint' title='點擊開啟編輯視窗上傳結案報告檔案或貼上連結'>📤 上傳報告</span>"
                    cr_td_cls = ""

                def_parts.append(
                    f"<tr class='cc-clickable-tr' data-cc-target-key='{t_key_def}' data-cc-btn='{t_lbl_def}' "
                    f"title='點擊編輯 {html_lib.escape(c_iss)} ({html_lib.escape(c_wid)} Step {html_lib.escape(c_step)}) 立案時間、Feedback、Status、Defect Type 與結案報告'>"
                    f"<td style='text-align:center; vertical-align:middle;'>{iss_cell_html}</td>"
                    f"<td style='text-align:center; vertical-align:middle;'>{wid_cell_html}</td>"
                    f"<td style='text-align:center; vertical-align:middle;'>{ftime_cell_html}</td>"
                    f"<td style='text-align:center; vertical-align:middle;'>{html_lib.escape(c_mod)}</td>"
                    f"<td style='vertical-align:middle; font-weight:600; color:#123552;'>{html_lib.escape(c_psec)}</td>"
                    f"<td style='vertical-align:middle;'>{pstep_cell_html}</td>"
                    f"<td style='text-align:center; font-weight:bold; vertical-align:middle;'>{html_lib.escape(c_tid)}</td>"
                    f"<td style='vertical-align:middle;'>{html_lib.escape(c_tname)}</td>"
                    f"<td class='cc-state-td' style='text-align:center; vertical-align:middle; border-bottom:1px solid #dee2e6; {st_css}'>{html_lib.escape(c_st)}</td>"
                    f"<td style='vertical-align:middle;'>{dtype_cell_html}</td>"
                    f"<td><div class='cc-td-box'>{fb_html}</div></td>"
                    f"<td style='vertical-align:middle; text-align:center;'>{img_cell_html}</td>"
                    f"<td class='cc-no-row-open' style='text-align:center; vertical-align:middle;'>{rpt_btn_html}</td>"
                    f"<td{cr_td_cls} style='text-align:center; vertical-align:middle;'>{cr_cell_html}</td>"
                    f"</tr>"
                )
            def_parts.append("</tbody></table></div>")
            st.markdown(_clean_md_html("".join(def_parts)), unsafe_allow_html=True)

    # 雙重保險：於 Case Center 頁籤內同步確保全域點擊代理監聽器已掛載 (height=1 避免瀏覽器忽略 0px iframe)
    components.html(
        """
        <script>
        (function() {
            try {
                const pWin = window.parent;
                const pDoc = pWin.document;

                function triggerCcBtn(targetKey, targetLbl) {
                    if (targetKey) {
                        const directBtn = pDoc.querySelector('.st-key-' + targetKey + ' button');
                        if (directBtn) {
                            directBtn.click();
                            return true;
                        }
                    }
                    if (targetLbl) {
                        const btns = pDoc.querySelectorAll('button');
                        for (const b of btns) {
                            const txt = (b.textContent || b.innerText || '').trim();
                            if (txt === targetLbl) {
                                b.click();
                                return true;
                            }
                        }
                    }
                    return false;
                }

                if (pWin.__ccRowClickHandler) {
                    pDoc.removeEventListener('click', pWin.__ccRowClickHandler, true);
                }
                pWin.__ccRowClickHandler = function(e) {
                    if (!e || !e.target || !e.target.closest) return;
                    const rptBtn = e.target.closest('.cc-rpt-dl-btn[data-cc-target-key], .cc-rpt-dl-btn[data-cc-target-lbl], .cc-crpt-dl-btn[data-cc-target-key], .cc-crpt-dl-btn[data-cc-target-lbl]');
                    if (rptBtn) {
                        e.preventDefault();
                        e.stopPropagation();
                        triggerCcBtn(rptBtn.getAttribute('data-cc-target-key'), rptBtn.getAttribute('data-cc-target-lbl'));
                        return;
                    }
                    if (e.target.closest('.cc-no-row-open')) return;

                    const pill = e.target.closest('.cc-tool-pill[data-cc-target-key], .cc-tool-pill[data-cc-target-lbl]');
                    if (pill) {
                        e.preventDefault();
                        e.stopPropagation();
                        triggerCcBtn(pill.getAttribute('data-cc-target-key'), pill.getAttribute('data-cc-target-lbl'));
                        return;
                    }

                    const modTr = e.target.closest('tr.cc-mod-sum-tr[data-cc-target-key], tr.cc-mod-sum-tr[data-cc-target-lbl]');
                    if (modTr) {
                        e.preventDefault();
                        e.stopPropagation();
                        const chk = modTr.querySelector('.cc-ms-chk');
                        const wasChecked = chk && chk.classList.contains('checked');
                        const tbl = modTr.closest('table.cc-mod-sum-table');
                        if (tbl) {
                            tbl.querySelectorAll('.cc-ms-chk').forEach(el => el.classList.remove('checked'));
                        }
                        if (chk && !wasChecked) {
                            chk.classList.add('checked');
                        }
                        triggerCcBtn(modTr.getAttribute('data-cc-target-key'), modTr.getAttribute('data-cc-target-lbl'));
                        return;
                    }

                    const tr = e.target.closest('tr.cc-clickable-tr');
                    if (tr) {
                        const sel = pWin.getSelection ? pWin.getSelection().toString() : '';
                        if (sel && sel.length > 0) return;
                        triggerCcBtn(tr.getAttribute('data-cc-target-key'), tr.getAttribute('data-cc-btn'));
                    }
                };
                pDoc.addEventListener('click', pWin.__ccRowClickHandler, true);
            } catch (err) {}
        })();
        </script>
        """,
        height=1,
    )

    if clicked_closure_report_case is not None:
        db_k_cr = str(clicked_closure_report_case.get("db_key", "")).upper()
        saved_cr_entry = abnormal_case_db_map.get(db_k_cr, {})
        cr_meta_dl = saved_cr_entry.get("closure_meta") or clicked_closure_report_case.get("closure_meta") or {}
        chunks_dl = saved_cr_entry.get("closure_chunks") or []
        expected_cnt = int(cr_meta_dl.get("count", 0) or 0)
        if not chunks_dl or (expected_cnt > 0 and len(chunks_dl) < expected_cnt):
            st.warning("⚠️ 結案報告檔案仍在同步中或分段資料不完整，請稍候點擊 Refresh Data 再試。")
        else:
            try:
                raw_cr_bytes = decode_crpt_chunks_to_file_bytes(chunks_dl[:expected_cnt] if expected_cnt > 0 else chunks_dl)
                b64_cr = base64.b64encode(raw_cr_bytes).decode("ascii")
                dl_cr_name = str(cr_meta_dl.get("name") or "Closure_Report.pptx").strip()
                dl_cr_mime = str(cr_meta_dl.get("mime") or guess_closure_report_mime(dl_cr_name)).strip()
                dl_cr_nonce = int(time.time() * 1000)
                components.html(
                    f"""
                    <script>
                    (function() {{
                        // nonce: {dl_cr_nonce}
                        try {{
                            const b64 = {json.dumps(b64_cr)};
                            const fileName = {json.dumps(dl_cr_name)};
                            const mimeType = {json.dumps(dl_cr_mime)};
                            const binStr = atob(b64);
                            const len = binStr.length;
                            const bytes = new Uint8Array(len);
                            for (let i = 0; i < len; i++) {{
                                bytes[i] = binStr.charCodeAt(i);
                            }}
                            const blob = new Blob([bytes], {{ type: mimeType }});
                            const targetDoc = (window.parent && window.parent.document) ? window.parent.document : document;
                            const targetWin = (window.parent && window.parent.URL) ? window.parent : window;
                            const url = targetWin.URL.createObjectURL(blob);
                            const a = targetDoc.createElement('a');
                            a.style.display = 'none';
                            a.href = url;
                            a.download = fileName;
                            targetDoc.body.appendChild(a);
                            a.click();
                            setTimeout(() => {{
                                try {{ targetDoc.body.removeChild(a); }} catch (e) {{}}
                                try {{ targetWin.URL.revokeObjectURL(url); }} catch (e) {{}}
                            }}, 1500);
                        }} catch (err) {{
                            console.error('Closure Report download error:', err);
                        }}
                    }})();
                    </script>
                    """,
                    height=1,
                )
                try:
                    st.toast(f"📄 已直接下載結案報告：{dl_cr_name}", icon="✅")
                except Exception:
                    pass
            except Exception as exc_cr:
                st.error(f"⚠️ 結案報告解碼失敗：{exc_cr}")
    elif clicked_report_case is not None:
        if not HAS_PPTX_GEN:
            st.error("⚠️ 雲端環境尚未安裝 `python-pptx` 套件，請在 `requirements.txt` 加入 `python-pptx` 後重新部署。")
        else:
            pptx_bytes_rpt = generate_defect_report_pptx_bytes(clicked_report_case)
            b64_rpt = base64.b64encode(pptx_bytes_rpt).decode("ascii")
            safe_iss = re.sub(r"[^A-Za-z0-9_-]", "_", str(clicked_report_case.get("issue_id", "ISS")))
            safe_wid = re.sub(r"[^A-Za-z0-9_-]", "_", str(clicked_report_case.get("wafer_id", "Wafer")))
            safe_stp = re.sub(r"[^A-Za-z0-9_.-]", "_", str(clicked_report_case.get("step", "0")))
            dl_fname = f"Defect_Report_{safe_iss}_{safe_wid}_S{safe_stp}.pptx"
            dl_nonce = int(time.time() * 1000)
            components.html(
                f"""
                <script>
                (function() {{
                    // nonce: {dl_nonce}
                    try {{
                        const b64 = {json.dumps(b64_rpt)};
                        const fileName = {json.dumps(dl_fname)};
                        const binStr = atob(b64);
                        const len = binStr.length;
                        const bytes = new Uint8Array(len);
                        for (let i = 0; i < len; i++) {{
                            bytes[i] = binStr.charCodeAt(i);
                        }}
                        const blob = new Blob([bytes], {{
                            type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
                        }});
                        const targetDoc = (window.parent && window.parent.document) ? window.parent.document : document;
                        const targetWin = (window.parent && window.parent.URL) ? window.parent : window;
                        const url = targetWin.URL.createObjectURL(blob);
                        const a = targetDoc.createElement('a');
                        a.style.display = 'none';
                        a.href = url;
                        a.download = fileName;
                        targetDoc.body.appendChild(a);
                        a.click();
                        setTimeout(() => {{
                            try {{ targetDoc.body.removeChild(a); }} catch (e) {{}}
                            try {{ targetWin.URL.revokeObjectURL(url); }} catch (e) {{}}
                        }}, 1500);
                    }} catch (err) {{
                        console.error('Defect Report download error:', err);
                    }}
                }})();
                </script>
                """,
                height=1,
            )
            try:
                st.toast(f"📥 已直接下載 {dl_fname}", icon="✅")
            except Exception:
                pass
    elif clicked_from_pill is not None:
        m_open, item_open = clicked_from_pill
        tid_sel = item_open["Tool ID"]
        tname_sel = item_open["Tool Name"]
        dbk_sel = item_open.get("_db_key", get_case_tool_db_key(tid_sel, tname_sel))
        _open_case_notepad_clean(m_open, tid_sel, tname_sel, dbk_sel, tool_wip_wafers_map, case_db_map)
    elif clicked_abnormal_case is not None:
        _open_abnormal_case_dialog_clean(clicked_abnormal_case, abnormal_case_db_map)


# =========================================================================
# 2.9 SPC Viewer 互動式管制圖、5 點平滑熱力 Wafer Map 與 Data Summary 引擎
# =========================================================================
def _tool_numeric_sort_key(t_name):
    s = str(t_name).strip()
    m = re.match(r"^([A-Za-z]+)[-\s]*(\d+)(?:[-\s]*(\d+))?", s)
    if m:
        return (0, m.group(1).upper(), int(m.group(2)), int(m.group(3)) if m.group(3) else 0, s.upper())
    nums = [int(x) for x in re.findall(r"\d+", s)]
    if nums:
        return (1, "", nums[0], nums[1] if len(nums) > 1 else 0, s.upper())
    return (2, s.upper(), 0, 0, s.upper())

@optional_fragment
def render_spc_viewer_fragment(df_route, df_spc):
    group_specs, records_by_group = build_spc_group_specs_and_records(df_route, df_spc)
    sorted_groups = sorted(group_specs.keys(), key=lambda x: x.upper())
    placeholder_opt = "-- 請選擇 SPC Group --"

    sp_h1, sp_h2, sp_h3, sp_h4 = st.columns([2.4, 2.8, 1.6, 1.2], vertical_alignment="bottom")
    with sp_h1:
        st.markdown(
            "<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.35rem;'>TSRI SPC Viewer System</div>",
            unsafe_allow_html=True,
        )
    with sp_h2:
        selected_grp = st.selectbox(
            "SPC Group",
            options=[placeholder_opt] + sorted_groups,
            index=0,
            key="spc_viewer_group_select",
        )

    bias_cfg = get_spc_bias_config(selected_grp)
    has_bias_support = (bias_cfg is not None)
    chart_type_opts = (
        ["Mean Chart", "Range Chart", "Bias Chart", "Bias Range Chart"]
        if has_bias_support
        else ["Mean Chart", "Range Chart"]
    )
    if st.session_state.get("spc_viewer_chart_type_select") not in chart_type_opts:
        st.session_state["spc_viewer_chart_type_select"] = "Mean Chart"

    with sp_h3:
        selected_chart_type = st.selectbox(
            "Chart Type",
            options=chart_type_opts,
            key="spc_viewer_chart_type_select",
        )
    with sp_h4:
        if st.button("Refresh Data", use_container_width=True, key="spc_viewer_refresh"):
            clear_all_caches_and_overrides()
            st.rerun()

    # Default 不顯示圖表與摘要，待使用者選取特定 SPC Group 後才展開
    if selected_grp == placeholder_opt:
        return

    is_range_chart = (selected_chart_type == "Range Chart")
    is_bias_chart = (selected_chart_type == "Bias Chart" and has_bias_support)
    is_bias_range_chart = (selected_chart_type == "Bias Range Chart" and has_bias_support)
    is_any_bias_mode = (is_bias_chart or is_bias_range_chart)

    spec_info = group_specs.get(
        selected_grp,
        {
            "target": None,
            "ucl": None,
            "lcl": None,
            "module": "",
            "tool": "",
            "recipe": "",
            "desc": "",
            "prev_tool": "",
            "prev_recipe": "",
        },
    )

    if is_any_bias_mode:
        raw_records = build_spc_bias_records(records_by_group, selected_grp)
    else:
        raw_records = records_by_group.get(selected_grp, [])

    records = [{k: v for k, v in r.items() if k != "dt_obj"} for r in raw_records]

    bias_meta_obj = None
    if has_bias_support and bias_cfg:
        act_min = (
            records[-1].get("minuend_name")
            if records
            else (_find_matching_spc_group_key(records_by_group, bias_cfg["minuend"]) or bias_cfg["minuend"])
        )
        act_sub = (
            records[-1].get("subtrahend_name")
            if records
            else (_find_matching_spc_group_key(records_by_group, bias_cfg["subtrahend"]) or bias_cfg["subtrahend"])
        )
        bias_meta_obj = {
            "minuend": act_min,
            "subtrahend": act_sub,
            "minuend_short": bias_cfg["minuend_short"],
            "subtrahend_short": bias_cfg["subtrahend_short"],
            "formula_full": f"({act_min}) - ({act_sub})",
            "formula_short": bias_cfg["formula_short"],
        }

    if not records:
        meta_badges = []
        if spec_info.get("prev_tool"):
            meta_badges.append(
                f"<span style='color:#0b7285;'><b>前一站製程機台:</b> {html_lib.escape(spec_info['prev_tool'])}</span>"
            )
        if spec_info.get("prev_recipe"):
            meta_badges.append(
                f"<span style='color:#0b7285;'><b>前一站 Recipe:</b> {html_lib.escape(spec_info['prev_recipe'])}</span>"
            )
        if spec_info.get("module"):
            meta_badges.append(f"<b>Module:</b> {html_lib.escape(spec_info['module'])}")
        if spec_info.get("tool"):
            meta_badges.append(f"<b>Tool:</b> {html_lib.escape(spec_info['tool'])}")
        if spec_info.get("recipe"):
            meta_badges.append(f"<b>Recipe:</b> {html_lib.escape(spec_info['recipe'])}")
        if is_bias_chart and bias_meta_obj:
            meta_badges.append(
                f"<span style='color:#7048e8;'><b>Chart:</b> Bias = {html_lib.escape(bias_meta_obj['formula_full'])}</span>"
            )
        elif is_bias_range_chart and bias_meta_obj:
            meta_badges.append(
                f"<span style='color:#0b7285;'><b>Chart:</b> Bias Range (Max - Min) ｜ Bias = {html_lib.escape(bias_meta_obj['formula_full'])}</span>"
            )
        elif is_range_chart:
            meta_badges.append("<span style='color:#6c757d;'><b>Chart:</b> Range (Max - Min，暫不設定上下限)</span>")
        else:
            if spec_info.get("target") is not None:
                meta_badges.append(f"<span style='color:#198754;'><b>Target:</b> {spec_info['target']:g}</span>")
            if spec_info.get("ucl") is not None:
                meta_badges.append(f"<span style='color:#dc3545;'><b>UCL:</b> {spec_info['ucl']:g}</span>")
            if spec_info.get("lcl") is not None:
                meta_badges.append(f"<span style='color:#dc3545;'><b>LCL:</b> {spec_info['lcl']:g}</span>")
        if meta_badges:
            sep_html = "<span style='color:#ced4da;'>｜</span>"
            st.markdown(
                f"<div style='background:#f8f9fa; border:1px solid #e9ecef; border-radius:6px; padding:8px 14px; "
                f"font-size:13px; color:#495057; margin:4px 0 8px 0; display:flex; gap:14px; row-gap:6px; flex-wrap:wrap; align-items:center;'>"
                f"{sep_html.join(meta_badges)}</div>",
                unsafe_allow_html=True,
            )
        if is_any_bias_mode and bias_meta_obj:
            st.info(
                f"目前尚無同時在 `{bias_meta_obj['minuend']}` 與 `{bias_meta_obj['subtrahend']}` 皆完成量測的 Wafer，因此暫不計算與進點。"
            )
        else:
            st.info(
                f"目前 `SPC Viewer` 工作表中尚無 `{selected_grp}` 的量測資料。"
                f"請於 **Ongoing Wafer** 過站視窗或 **Wafer History ➔ Edit Data** 展開 `SPC 5-Point Measurement` 填寫/補登 5 點數據。"
            )
        return

    clean_spec_json_obj = {
        k: spec_info.get(k)
        for k in ("target", "ucl", "lcl", "module", "tool", "recipe", "desc", "prev_tool", "prev_recipe")
    }
    if is_bias_range_chart:
        chart_mode_str = "bias_range"
    elif is_bias_chart:
        chart_mode_str = "bias"
    elif is_range_chart:
        chart_mode_str = "range"
    else:
        chart_mode_str = "mean"

    payload_json = json.dumps(
        {
            "group": selected_grp,
            "chart_mode": chart_mode_str,
            "bias_meta": bias_meta_obj,
            "specs": clean_spec_json_obj,
            "records": records,
        },
        ensure_ascii=False,
    )

    spc_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8">
    <script src="https://cdn.plot.ly/plotly-2.32.0.min.js"></script>
    <style>
        * {{ box-sizing: border-box; font-family: 'Microsoft JhengHei', sans-serif; }}
        body {{ margin: 0; padding: 2px 2px 24px 2px; background: transparent; color: #212529; }}
        .meta-bar {{
            background: #f8f9fa; border: 1px solid #e9ecef; border-radius: 6px;
            padding: 8px 14px; font-size: 13px; color: #495057; margin: 2px 0 10px 0;
            display: flex; gap: 14px; row-gap: 6px; flex-wrap: wrap; align-items: center;
        }}
        .meta-sep {{ color: #ced4da; user-select: none; }}
        .sub-tab-bar {{
            border-bottom: 1px solid #dee2e6; margin-bottom: 10px; display: flex; gap: 18px; align-items: center;
        }}
        .sub-tab-active {{
            color: #d93025; font-weight: bold; font-size: 13.5px; padding: 6px 4px 8px 4px;
            border-bottom: 2.5px solid #d93025; display: inline-block;
        }}
        .ctrl-bar {{
            display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center;
            padding: 6px 4px; gap: 12px; margin-bottom: 6px;
        }}
        .y-custom-box {{ display: none; gap: 8px; align-items: center; flex-wrap: wrap; margin-left: 10px; }}
        .y-custom-box.show {{ display: inline-flex; }}
        .num-in {{ width: 90px; padding: 4px 7px; border: 1px solid #ced4da; border-radius: 5px; font-size: 13px; }}
        .chart-card {{
            border: 1px solid #e9ecef; border-radius: 6px; background: #ffffff;
            padding: 8px 10px 10px 10px;
        }}
        .wm-header {{
            display: flex; align-items: center; gap: 10px; flex-wrap: wrap;
            margin: 18px 0 8px 0; font-size: 18px; font-weight: bold;
        }}
        .wid-select {{
            font-family: Consolas, monospace; font-size: 15px; font-weight: bold; color: #198754;
            padding: 3px 10px; border: 1px solid #ced4da; border-radius: 5px; background: #f8f9fa; cursor: pointer;
        }}
        .pts-bar {{ display: flex; gap: 10px; margin-bottom: 12px; flex-wrap: wrap; }}
        .mode-pill-active {{
            background: #b02a37; color: #ffffff; font-weight: bold; font-size: 13px;
            padding: 6px 34px; border-radius: 6px; border: 1px solid #b02a37;
        }}
        .mode-pill-muted {{
            background: #f8f9fa; color: #adb5bd; font-size: 13px;
            padding: 6px 34px; border-radius: 6px; border: 1px solid #e9ecef;
        }}
        .bottom-grid {{
            display: grid; grid-template-columns: minmax(340px, 1fr) minmax(360px, 1.15fr);
            gap: 24px; align-items: start; margin-top: 6px; padding-bottom: 14px;
        }}
        @media (max-width: 860px) {{ .bottom-grid {{ grid-template-columns: 1fr; }} }}
        .wm-canvas-wrap {{ display: flex; justify-content: center; align-items: center; gap: 14px; padding: 6px; }}
        table.sum-tbl {{ width: 100%; border-collapse: collapse; font-size: 13.5px; background: #fff; border: 1px solid #dee2e6; }}
        table.sum-tbl th {{
            background: #f8f9fa; color: #6c757d; text-align: left; padding: 9px 14px;
            border-bottom: 1px solid #dee2e6; border-right: 1px solid #eef0f2; font-weight: 600;
        }}
        table.sum-tbl td {{
            padding: 8px 14px; border-bottom: 1px solid #eef0f2; border-right: 1px solid #eef0f2; color: #212529;
        }}
    </style>
    </head>
    <body>
        <div id="dynamic_meta_bar" class="meta-bar"></div>

        <div class="sub-tab-bar">
            <span id="sub_tab_lbl" class="sub-tab-active">📈 SPC Chart &amp; Wafer Map</span>
        </div>

        <div class="ctrl-bar">
            <div style="display:flex; align-items:center; flex-wrap:wrap;">
                <label style="cursor:pointer; font-size:13px; color:#495057; display:inline-flex; align-items:center; gap:6px;">
                    <input type="checkbox" id="chk_y_custom" onchange="toggleYCustom()"> ⚙️ 自訂縱軸範圍與間距
                </label>
                <div id="y_custom_inputs" class="y-custom-box">
                    <span style="font-size:12.5px; color:#495057;">Min:</span>
                    <input type="number" id="y_min_in" class="num-in" step="any" oninput="drawSpcChart()">
                    <span style="font-size:12.5px; color:#495057;">Max:</span>
                    <input type="number" id="y_max_in" class="num-in" step="any" oninput="drawSpcChart()">
                    <span style="font-size:12.5px; color:#495057;">間距:</span>
                    <input type="number" id="y_dtick_in" class="num-in" step="any" oninput="drawSpcChart()">
                </div>
            </div>
            <div style="display:flex; align-items:center; gap:14px; font-size:13px; flex-wrap:wrap;">
                <span style="font-weight:600; color:#495057;">X-axis :</span>
                <label style="cursor:pointer; display:inline-flex; align-items:center; gap:4px;">
                    <input type="radio" name="xaxis_mode" value="wafer" checked onchange="drawSpcChart()"> By Wafer ID
                </label>
                <label style="cursor:pointer; display:inline-flex; align-items:center; gap:4px;">
                    <input type="radio" name="xaxis_mode" value="time" onchange="drawSpcChart()"> By Time
                </label>
                <label style="cursor:pointer; display:inline-flex; align-items:center; gap:4px; color:#0b7285; font-weight:600;">
                    <input type="radio" name="xaxis_mode" value="tool" onchange="drawSpcChart()"> By Tool
                </label>
            </div>
        </div>

        <div class="chart-card">
            <div id="spc_plot_div" style="width:100%; height:365px;"></div>
        </div>

        <div class="wm-header">
            <span>🗺️ Wafer Map — Current Wafer ID :</span>
            <select id="cur_wid_sel" class="wid-select" onchange="selectWaferIdx(parseInt(this.value, 10))"></select>
        </div>
        <div style="font-size:12.5px; color:#495057; margin-bottom:6px;">📍 選擇量測點位圖模式：</div>
        <div class="pts-bar">
            <span class="mode-pill-active">5pts</span>
            <span class="mode-pill-muted">9pts</span>
            <span class="mode-pill-muted">17pts</span>
            <span class="mode-pill-muted">49pts</span>
        </div>

        <div class="bottom-grid">
            <div class="wm-canvas-wrap">
                <canvas id="wafer_canvas" width="330" height="330"></canvas>
                <canvas id="cbar_canvas" width="84" height="330"></canvas>
            </div>
            <div>
                <div id="sum_title" style="font-size:18px; font-weight:bold; margin-bottom:10px;"></div>
                <table class="sum-tbl">
                    <thead><tr><th style="width:44%;">ME Data</th><th>實測數值</th></tr></thead>
                    <tbody id="sum_tbody"></tbody>
                </table>
            </div>
        </div>

    <script>
    const DATA = {payload_json};
    const RECS = DATA.records || [];
    const SPECS = DATA.specs || {{}};
    const BIAS_META = DATA.bias_meta || {{}};
    const IS_RANGE = (DATA.chart_mode === 'range');
    const IS_BIAS_MEAN = (DATA.chart_mode === 'bias');
    const IS_BIAS_RANGE = (DATA.chart_mode === 'bias_range');
    const IS_ANY_BIAS = (IS_BIAS_MEAN || IS_BIAS_RANGE);
    const IS_ANY_RANGE = (IS_RANGE || IS_BIAS_RANGE);
    const NO_LIMITS = (IS_ANY_RANGE || IS_ANY_BIAS);
    const BIAS_FORMULA_FULL = BIAS_META.formula_full || '(CVD2) - (CVD1)';
    const BIAS_FORMULA_SHORT = BIAS_META.formula_short || 'CVD2 - CVD1';
    const BIAS_MIN_NAME = BIAS_META.minuend || 'BSTSV_CVD2';
    const BIAS_SUB_NAME = BIAS_META.subtrahend || 'BSTSV_CVD1';
    const BIAS_MIN_SHORT = BIAS_META.minuend_short || 'CVD2';
    const BIAS_SUB_SHORT = BIAS_META.subtrahend_short || 'CVD1';
    let curIdx = Math.max(0, RECS.length - 1);

    // 切換 Mean Chart / Range Chart / Bias Chart / Bias Range Chart 時自動保留先前點選的 Wafer ID 與 X 軸模式
    try {{
        const savedWid = sessionStorage.getItem('spc_cur_wid_' + DATA.group);
        if (savedWid) {{
            const foundIdx = RECS.findIndex(r => r.wafer_id === savedWid);
            if (foundIdx !== -1) curIdx = foundIdx;
        }}
        const savedXMode = sessionStorage.getItem('spc_xmode_' + DATA.group);
        if (savedXMode && ['wafer', 'time', 'tool'].includes(savedXMode)) {{
            const rad = document.querySelector('input[name="xaxis_mode"][value="' + savedXMode + '"]');
            if (rad) rad.checked = true;
        }}
    }} catch (e) {{}}

    const subTabEl = document.getElementById('sub_tab_lbl');
    if (subTabEl) {{
        if (IS_BIAS_MEAN) {{
            subTabEl.textContent = `📈 SPC Bias Chart (${{BIAS_MIN_NAME}} - ${{BIAS_SUB_NAME}}) & Wafer Map`;
        }} else if (IS_BIAS_RANGE) {{
            subTabEl.textContent = `📈 SPC Bias Range Chart (Bias Max - Min ｜ ${{BIAS_FORMULA_SHORT}}) & Wafer Map`;
        }} else if (IS_RANGE) {{
            subTabEl.textContent = '📈 SPC Range Chart (Max - Min) & Wafer Map';
        }} else {{
            subTabEl.textContent = '📈 SPC Mean Chart & Wafer Map';
        }}
    }}

    const TOOL_PALETTE = [
        '#0d6efd', // 鮮藍
        '#e67700', // 琥珀橘
        '#0ca678', // 翡翠綠
        '#7048e8', // 靛紫
        '#d6336c', // 洋紅
        '#0b7285', // 青藍
        '#5c940d', // 草綠
        '#862e9c'  // 深紫
    ];

    const TPS_COORDS = [
        [0.0,  0.0],
        [0.0,  0.68],
        [-0.68, 0.0],
        [0.0, -0.68],
        [0.68, 0.0]
    ];
    const TPS_MINV = [
        [ 1.0400050756, -0.2600012689, -0.2600012689, -0.2600012689, -0.2600012689],
        [-0.2600012689,  0.2600012689, -0.1300006344,  0.2600012689, -0.1300006344],
        [-0.2600012689, -0.1300006344,  0.2600012689, -0.1300006344,  0.2600012689],
        [-0.2600012689,  0.2600012689, -0.1300006344,  0.2600012689, -0.1300006344],
        [-0.2600012689, -0.1300006344,  0.2600012689, -0.1300006344,  0.2600012689],
        [ 0.6290711010,  0.0927322248,  0.0927322248,  0.0927322248,  0.0927322248],
        [ 0.0,           0.0,          -0.7352941176,  0.0,           0.7352941176],
        [ 0.0,           0.7352941176,  0.0,          -0.7352941176,  0.0         ]
    ];

    function escHtml(s) {{
        return String(s === null || s === undefined ? '' : s)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }}

    function syncFrameHeight() {{
        try {{
            if (window.frameElement) {{
                const h = Math.max(1030, document.documentElement.scrollHeight + 28);
                window.frameElement.style.height = h + 'px';
            }}
        }} catch (e) {{}}
    }}

    function fmtTimeJS(rawStr) {{
        const s = String(rawStr || '').trim();
        if (!s) return '';
        if (/^\d{{4}}\/\d{{2}}\/\d{{2}}\s+\d{{2}}:\d{{2}}$/.test(s)) return s;
        const d = new Date(s);
        if (!isNaN(d.getTime())) {{
            const pad2 = n => String(n).padStart(2, '0');
            return d.getFullYear() + '/' + pad2(d.getMonth() + 1) + '/' + pad2(d.getDate()) + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes());
        }}
        return s;
    }}

    function getRecRange(r) {{
        if (r.range !== undefined && r.range !== null && !isNaN(r.range)) return Number(r.range);
        if (Array.isArray(r.pts) && r.pts.length >= 2) {{
            return Math.round((Math.max(...r.pts) - Math.min(...r.pts)) * 100) / 100;
        }}
        return 0.0;
    }}

    // 動態更新最上方摘要列：前一站製程機台 & 前一站 Recipe 僅顯示「當前點選晶圓」的前一站資訊
    function updateTopMetaBar() {{
        const barEl = document.getElementById('dynamic_meta_bar');
        if (!barEl) return;
        const rec = RECS[curIdx] || {{}};
        const badges = [];

        const pTool = String(rec.prev_tool || '').trim() || '—';
        const pRec = String(rec.prev_recipe || '').trim() || '—';
        badges.push(`<span style="color:#0b7285;"><b>前一站製程機台:</b> ${{escHtml(pTool)}}</span>`);
        badges.push(`<span style="color:#0b7285;"><b>前一站 Recipe:</b> ${{escHtml(pRec)}}</span>`);

        if (SPECS.module) badges.push(`<span><b>Module:</b> ${{escHtml(SPECS.module)}}</span>`);
        if (SPECS.tool) badges.push(`<span><b>Tool:</b> ${{escHtml(SPECS.tool)}}</span>`);
        if (SPECS.recipe) badges.push(`<span><b>Recipe:</b> ${{escHtml(SPECS.recipe)}}</span>`);
        if (IS_BIAS_MEAN) {{
            badges.push(`<span style="color:#7048e8;"><b>Formula:</b> ${{escHtml(BIAS_FORMULA_FULL)}}</span>`);
        }} else if (IS_BIAS_RANGE) {{
            badges.push(`<span style="color:#0b7285;"><b>Chart:</b> Bias Range (Max - Min，暫不設定上下限)</span>`);
            badges.push(`<span style="color:#7048e8;"><b>Bias Formula:</b> ${{escHtml(BIAS_FORMULA_FULL)}}</span>`);
        }} else if (IS_RANGE) {{
            badges.push(`<span style="color:#6c757d;"><b>Chart:</b> Range (Max - Min，暫不設定上下限)</span>`);
        }} else {{
            if (SPECS.target !== null && SPECS.target !== undefined) {{
                badges.push(`<span style="color:#198754;"><b>Target:</b> ${{escHtml(SPECS.target)}}</span>`);
            }}
            if (SPECS.ucl !== null && SPECS.ucl !== undefined) {{
                badges.push(`<span style="color:#dc3545;"><b>UCL:</b> ${{escHtml(SPECS.ucl)}}</span>`);
            }}
            if (SPECS.lcl !== null && SPECS.lcl !== undefined) {{
                badges.push(`<span style="color:#dc3545;"><b>LCL:</b> ${{escHtml(SPECS.lcl)}}</span>`);
            }}
        }}
        barEl.innerHTML = badges.join('<span class="meta-sep">｜</span>');
    }}

    const selEl = document.getElementById('cur_wid_sel');
    RECS.forEach((r, idx) => {{
        r.time_disp = fmtTimeJS(r.time);
        r.range_val = getRecRange(r);
        const opt = document.createElement('option');
        opt.value = String(idx);
        opt.textContent = r.wafer_id;
        if (idx === curIdx) opt.selected = true;
        selEl.appendChild(opt);
    }});

    window.toggleYCustom = function() {{
        const on = document.getElementById('chk_y_custom').checked;
        document.getElementById('y_custom_inputs').classList.toggle('show', on);
        drawSpcChart();
    }};

    window.selectWaferIdx = function(idx) {{
        if (idx < 0 || idx >= RECS.length) return;
        curIdx = idx;
        selEl.value = String(idx);
        try {{
            sessionStorage.setItem('spc_cur_wid_' + DATA.group, RECS[idx].wafer_id);
        }} catch (e) {{}}
        updateTopMetaBar();
        drawSpcChart();
        drawWaferAndSummary();
    }};

    function jetColor(t) {{
        t = Math.max(0.0, Math.min(1.0, t));
        let r, g, b;
        if (t < 0.125) {{
            r = 0.0; g = 0.0; b = 0.5 + 4.0 * t;
        }} else if (t < 0.375) {{
            r = 0.0; g = 4.0 * (t - 0.125); b = 1.0;
        }} else if (t < 0.625) {{
            r = 4.0 * (t - 0.375); g = 1.0; b = 1.0 - 4.0 * (t - 0.375);
        }} else if (t < 0.875) {{
            r = 1.0; g = 1.0 - 4.0 * (t - 0.625); b = 0.0;
        }} else {{
            r = 1.0 - 4.0 * (t - 0.875); g = 0.0; b = 0.0;
        }}
        return [
            Math.round(Math.max(0, Math.min(1, r)) * 255),
            Math.round(Math.max(0, Math.min(1, g)) * 255),
            Math.round(Math.max(0, Math.min(1, b)) * 255)
        ];
    }}

    function fmtNum(v, dec=2) {{
        if (v === null || v === undefined || isNaN(v)) return '—';
        return Number(v).toLocaleString('en-US', {{ minimumFractionDigits: 0, maximumFractionDigits: dec }});
    }}

    function toolSortKey(tName) {{
        const s = String(tName || '').trim();
        if (!s || s === '未標註機台') return 'ZZZZ_' + s;
        const m = s.match(/^([A-Za-z]+)[-\s]*(\d+)/);
        if (m) return m[1].toUpperCase() + '_' + String(m[2]).padStart(6, '0') + '_' + s.toUpperCase();
        return s.toUpperCase();
    }}

    function buildHoverHtml(r, prefixTool) {{
        const head = prefixTool ? `<b>[${{escHtml(prefixTool)}}]</b> ${{escHtml(r.wafer_id)}}` : `Wafer: ${{escHtml(r.wafer_id)}}<br>前站機台: ${{escHtml(r.prev_tool || '—')}}`;
        if (IS_ANY_BIAS) {{
            const minS = r.minuend_short || BIAS_MIN_SHORT;
            const subS = r.subtrahend_short || BIAS_SUB_SHORT;
            const biasBold = IS_BIAS_MEAN ? `<b>${{fmtNum(r.avg, 2)}}</b>` : `${{fmtNum(r.avg, 2)}}`;
            const rngBold = IS_BIAS_RANGE ? `<b>${{fmtNum(r.range_val, 2)}}</b>` : `${{fmtNum(r.range_val, 2)}}`;
            return `${{head}}<br>前站 Recipe: ${{escHtml(r.prev_recipe || '—')}}` +
                   `<br>Bias (${{escHtml(minS)}} - ${{escHtml(subS)}}): ${{biasBold}}` +
                   `<br>Bias Range (Max-Min): ${{rngBold}}` +
                   `<br>${{escHtml(minS)}} Avg: ${{fmtNum(r.minuend_avg, 2)}} ｜ ${{escHtml(subS)}} Avg: ${{fmtNum(r.subtrahend_avg, 2)}}` +
                   `<br>Time: ${{escHtml(r.time_disp || 'N/A')}}`;
        }}
        return `${{head}}<br>前站 Recipe: ${{escHtml(r.prev_recipe || '—')}}` +
               `<br>Mean (Avg): ${{fmtNum(r.avg, 2)}}<br>Range (Max-Min): ${{fmtNum(r.range_val, 2)}}` +
               `<br>Unif: ${{r.unif.toFixed(2)}} %<br>Time: ${{escHtml(r.time_disp || 'N/A')}}`;
    }}

    window.drawSpcChart = function() {{
        if (typeof Plotly === 'undefined') return;
        const modeVal = document.querySelector('input[name="xaxis_mode"]:checked').value;
        try {{
            sessionStorage.setItem('spc_xmode_' + DATA.group, modeVal);
        }} catch (e) {{}}
        const byTime = (modeVal === 'time');
        const byTool = (modeVal === 'tool');

        const yValsAll = RECS.map(r => IS_ANY_RANGE ? r.range_val : r.avg);
        const defaultLineCol = IS_BIAS_MEAN ? '#7048e8' : (IS_ANY_RANGE ? '#0b7285' : '#0000ff');
        const traces = [];
        const shapes = [];
        const annotations = [];
        let xKeys = [];
        let tickTexts = [];

        if (!byTool) {{
            xKeys = RECS.map((_, i) => 'pt_' + i);
            tickTexts = RECS.map(r => byTime ? (r.time_disp || r.wafer_id) : r.wafer_id);
            const sizes = RECS.map((_, i) => (i === curIdx ? 11 : 5.5));
            const colors = RECS.map(r => {{
                if (!NO_LIMITS && ((SPECS.ucl !== null && r.avg > SPECS.ucl) || (SPECS.lcl !== null && r.avg < SPECS.lcl))) {{
                    return '#dc3545';
                }}
                return defaultLineCol;
            }});

            traces.push({{
                x: xKeys,
                y: yValsAll,
                customdata: RECS.map((_, i) => i),
                mode: 'lines+markers',
                name: IS_BIAS_RANGE ? 'Bias Range' : (IS_BIAS_MEAN ? 'Bias' : (IS_RANGE ? 'Range' : 'Mean')),
                line: {{ color: defaultLineCol, width: 2 }},
                marker: {{ size: sizes, color: colors }},
                text: RECS.map(r => buildHoverHtml(r, '')),
                hoverinfo: 'text'
            }});
        }} else {{
            // By Tool 模式：同住在一張 Chart、依前一站製程機台分區排列 (分開顯示)、各機台獨立顏色且折線互不連接 (線不連一起)
            const buckets = {{}};
            RECS.forEach((r, origIdx) => {{
                const tk = String(r.prev_tool || '').trim() || '未標註機台';
                if (!buckets[tk]) buckets[tk] = [];
                buckets[tk].push({{ r: r, origIdx: origIdx }});
            }});

            const sortedToolNames = Object.keys(buckets).sort((a, b) => toolSortKey(a).localeCompare(toolSortKey(b)));
            let slotCursor = 0;

            sortedToolNames.forEach((tName, tIdx) => {{
                const items = buckets[tName];
                const baseColor = TOOL_PALETTE[tIdx % TOOL_PALETTE.length];
                const startSlot = slotCursor;

                const tX = [];
                const tY = [];
                const tCustom = [];
                const tSizes = [];
                const tColors = [];
                const tLines = [];
                const tHover = [];

                items.forEach(it => {{
                    const xk = 'slot_' + slotCursor;
                    const yPlot = IS_ANY_RANGE ? it.r.range_val : it.r.avg;
                    xKeys.push(xk);
                    tickTexts.push(it.r.wafer_id);
                    tX.push(xk);
                    tY.push(yPlot);
                    tCustom.push(it.origIdx);

                    const isSelected = (it.origIdx === curIdx);
                    const isOos = !NO_LIMITS && (
                        (SPECS.ucl !== null && it.r.avg > SPECS.ucl) || (SPECS.lcl !== null && it.r.avg < SPECS.lcl)
                    );
                    tSizes.push(isSelected ? 12 : 6.5);
                    tColors.push(isOos ? '#dc3545' : baseColor);
                    tLines.push(isSelected ? '#111111' : baseColor);
                    tHover.push(buildHoverHtml(it.r, tName));
                    slotCursor += 1;
                }});

                traces.push({{
                    x: tX,
                    y: tY,
                    customdata: tCustom,
                    mode: 'lines+markers',
                    name: tName,
                    line: {{ color: baseColor, width: 2.2 }},
                    marker: {{
                        size: tSizes,
                        color: tColors,
                        line: {{ color: tLines, width: items.map(it => it.origIdx === curIdx ? 2.2 : 0.8) }}
                    }},
                    text: tHover,
                    hoverinfo: 'text'
                }});

                const endSlot = slotCursor - 1;
                const midSlot = (startSlot + endSlot) / 2.0;
                annotations.push({{
                    x: midSlot,
                    y: 1.02,
                    xref: 'x',
                    yref: 'paper',
                    text: `<b>${{escHtml(tName)}}</b> (${{items.length}})`,
                    showarrow: false,
                    font: {{ size: 12, color: baseColor }}
                }});

                if (tIdx < sortedToolNames.length - 1) {{
                    shapes.push({{
                        type: 'line',
                        xref: 'x',
                        yref: 'paper',
                        x0: endSlot + 0.5,
                        x1: endSlot + 0.5,
                        y0: 0,
                        y1: 1,
                        line: {{ color: '#adb5bd', width: 1.4, dash: 'dash' }}
                    }});
                }}
            }});
        }}

        // Range Chart 與 Bias Chart 暫不設定上下限；僅 Mean Chart 繪製 Target / UCL / LCL
        if (!NO_LIMITS) {{
            if (SPECS.ucl !== null) {{
                shapes.push({{ type: 'line', xref: 'paper', x0: 0, x1: 1, y0: SPECS.ucl, y1: SPECS.ucl, line: {{ color: '#ff0000', width: 1.8, dash: 'dot' }} }});
            }}
            if (SPECS.target !== null) {{
                shapes.push({{ type: 'line', xref: 'paper', x0: 0, x1: 1, y0: SPECS.target, y1: SPECS.target, line: {{ color: '#198754', width: 1.6 }} }});
            }}
            if (SPECS.lcl !== null) {{
                shapes.push({{ type: 'line', xref: 'paper', x0: 0, x1: 1, y0: SPECS.lcl, y1: SPECS.lcl, line: {{ color: '#ff0000', width: 1.8, dash: 'dot' }} }});
            }}
        }}

        const yTitleStr = IS_BIAS_MEAN
            ? `Bias (${{BIAS_FORMULA_SHORT}})`
            : (IS_BIAS_RANGE ? 'Bias Range (Max - Min)' : (IS_RANGE ? 'Range (Max - Min)' : '量測值'));

        const yAxisCfg = {{
            title: {{ text: yTitleStr, standoff: 10 }},
            automargin: true,
            gridcolor: '#e9ecef',
            zeroline: IS_BIAS_MEAN,
            zerolinecolor: '#ced4da'
        }};
        if (document.getElementById('chk_y_custom').checked) {{
            const yMin = parseFloat(document.getElementById('y_min_in').value);
            const yMax = parseFloat(document.getElementById('y_max_in').value);
            const yDt = parseFloat(document.getElementById('y_dtick_in').value);
            if (!isNaN(yMin) && !isNaN(yMax) && yMax > yMin) yAxisCfg.range = [yMin, yMax];
            if (!isNaN(yDt) && yDt > 0) yAxisCfg.dtick = yDt;
        }} else {{
            const allRef = NO_LIMITS
                ? yValsAll
                : yValsAll.concat([SPECS.ucl, SPECS.target, SPECS.lcl].filter(v => v !== null && v !== undefined));
            const mn = Math.min(...allRef);
            const mx = Math.max(...allRef);
            const pad = (mx - mn) > 0 ? (mx - mn) * 0.14 : (Math.abs(mx) * 0.15 || 10);
            const lowerBound = (IS_ANY_RANGE && mn >= 0) ? Math.max(0, mn - pad) : (mn - pad);
            yAxisCfg.range = [lowerBound, mx + pad];
        }}

        const plotEl = document.getElementById('spc_plot_div');
        plotEl.style.height = (byTime ? 395 : (byTool ? 380 : 355)) + 'px';

        const xTitleTxt = byTime
            ? '量測時間 (Time)'
            : (byTool ? '晶圓批次 — 依前一站製程機台分區顯示 (By Tool)' : '晶圓批次 (Wafer ID)');

        const layout = {{
            margin: {{ l: 68, r: 28, t: byTool ? 38 : 18, b: byTime ? 138 : 104 }},
            xaxis: {{
                title: {{ text: xTitleTxt, standoff: 22 }},
                tickmode: 'array',
                tickvals: xKeys,
                ticktext: tickTexts,
                tickangle: -40,
                tickfont: {{ size: 11.5 }},
                automargin: true,
                type: 'category',
                categoryorder: 'array',
                categoryarray: xKeys,
                gridcolor: '#f1f3f5'
            }},
            yaxis: yAxisCfg,
            shapes: shapes,
            annotations: annotations,
            showlegend: byTool,
            legend: {{ orientation: 'h', x: 1, xanchor: 'right', y: 1.15, bgcolor: 'rgba(255,255,255,0.85)' }},
            hovermode: 'closest',
            plot_bgcolor: '#ffffff',
            paper_bgcolor: '#ffffff'
        }};

        Plotly.react(plotEl, traces, layout, {{ responsive: true, displaylogo: false }});
        if (!plotEl.__clickBound) {{
            plotEl.__clickBound = true;
            plotEl.on('plotly_click', function(ev) {{
                if (ev && ev.points && ev.points.length > 0) {{
                    const pt = ev.points[0];
                    const origIdx = (pt.customdata !== undefined && pt.customdata !== null) ? pt.customdata : pt.pointNumber;
                    selectWaferIdx(origIdx);
                }}
            }});
        }}
        setTimeout(syncFrameHeight, 60);
    }};

    function fmtCbarTick(tv, span) {{
        const absV = Math.abs(tv);
        if (absV >= 1000) {{
            if (span < 1600) {{
                return Math.round(tv).toLocaleString('en-US');
            }}
            return (Math.round(tv / 100) / 10) + 'k';
        }}
        return String(Math.round(tv * 10) / 10);
    }}

    function drawWaferAndSummary() {{
        const rec = RECS[curIdx];
        if (!rec) return;
        const pts = rec.pts;
        const zMin = Math.min(...pts);
        const zMax = Math.max(...pts);
        const zSpan = (zMax - zMin) > 1e-9 ? (zMax - zMin) : 1.0;

        const cf = new Array(8).fill(0.0);
        for (let r = 0; r < 8; r++) {{
            let s = 0.0;
            for (let c = 0; c < 5; c++) s += TPS_MINV[r][c] * pts[c];
            cf[r] = s;
        }}

        const cv = document.getElementById('wafer_canvas');
        const ctx = cv.getContext('2d');
        const W = cv.width, H = cv.height;
        const cx = W / 2, cy = H / 2, R = 148;
        ctx.clearRect(0, 0, W, H);

        const imgData = ctx.createImageData(W, H);
        const data = imgData.data;
        const flatField = (zMax - zMin) <= 1e-9;

        for (let py = 0; py < H; py++) {{
            const ny = (cy - py) / R;
            for (let px = 0; px < W; px++) {{
                const nx = (px - cx) / R;
                if (nx * nx + ny * ny <= 1.0) {{
                    let norm = 0.5;
                    if (!flatField) {{
                        let zVal = cf[5] + cf[6] * nx + cf[7] * ny;
                        for (let k = 0; k < 5; k++) {{
                            const dx = nx - TPS_COORDS[k][0];
                            const dy = ny - TPS_COORDS[k][1];
                            const d2 = dx * dx + dy * dy;
                            if (d2 > 1e-12) zVal += cf[k] * d2 * Math.log(d2);
                        }}
                        norm = (zVal - zMin) / zSpan;
                    }}
                    const rgb = jetColor(norm);
                    const idx = (py * W + px) * 4;
                    data[idx] = rgb[0];
                    data[idx + 1] = rgb[1];
                    data[idx + 2] = rgb[2];
                    data[idx + 3] = 255;
                }}
            }}
        }}
        ctx.putImageData(imgData, 0, 0);

        ctx.strokeStyle = '#000000';
        ctx.lineWidth = 2.2;
        ctx.beginPath();
        ctx.arc(cx, cy, R, 0, Math.PI * 2);
        ctx.stroke();

        ctx.beginPath();
        ctx.moveTo(cx - 7, cy + R - 1);
        ctx.lineTo(cx, cy + R - 11);
        ctx.lineTo(cx + 7, cy + R - 1);
        ctx.lineWidth = 2.0;
        ctx.stroke();

        // 5 個量測點加上白邊光暈與高對比數值描邊，任何底色下皆清晰可讀
        ctx.font = 'bold 12px sans-serif';
        ctx.textAlign = 'center';
        ctx.lineJoin = 'round';
        for (let k = 0; k < 5; k++) {{
            const px = cx + TPS_COORDS[k][0] * R;
            const py = cy - TPS_COORDS[k][1] * R;

            ctx.fillStyle = 'rgba(255, 255, 255, 0.92)';
            ctx.beginPath();
            ctx.arc(px, py, 4.8, 0, Math.PI * 2);
            ctx.fill();

            ctx.fillStyle = '#111111';
            ctx.beginPath();
            ctx.arc(px, py, 3.2, 0, Math.PI * 2);
            ctx.fill();

            const valLbl = String(Math.round(pts[k] * 100) / 100);
            ctx.strokeStyle = 'rgba(255, 255, 255, 0.95)';
            ctx.lineWidth = 4.0;
            ctx.strokeText(valLbl, px, py - 9);
            ctx.fillStyle = '#111111';
            ctx.fillText(valLbl, px, py - 9);
        }}

        const cb = document.getElementById('cbar_canvas');
        const cbx = cb.getContext('2d');
        cbx.clearRect(0, 0, cb.width, cb.height);
        const barX = 4, barY = 14, barW = 18, barH = 302;
        for (let y = 0; y < barH; y++) {{
            const t = 1.0 - (y / (barH - 1));
            const rgb = jetColor(t);
            cbx.fillStyle = `rgb(${{rgb[0]}},${{rgb[1]}},${{rgb[2]}})`;
            cbx.fillRect(barX, barY + y, barW, 1);
        }}
        cbx.strokeStyle = '#495057';
        cbx.lineWidth = 0.9;
        cbx.strokeRect(barX, barY, barW, barH);
        cbx.fillStyle = '#495057';
        cbx.font = '11px sans-serif';
        cbx.textAlign = 'left';
        const nTicks = 8;
        const rawSpan = Math.abs(zMax - zMin);
        for (let ti = 0; ti <= nTicks; ti++) {{
            const frac = ti / nTicks;
            const ty = barY + (1.0 - frac) * barH;
            const tv = zMin + frac * (zMax - zMin);
            cbx.fillText(fmtCbarTick(tv, rawSpan), barX + barW + 6, ty + 3.5);
        }}

        document.getElementById('sum_title').innerHTML =
            `📊 <code style="background:#f8f9fa;border:1px solid #e9ecef;padding:2px 8px;border-radius:5px;color:#198754;">${{escHtml(rec.wafer_id)}}</code> Data Summary`;
        const ptLabels = ['Pt_1 (Center)', 'Pt_2 (Top)', 'Pt_3 (Left)', 'Pt_4 (Bottom)', 'Pt_5 (Right)'];
        const prevProcStr = (rec.prev_tool && rec.prev_recipe)
            ? (rec.prev_tool + ' ｜ ' + rec.prev_recipe)
            : (rec.prev_tool || rec.prev_recipe || '—');

        let rowsHtml = [];
        if (IS_ANY_BIAS) {{
            const minNm = rec.minuend_name || BIAS_MIN_NAME;
            const subNm = rec.subtrahend_name || BIAS_SUB_NAME;
            const minSh = rec.minuend_short || BIAS_MIN_SHORT;
            const subSh = rec.subtrahend_short || BIAS_SUB_SHORT;
            rowsHtml = [
                `<tr><td>前一站製程機台 / Recipe</td><td>${{escHtml(prevProcStr)}}</td></tr>`,
                `<tr><td>Time</td><td>${{escHtml(rec.time_disp || '—')}}</td></tr>`,
                `<tr><td>${{escHtml(minNm)}} (Mean)</td><td>${{fmtNum(rec.minuend_avg, 2)}}</td></tr>`,
                `<tr><td>${{escHtml(subNm)}} (Mean)</td><td>${{fmtNum(rec.subtrahend_avg, 2)}}</td></tr>`,
                ...ptLabels.map((nm, i) => `<tr><td>${{nm}} Bias</td><td>${{String(Math.round(pts[i] * 100) / 100)}}</td></tr>`),
                `<tr style="font-weight:bold; color:#7048e8;"><td>Bias Avg (${{escHtml(minSh)}} - ${{escHtml(subSh)}})</td><td>${{Number(rec.avg).toLocaleString('en-US', {{minimumFractionDigits: 2, maximumFractionDigits: 2}})}}</td></tr>`,
                `<tr style="font-weight:bold; color:#0b7285;"><td>Bias Range (Max - Min)</td><td>${{Number(rec.range_val).toLocaleString('en-US', {{minimumFractionDigits: 2, maximumFractionDigits: 2}})}}</td></tr>`
            ];
        }} else {{
            rowsHtml = [
                `<tr><td>前一站製程機台 / Recipe</td><td>${{escHtml(prevProcStr)}}</td></tr>`,
                `<tr><td>Time</td><td>${{escHtml(rec.time_disp || '—')}}</td></tr>`,
                ...ptLabels.map((nm, i) => `<tr><td>${{nm}}</td><td>${{String(Math.round(pts[i] * 100) / 100)}}</td></tr>`),
                `<tr style="font-weight:bold;"><td>Avg (Mean)</td><td>${{Number(rec.avg).toLocaleString('en-US', {{minimumFractionDigits: 2, maximumFractionDigits: 2}})}}</td></tr>`,
                `<tr style="font-weight:bold; color:#0b7285;"><td>Range (Max - Min)</td><td>${{Number(rec.range_val).toLocaleString('en-US', {{minimumFractionDigits: 2, maximumFractionDigits: 2}})}}</td></tr>`,
                `<tr style="font-weight:bold;"><td>Uniformity</td><td>${{rec.unif.toFixed(2)}} %</td></tr>`
            ];
        }}
        document.getElementById('sum_tbody').innerHTML = rowsHtml.join('');
        setTimeout(syncFrameHeight, 50);
    }}

    updateTopMetaBar();
    if (typeof Plotly !== 'undefined') {{
        drawSpcChart();
    }} else {{
        window.addEventListener('load', drawSpcChart);
    }}
    drawWaferAndSummary();
    window.addEventListener('resize', syncFrameHeight);
    </script>
    </body>
    </html>
    """
    components.html(spc_html, height=1150, scrolling=False)

# =========================================================================
# 2.95 Upload New Wafer 直接內嵌式「拖曳排序 + 插入步驟 + 全欄位編輯器」
# =========================================================================
def _renumber_upload_route_df(df_in, auto_renumber=True):
    df = df_in.fillna("").copy().reset_index(drop=True)
    if df.empty:
        return df
    step_col = next((c for c in df.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
    wafer_col = next((c for c in df.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
    fco_col = next((c for c in df.columns if "check out" in str(c).lower()), "Check out Time")

    has_multi_wids = (wafer_col in df.columns) and any(str(x).strip() != "" for x in df[wafer_col])
    if has_multi_wids:
        for _, grp in df.groupby(wafer_col, sort=False):
            if auto_renumber and step_col in df.columns:
                for seq_no, r_idx in enumerate(grp.index, start=1):
                    df.at[r_idx, step_col] = str(seq_no)
            if fco_col in df.columns:
                vals = [str(df.at[ri, fco_col]).strip().upper() for ri in grp.index]
                if all(v in ["", "BANK"] for v in vals):
                    for pos_i, ri in enumerate(grp.index):
                        df.at[ri, fco_col] = "BANK" if pos_i == 0 else ""
    else:
        if auto_renumber and step_col in df.columns:
            for r_idx in range(len(df)):
                df.at[r_idx, step_col] = str(r_idx + 1)
        if fco_col in df.columns:
            vals = [str(df.at[ri, fco_col]).strip().upper() for ri in range(len(df))]
            if all(v in ["", "BANK"] for v in vals):
                for ri in range(len(df)):
                    df.at[ri, fco_col] = "BANK" if ri == 0 else ""
    return df

def render_inline_upload_route_editor(base_df):
    """直接在 Upload New Wafer 頁面渲染左圖風格之拖曳排序、插入/複製/刪除與一鍵上傳互動表格（支援修改 SPC Group / Target / UCL / LCL）"""
    base_df = base_df.copy()
    if not any(str(c).strip().lower() in ("spc group", "spc_group") for c in base_df.columns):
        if "Target" in base_df.columns:
            t_pos = list(base_df.columns).index("Target")
            base_df.insert(t_pos, "SPC Group", "")
        else:
            base_df["SPC Group"] = ""
    for req_spec_c in ("Target", "UCL", "LCL"):
        if not any(str(c).strip().lower() == req_spec_c.lower() for c in base_df.columns):
            base_df[req_spec_c] = ""
    cols_all = list(base_df.columns)
    records_json = json.dumps(base_df.fillna("").to_dict(orient="records"), ensure_ascii=False)
    cols_json = json.dumps(cols_all, ensure_ascii=False)
    mods_json = json.dumps(CASE_CENTER_MODULES, ensure_ascii=False)

    st.markdown(
        """
        <style>
        div[data-testid="stTextInput"]:has(input[aria-label="__upload_inline_bridge__"]) {
            position: absolute !important;
            width: 1px !important;
            height: 1px !important;
            opacity: 0 !important;
            overflow: hidden !important;
            pointer-events: none !important;
            z-index: -1 !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    bridge_payload = st.text_input(
        "__upload_inline_bridge__",
        value="",
        key=f"__upload_inline_bridge_in_{st.session_state.upload_editor_ver}",
        label_visibility="collapsed",
    )

    if bridge_payload and bridge_payload.startswith("{"):
        try:
            parsed = json.loads(bridge_payload)
            token = str(parsed.get("token", ""))
            if token and token != st.session_state.get("upload_route_sync_token", ""):
                st.session_state.upload_route_sync_token = token
                act_mode = str(parsed.get("mode", "sync"))
                new_rows = parsed.get("rows", [])
                auto_renum = bool(parsed.get("auto_renumber", True))
                new_df = pd.DataFrame(new_rows)
                for c in cols_all:
                    if c not in new_df.columns:
                        new_df[c] = ""
                new_df = _renumber_upload_route_df(new_df[cols_all].fillna(""), auto_renumber=auto_renum)
                st.session_state.upload_working_df = new_df
                st.session_state.upload_editor_ver += 1

                if act_mode == "submit":
                    st.session_state.upload_direct_submit_pending = True
                st.rerun()
        except Exception as e:
            st.error(f"處理編輯表資料失敗：{e}")

    html_editor = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8">
    <style>
        * {{ box-sizing: border-box; font-family: 'Microsoft JhengHei', sans-serif; }}
        body {{ margin: 0; padding: 2px 0; background: transparent; color: #212529; }}
        .top-bar {{
            display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center;
            gap: 8px; padding: 10px 12px; background: #f8f9fa; border: 1px solid #dee2e6;
            border-radius: 8px; margin-bottom: 8px;
        }}
        .batch-bar {{
            display: none; flex-wrap: wrap; gap: 8px; align-items: center;
            padding: 10px 12px; background: #f1f3f5; border: 1px solid #dee2e6;
            border-radius: 8px; margin-bottom: 8px;
        }}
        .batch-bar.open {{ display: flex; }}
        .batch-in {{
            padding: 5px 9px; border: 1px solid #ced4da; border-radius: 5px; font-size: 13px; background: #fff; width: 155px;
        }}
        .btn {{
            cursor: pointer; border: 1px solid #ced4da; background: #ffffff; color: #212529;
            border-radius: 6px; padding: 5px 11px; font-size: 12.5px; font-weight: 600;
            transition: all 0.12s ease; white-space: nowrap;
        }}
        .btn:hover {{ background: #e9ecef; }}
        .btn-submit {{
            width: 100%; background: #ff4b4b; border: 1px solid #ff4b4b; color: #ffffff;
            padding: 11px 20px; font-size: 15px; font-weight: bold; border-radius: 8px;
            cursor: pointer; margin-top: 12px; transition: background 0.15s ease;
        }}
        .btn-submit:hover {{ background: #e03131; border-color: #e03131; }}
        .btn-ins {{ background: #e7f5ff; border-color: #a5d8ff; color: #1864ab; padding: 3px 7px; font-size: 12px; }}
        .btn-ins:hover {{ background: #d0ebff; }}
        .btn-dup {{ background: #f3f0ff; border-color: #d0bfff; color: #5f3dc4; padding: 3px 7px; font-size: 12px; }}
        .btn-dup:hover {{ background: #e5dbff; }}
        .btn-del {{ background: #fff5f5; border-color: #ffc9c9; color: #c92a2a; padding: 3px 7px; font-size: 12px; }}
        .btn-del:hover {{ background: #ffe3e3; }}
        .tbl-scroll {{
            max-height: 520px; overflow-y: auto; overflow-x: auto;
            border: 1px solid #dee2e6; border-radius: 8px; background: #ffffff;
        }}
        table {{ width: 100%; min-width: 1100px; border-collapse: collapse; font-size: 13px; }}
        thead th {{
            position: sticky; top: 0; z-index: 5; background: #f1f3f5; color: #495057;
            padding: 9px 6px; border-bottom: 2px solid #dee2e6; text-align: left; white-space: nowrap;
        }}
        tbody tr {{ border-bottom: 1px solid #e9ecef; background: #ffffff; transition: background 0.08s; }}
        tbody tr:hover {{ background: #f8fbff; }}
        tbody tr.dragging {{ opacity: 0.45; background: #fff3bf !important; }}
        tbody tr.drop-above {{ border-top: 3px solid #0d6efd !important; }}
        tbody tr.drop-below {{ border-bottom: 3px solid #0d6efd !important; }}
        td {{ padding: 4px 5px; vertical-align: middle; }}
        .drag-handle {{
            cursor: grab; text-align: center; font-size: 18px; color: #868e96;
            user-select: none; width: 36px; font-weight: bold;
        }}
        .drag-handle:active {{ cursor: grabbing; color: #0d6efd; }}
        .step-badge {{
            display: inline-block; min-width: 34px; text-align: center; font-weight: bold;
            background: #e9ecef; color: #343a40; border-radius: 5px; padding: 3px 7px; font-size: 12.5px;
        }}
        input.cell-in, select.cell-in {{
            width: 100%; border: 1px solid transparent; background: transparent;
            padding: 5px 6px; border-radius: 4px; font-size: 13px; color: #212529;
        }}
        input.cell-in:hover, select.cell-in:hover {{ border-color: #dee2e6; background: #ffffff; }}
        input.cell-in:focus, select.cell-in:focus {{
            outline: none; border-color: #0d6efd; background: #ffffff; box-shadow: 0 0 0 2px rgba(13,110,253,0.14);
        }}
        .extra-col {{ display: none; }}
        table.show-extra .extra-col {{ display: table-cell; }}
    </style>
    </head>
    <body>
        <div class="top-bar">
            <div style="display:flex; gap:7px; align-items:center; flex-wrap:wrap;">
                <button type="button" class="btn" onclick="insertAt(0)">➕ 在最頂端插入第 1 站</button>
                <button type="button" class="btn" onclick="insertAt(rowsData.length)">➕ 在最底部新增一站</button>
                <button type="button" class="btn" onclick="toggleBatchBar()">⚡ 批次填入 Wafer ID / Shuttle / 團隊</button>
                <label style="font-size:13px; display:flex; align-items:center; gap:5px; margin-left:6px; cursor:pointer; font-weight:600; color:#1864ab;">
                    <input type="checkbox" id="auto_renum_chk" checked onchange="renderTable()">
                    自動依順序重新編號 Step (1, 2, 3...)
                </label>
                <label style="font-size:12.5px; display:flex; align-items:center; gap:4px; margin-left:6px; cursor:pointer; color:#495057;">
                    <input type="checkbox" id="show_extra_chk" onchange="toggleExtraCols()">
                    顯示進階欄位 (Shuttle / 團隊 / SPC Group / Target / UCL / LCL / Tech.)
                </label>
            </div>
            <div id="row_cnt_lbl" style="font-size:13px; color:#495057; font-weight:bold;"></div>
        </div>

        <div class="batch-bar" id="batch_bar">
            <span style="font-size:12.5px; font-weight:bold; color:#495057;">整表套用：</span>
            <input type="text" id="bf_wid" class="batch-in" placeholder="單一 Wafer ID (如 Lot11-01)">
            <input type="text" id="bf_sh" class="batch-in" placeholder="Shuttle Name">
            <input type="text" id="bf_pt" class="batch-in" placeholder="Product Type (Lot)">
            <input type="text" id="bf_cu" class="batch-in" placeholder="團隊 (Customer)">
            <input type="text" id="bf_tc" class="batch-in" style="width:95px;" placeholder="Tech.">
            <button type="button" class="btn" style="background:#0d6efd; color:#fff; border-color:#0d6efd;" onclick="applyBatchFill()">套用至全表</button>
        </div>

        <div class="tbl-scroll">
            <table id="main_route_tbl">
                <thead>
                    <tr>
                        <th style="width:36px; text-align:center;">拖曳</th>
                        <th style="width:105px;">Wafer ID</th>
                        <th style="width:58px; text-align:center;">Step</th>
                        <th style="width:90px;">Module</th>
                        <th style="min-width:210px;">Step description</th>
                        <th style="width:120px;">Process Tool</th>
                        <th style="width:145px;">Recipe</th>
                        <th style="width:130px;">Check point</th>
                        <th style="width:90px;">Owner</th>
                        <th style="width:72px;">Q Time</th>
                        <th class="extra-col" style="width:105px;">Shuttle</th>
                        <th class="extra-col" style="width:105px;">團隊</th>
                        <th class="extra-col" style="width:110px;">Product Type</th>
                        <th class="extra-col" style="width:138px;">SPC Group</th>
                        <th class="extra-col" style="width:68px;">Target</th>
                        <th class="extra-col" style="width:62px;">UCL</th>
                        <th class="extra-col" style="width:62px;">LCL</th>
                        <th class="extra-col" style="width:72px;">Tech.</th>
                        <th style="width:205px; text-align:center;">插入 / 移動 / 刪除</th>
                    </tr>
                </thead>
                <tbody id="dnd_tbody"></tbody>
            </table>
        </div>

        <div style="display:flex; justify-content:space-between; align-items:center; margin-top:6px;">
            <span style="font-size:12px; color:#6c757d;">💡 按住每列最左側 <b>⠿</b> 即可跨多列上下拖曳步驟；點擊右側 <b>+上 / +下</b> 可在任意位置插入步驟，點擊格子可直接編輯文字。</span>
        </div>

        <button type="button" class="btn-submit" onclick="sendToBackend('submit')">🚀 Check Upload to System (確認上傳至雲端母表)</button>

    <script>
    const ALL_COLS = {cols_json};
    const MOD_OPTS = {mods_json};
    let rowsData = {records_json};
    let dragSrcIdx = null;

    function findCol(cands, fallback) {{
        for (const c of ALL_COLS) {{
            const cl = c.trim().toLowerCase();
            if (cands.includes(cl)) return c;
        }}
        return ALL_COLS.includes(fallback) ? fallback : ALL_COLS[0];
    }}
    const COL_WID = findCol(['wafer id', 'id', 'wafer'], 'Wafer ID');
    const COL_STEP = findCol(['step', 'step no.', 'step no'], 'Step');
    const COL_MOD = findCol(['module'], 'Module');
    const COL_DESC = findCol(['step description', 'description'], 'Step description');
    const COL_TOOL = findCol(['process tool', 'tool'], 'Process Tool');
    const COL_REC = findCol(['recipe'], 'Recipe');
    const COL_CP = findCol(['check point', 'checkpoint'], 'Check point');
    const COL_OWN = findCol(['stage owner', 'owner'], 'Stage Owner');
    const COL_QT = findCol(['q time', 'q-time'], 'Q Time');
    const COL_FCO = findCol(['check out time'], 'Check out Time');
    const COL_SH = findCol(['shuttle name', 'shuttle'], 'Shuttle Name');
    const COL_CU = findCol(['customer', '團隊'], 'Customer');
    const COL_PT = findCol(['product type'], 'Product Type');
    const COL_SPCG = findCol(['spc group', 'spc_group'], 'SPC Group');
    const COL_TGT = findCol(['target'], 'Target');
    const COL_UCL = findCol(['ucl'], 'UCL');
    const COL_LCL = findCol(['lcl'], 'LCL');
    const COL_TECH = findCol(['tech.', 'tech'], 'Tech.');

    window.toggleBatchBar = function() {{
        document.getElementById('batch_bar').classList.toggle('open');
    }};

    window.toggleExtraCols = function() {{
        const show = document.getElementById('show_extra_chk').checked;
        document.getElementById('main_route_tbl').classList.toggle('show-extra', show);
    }};

    window.applyBatchFill = function() {{
        const vWid = document.getElementById('bf_wid').value.trim();
        const vSh = document.getElementById('bf_sh').value.trim();
        const vPt = document.getElementById('bf_pt').value.trim();
        const vCu = document.getElementById('bf_cu').value.trim();
        const vTc = document.getElementById('bf_tc').value.trim();
        rowsData.forEach(r => {{
            if (vWid && COL_WID) r[COL_WID] = vWid;
            if (vSh && COL_SH) r[COL_SH] = vSh;
            if (vPt && COL_PT) r[COL_PT] = vPt;
            if (vCu && COL_CU) r[COL_CU] = vCu;
            if (vTc && COL_TECH) r[COL_TECH] = vTc;
        }});
        renderTable();
    }};

    function makeBlankTemplateFromNeighbor(refIdx) {{
        const obj = {{}};
        ALL_COLS.forEach(c => obj[c] = '');
        const ref = rowsData[Math.max(0, Math.min(refIdx, rowsData.length - 1))];
        if (ref) {{
            [COL_WID, COL_SH, COL_PT, COL_CU, COL_TECH].forEach(k => {{
                if (k && ALL_COLS.includes(k)) obj[k] = ref[k] || '';
            }});
        }}
        if (COL_MOD) obj[COL_MOD] = 'ME';
        return obj;
    }}

    function computePreviewSteps() {{
        const autoRenum = document.getElementById('auto_renum_chk').checked;
        if (!autoRenum) return rowsData.map(r => r[COL_STEP] || '');
        const hasWids = rowsData.some(r => String(r[COL_WID] || '').trim() !== '');
        if (!hasWids) {{
            return rowsData.map((_, i) => String(i + 1));
        }}
        const counts = {{}};
        return rowsData.map(r => {{
            const w = String(r[COL_WID] || '').trim() || '__EMPTY__';
            counts[w] = (counts[w] || 0) + 1;
            return String(counts[w]);
        }});
    }}

    function escAttr(v) {{
        return String(v || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    }}

    function renderTable() {{
        const tbody = document.getElementById('dnd_tbody');
        const autoRenum = document.getElementById('auto_renum_chk').checked;
        const previewSteps = computePreviewSteps();
        document.getElementById('row_cnt_lbl').textContent = '目前總列數：' + rowsData.length + ' 列';

        const htmlRows = rowsData.map((r, idx) => {{
            const stepVal = previewSteps[idx];
            const stepCell = autoRenum
                ? `<span class="step-badge">${{escAttr(stepVal)}}</span>`
                : `<input class="cell-in" style="text-align:center; font-weight:bold;" value="${{escAttr(r[COL_STEP])}}" oninput="rowsData[${{idx}}][COL_STEP]=this.value">`;

            let modOptsHtml = `<option value="">--</option>`;
            const curMod = String(r[COL_MOD] || '').trim();
            const seenMods = new Set(MOD_OPTS);
            if (curMod && !seenMods.has(curMod)) {{
                modOptsHtml += `<option value="${{escAttr(curMod)}}" selected>${{escAttr(curMod)}}</option>`;
            }}
            MOD_OPTS.forEach(m => {{
                const sel = (m === curMod) ? 'selected' : '';
                modOptsHtml += `<option value="${{escAttr(m)}}" ${{sel}}>${{escAttr(m)}}</option>`;
            }});

            return `
            <tr draggable="true" data-idx="${{idx}}">
                <td class="drag-handle" title="按住上下拖曳此步驟">⠿</td>
                <td><input class="cell-in" value="${{escAttr(r[COL_WID])}}" placeholder="必填 Wafer ID" oninput="rowsData[${{idx}}][COL_WID]=this.value"></td>
                <td style="text-align:center;">${{stepCell}}</td>
                <td><select class="cell-in" onchange="rowsData[${{idx}}][COL_MOD]=this.value">${{modOptsHtml}}</select></td>
                <td><input class="cell-in" value="${{escAttr(r[COL_DESC])}}" placeholder="輸入站點描述..." oninput="rowsData[${{idx}}][COL_DESC]=this.value"></td>
                <td><input class="cell-in" value="${{escAttr(r[COL_TOOL])}}" placeholder="機台..." oninput="rowsData[${{idx}}][COL_TOOL]=this.value"></td>
                <td><input class="cell-in" value="${{escAttr(r[COL_REC])}}" oninput="rowsData[${{idx}}][COL_REC]=this.value"></td>
                <td><input class="cell-in" value="${{escAttr(r[COL_CP])}}" oninput="rowsData[${{idx}}][COL_CP]=this.value"></td>
                <td><input class="cell-in" value="${{escAttr(r[COL_OWN])}}" oninput="rowsData[${{idx}}][COL_OWN]=this.value"></td>
                <td><input class="cell-in" value="${{escAttr(r[COL_QT])}}" oninput="rowsData[${{idx}}][COL_QT]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_SH])}}" oninput="rowsData[${{idx}}][COL_SH]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_CU])}}" oninput="rowsData[${{idx}}][COL_CU]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_PT])}}" oninput="rowsData[${{idx}}][COL_PT]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_SPCG])}}" placeholder="SPC Group..." oninput="rowsData[${{idx}}][COL_SPCG]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_TGT])}}" oninput="rowsData[${{idx}}][COL_TGT]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_UCL])}}" oninput="rowsData[${{idx}}][COL_UCL]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_LCL])}}" oninput="rowsData[${{idx}}][COL_LCL]=this.value"></td>
                <td class="extra-col"><input class="cell-in" value="${{escAttr(r[COL_TECH])}}" oninput="rowsData[${{idx}}][COL_TECH]=this.value"></td>
                <td style="white-space:nowrap; text-align:center;">
                    <button type="button" class="btn btn-ins" title="在此列上方插入新步驟" onclick="insertAt(${{idx}})">+上</button>
                    <button type="button" class="btn btn-ins" title="在此列下方插入新步驟" onclick="insertAt(${{idx + 1}})">+下</button>
                    <button type="button" class="btn" style="padding:3px 6px; font-size:12px;" title="上移一站" onclick="moveStep(${{idx}}, -1)">↑</button>
                    <button type="button" class="btn" style="padding:3px 6px; font-size:12px;" title="下移一站" onclick="moveStep(${{idx}}, 1)">↓</button>
                    <button type="button" class="btn btn-dup" title="複製此步驟至下一列" onclick="dupRow(${{idx}})">⧉</button>
                    <button type="button" class="btn btn-del" title="刪除此步驟" onclick="delRow(${{idx}})">✕</button>
                </td>
            </tr>`;
        }});
        tbody.innerHTML = htmlRows.join('');
        bindDragEvents();
    }}

    function bindDragEvents() {{
        const trs = document.querySelectorAll('#dnd_tbody tr');
        trs.forEach(tr => {{
            tr.querySelectorAll('input, select, button').forEach(el => {{
                el.addEventListener('mousedown', () => {{ tr.setAttribute('draggable', 'false'); }});
                el.addEventListener('mouseup', () => {{ tr.setAttribute('draggable', 'true'); }});
                el.addEventListener('blur', () => {{ tr.setAttribute('draggable', 'true'); }});
            }});

            tr.addEventListener('dragstart', function(e) {{
                dragSrcIdx = parseInt(this.getAttribute('data-idx'), 10);
                this.classList.add('dragging');
                if (e.dataTransfer) {{
                    e.dataTransfer.effectAllowed = 'move';
                    e.dataTransfer.setData('text/plain', String(dragSrcIdx));
                }}
            }});

            tr.addEventListener('dragover', function(e) {{
                e.preventDefault();
                if (dragSrcIdx === null) return;
                const rect = this.getBoundingClientRect();
                const isTopHalf = (e.clientY - rect.top) < (rect.height / 2);
                this.classList.toggle('drop-above', isTopHalf);
                this.classList.toggle('drop-below', !isTopHalf);
            }});

            tr.addEventListener('dragleave', function() {{
                this.classList.remove('drop-above', 'drop-below');
            }});

            tr.addEventListener('drop', function(e) {{
                e.preventDefault();
                this.classList.remove('drop-above', 'drop-below');
                if (dragSrcIdx === null) return;
                const targetIdx = parseInt(this.getAttribute('data-idx'), 10);
                if (isNaN(targetIdx) || targetIdx === dragSrcIdx) return;

                const rect = this.getBoundingClientRect();
                const insertBefore = (e.clientY - rect.top) < (rect.height / 2);
                const movedItem = rowsData.splice(dragSrcIdx, 1)[0];
                let destIdx = targetIdx;
                if (dragSrcIdx < targetIdx) destIdx -= 1;
                if (!insertBefore) destIdx += 1;
                destIdx = Math.max(0, Math.min(destIdx, rowsData.length));
                rowsData.splice(destIdx, 0, movedItem);
                dragSrcIdx = null;
                renderTable();
            }});

            tr.addEventListener('dragend', function() {{
                dragSrcIdx = null;
                document.querySelectorAll('#dnd_tbody tr').forEach(r => {{
                    r.classList.remove('dragging', 'drop-above', 'drop-below');
                }});
            }});
        }});
    }}

    window.insertAt = function(pos) {{
        const newRow = makeBlankTemplateFromNeighbor(pos > 0 ? pos - 1 : 0);
        rowsData.splice(pos, 0, newRow);
        renderTable();
    }};

    window.moveStep = function(idx, dir) {{
        const tgt = idx + dir;
        if (tgt < 0 || tgt >= rowsData.length) return;
        const tmp = rowsData[idx];
        rowsData[idx] = rowsData[tgt];
        rowsData[tgt] = tmp;
        renderTable();
    }};

    window.dupRow = function(idx) {{
        const copyObj = Object.assign({{}}, rowsData[idx]);
        if (COL_FCO) copyObj[COL_FCO] = '';
        rowsData.splice(idx + 1, 0, copyObj);
        renderTable();
    }};

    window.delRow = function(idx) {{
        if (rowsData.length <= 1) return;
        rowsData.splice(idx, 1);
        renderTable();
    }};

    window.sendToBackend = function(modeStr) {{
        const autoRenum = document.getElementById('auto_renum_chk').checked;
        const previewSteps = computePreviewSteps();
        if (autoRenum) {{
            rowsData.forEach((r, i) => {{ r[COL_STEP] = previewSteps[i]; }});
        }}
        if (modeStr === 'submit') {{
            const hasEmptyWid = rowsData.some(r => String(r[COL_WID] || '').trim() === '');
            if (hasEmptyWid) {{
                alert('⚠️ 偵測到尚有空白的 Wafer ID！請先在上方「⚡ 批次填入」或表格第一欄填妥 Wafer ID 後再上傳。');
                document.getElementById('batch_bar').classList.add('open');
                document.getElementById('bf_wid').focus();
                return;
            }}
        }}
        const payloadStr = JSON.stringify({{
            token: 'inline_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7),
            mode: modeStr,
            auto_renumber: autoRenum,
            rows: rowsData
        }});
        const pWin = window.parent;
        const pDoc = pWin.document;
        const bridgeIn = pDoc.querySelector('input[aria-label="__upload_inline_bridge__"]');
        if (!bridgeIn) return;
        const prev = bridgeIn.value;
        const proto = pWin.HTMLInputElement ? pWin.HTMLInputElement.prototype : HTMLInputElement.prototype;
        Object.getOwnPropertyDescriptor(proto, 'value').set.call(bridgeIn, payloadStr);
        if (bridgeIn._valueTracker) {{
            bridgeIn._valueTracker.setValue(prev);
        }}
        const EvIn = pWin.InputEvent || pWin.Event || Event;
        const EvBase = pWin.Event || Event;
        bridgeIn.dispatchEvent(new EvIn('input', {{ bubbles: true }}));
        bridgeIn.dispatchEvent(new EvBase('change', {{ bubbles: true }}));
        bridgeIn.focus();
        bridgeIn.dispatchEvent(new pWin.KeyboardEvent('keydown', {{ key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }}));
        bridgeIn.dispatchEvent(new EvBase('blur', {{ bubbles: true }}));
    }};

    renderTable();
    </script>
    </body>
    </html>
    """
    components.html(html_editor, height=690, scrolling=False)

# =========================================================================
# 3. 八大分頁籤主畫面
# =========================================================================
# 啟動時平行預載雲端三張分頁 (若已在 180 秒快取內則 0 毫秒直接跳過)
prefetch_all_sheets_parallel()
render_bg_sync_feedback()

all_tabs = st.tabs([
    "🔍 Ongoing Wafer", 
    "📜 Wafer History", 
    "📤 Upload New Wafer", 
    "📦 Bank Wafers", 
    "📊 Wafer Overview", 
    "📈 Key Stage Report (KSR)",
    "🛠️ Case Center",
    "📉 SPC Viewer"
])

# =========================================================================
# 🔍 頁籤 1: Ongoing Wafer
# =========================================================================
with all_tabs[0]:
    og_h1, og_h2 = st.columns([3, 1], vertical_alignment="center")
    with og_h1:
        st.markdown("<div style='font-size: 18px; font-weight: bold; padding-bottom: 0.2rem;'>Ongoing Wafer List</div>", unsafe_allow_html=True)
    with og_h2:
        if st.button("Refresh Data", use_container_width=True, key="ongoing_refresh"):
            clear_all_caches_and_overrides()
            old_key = f"ongoing_wafer_table_{st.session_state.ongoing_table_ver}"
            st.session_state.ongoing_table_ver += 1
            st.session_state.pop(old_key, None)
            st.rerun()

    if "ongoing_action" in st.session_state:
        pa = st.session_state.ongoing_action
        del st.session_state["ongoing_action"]
        st.session_state.ongoing_dialog_open = False
        st.session_state._pending_sync_history_wid = str(pa["w_id"]).strip()

        tw_tz = datetime.timezone(datetime.timedelta(hours=8))
        now_str = datetime.datetime.now(tw_tz).strftime("%Y-%m-%d %H:%M:%S")
        urls_to_send = []
        local_col_updates = {}

        enc_w_id = requests.utils.quote(str(pa["w_id"]))
        enc_s_no = requests.utils.quote(gas_safe_step(pa["s_no"]))

        multi_defs_og = pa.get("multi_defects")
        mdef_bg_plan_og = None
        img_payloads_og = []
        existing_og_imgs = parse_result_image_urls(pa["orig_row"].get("Result", ""))
        orig_res_cell_og = str(pa["orig_row"].get("Result", "")).strip()

        if multi_defs_og and str(pa.get("wafer_check_res") or "").strip().upper() == "DEFECT":
            packed_dd_og, opt_res_og, mdef_bg_plan_og, mdef_has_uploads_og = prepare_multi_defect_submission(multi_defs_og)
            eff_def_desc_og = packed_dd_og
            if opt_res_og != orig_res_cell_og:
                local_col_updates["Result"] = opt_res_og
                if not mdef_has_uploads_og:
                    safe_res_og = opt_res_og if opt_res_og != "" else " "
                    urls_to_send.append(
                        f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name=Result&new_value={requests.utils.quote(safe_res_og)}"
                    )
                    mdef_bg_plan_og = None
        else:
            eff_def_desc_og = pa.get("defect_desc", "")
            uploaded_files_og = pa.get("imgs") or []
            if not isinstance(uploaded_files_og, list):
                uploaded_files_og = [uploaded_files_og]
            opt_data_urls_og = []
            for f_up in uploaded_files_og:
                if f_up is not None:
                    rb = f_up.getvalue()
                    if rb:
                        m_t = getattr(f_up, "type", "") or "image/png"
                        img_payloads_og.append((rb, m_t))
                        opt_data_urls_og.append(f"data:{m_t};base64,{base64.b64encode(rb).decode('ascii')}")
            if opt_data_urls_og:
                local_col_updates["Result"] = join_result_image_urls(existing_og_imgs + opt_data_urls_og)

        dd_col_og = find_defect_desc_col(pa["orig_row"].keys()) or "Defect Description"
        fields = {
            "Process Tool": pa["tool"],
            "Recipe": pa["recipe"],
            "Check point": pa["cp"],
            dd_col_og: eff_def_desc_og,
        }
        for f_name, f_val in fields.items():
            orig_val = str(pa["orig_row"].get(f_name, "")).strip()
            new_v_str = str(f_val).strip()
            if new_v_str != orig_val:
                local_col_updates[f_name] = new_v_str
                safe_val = new_v_str if new_v_str != "" else " "
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={requests.utils.quote(f_name)}&new_value={requests.utils.quote(safe_val)}")

        spc_grp_pa = str(pa.get("spc_group") or "").strip()
        spc_metrics_pa = compute_spc_5pt_metrics(pa.get("spc_5pts")) if spc_grp_pa else None
        new_spc_val = str(pa["spc"]).strip()
        spc_payload_og = None

        if spc_metrics_pa is not None:
            pts_f_pa, avg_auto_pa, unif_auto_pa = spc_metrics_pa
            if not new_spc_val:
                new_spc_val = avg_auto_pa
            _upsert_local_spc_viewer_df(
                spc_group=spc_grp_pa,
                time_str=format_spc_time_str(now_str),
                wafer_id=pa["w_id"],
                pts_5=pts_f_pa,
                avg_str=avg_auto_pa,
                unif_str=unif_auto_pa,
                recipe_str=pa["recipe"],
            )
            spc_payload_og = {
                "action": "update_spc_viewer",
                "group": spc_grp_pa,
                "time": format_spc_time_str(now_str),
                "wafer_id": str(pa["w_id"]).strip(),
                "pt_1": pts_f_pa[0],
                "pt_2": pts_f_pa[1],
                "pt_3": pts_f_pa[2],
                "pt_4": pts_f_pa[3],
                "pt_5": pts_f_pa[4],
                "avg": float(avg_auto_pa),
                "unif": float(unif_auto_pa),
                "recipe": str(pa["recipe"]).strip(),
            }

        if new_spc_val:
            if "SPC data" in pa["orig_row"]:
                local_col_updates["SPC data"] = new_spc_val
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name=SPC%20data&new_value={requests.utils.quote(new_spc_val)}")
            elif "Comments" in pa["orig_row"]:
                local_col_updates["Comments"] = new_spc_val
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name=Comments&new_value={requests.utils.quote(new_spc_val)}")
            elif "備註" in pa["orig_row"]:
                local_col_updates["備註"] = new_spc_val
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name=備註&new_value={requests.utils.quote(new_spc_val)}")

        # 自動計算 SPC Result (Pass / OOC) 或寫入檢驗與製程站點判定結果 (支援任意製程站點直接登記 Defect)
        spc_res_col_og_save = next(
            (k for k in pa["orig_row"].keys() if str(k).strip().lower() in ("spc result", "spc_result")),
            "SPC Result",
        )
        orig_spc_res_v = str(pa["orig_row"].get(spc_res_col_og_save, "")).strip()
        eff_spc_for_eval_og = new_spc_val if new_spc_val else str(pa["orig_row"].get("SPC data", "")).strip()
        tgt_k_og = next((k for k in pa["orig_row"].keys() if str(k).strip().lower() == "target"), "Target")
        ucl_k_og = next((k for k in pa["orig_row"].keys() if str(k).strip().lower() == "ucl"), "UCL")
        lcl_k_og = next((k for k in pa["orig_row"].keys() if str(k).strip().lower() == "lcl"), "LCL")
        auto_spc_res_og = evaluate_spc_result_value(
            eff_spc_for_eval_og,
            spc_grp_pa,
            pa["orig_row"].get(tgt_k_og, ""),
            pa["orig_row"].get(ucl_k_og, ""),
            pa["orig_row"].get(lcl_k_og, ""),
        )
        wc_pick_og_raw = pa.get("wafer_check_res")
        wc_pick_og_u = str(wc_pick_og_raw or "").strip().upper()
        desired_spc_res_og = orig_spc_res_v

        if wc_pick_og_u == "DEFECT":
            desired_spc_res_og = "Defect"
        elif auto_spc_res_og:
            desired_spc_res_og = auto_spc_res_og
        elif wc_pick_og_raw == "__CLEAR__":
            desired_spc_res_og = ""
        elif wc_pick_og_u == "PASS":
            if pa.get("is_wafer_check"):
                if pa["name"] in ("Check out", "Key in data", "Hold", "Scrap"):
                    if pa["name"] in ("Hold", "Scrap") and orig_spc_res_v:
                        desired_spc_res_og = orig_spc_res_v
                    else:
                        desired_spc_res_og = "Pass"
            else:
                desired_spc_res_og = "Pass"
        elif pa.get("is_wafer_check") and pa["name"] in ("Check out", "Key in data", "Hold", "Scrap"):
            desired_spc_res_og = orig_spc_res_v if (pa["name"] in ("Hold", "Scrap") and orig_spc_res_v) else "Pass"

        if desired_spc_res_og != orig_spc_res_v:
            local_col_updates[spc_res_col_og_save] = desired_spc_res_og
            safe_spc_res_og = desired_spc_res_og if desired_spc_res_og != "" else " "
            urls_to_send.append(
                f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}"
                f"&column_name={requests.utils.quote(spc_res_col_og_save)}&new_value={requests.utils.quote(safe_spc_res_og)}"
            )

        enc_time = requests.utils.quote(now_str)
        raw_comment_str = str(pa.get("comment", "")).strip()
        enc_comment = requests.utils.quote(raw_comment_str)
        act = pa["name"]
        hn_actual_col = next((k for k in pa["orig_row"].keys() if str(k).strip().lower() in ["action record", "hold note", "hold_note"]), None)

        if act == "Check out":
            urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&action=Check%20out&comment={enc_comment}&time={enc_time}")
        elif act == "Scrap":
            urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&action=Scrap&comment={enc_comment}&time={enc_time}")
            if hn_actual_col and raw_comment_str:
                local_col_updates[hn_actual_col] = raw_comment_str
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={requests.utils.quote(hn_actual_col)}&new_value={enc_comment}")
        elif act == "Unscrap":
            urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&action=Unscrap&comment={enc_comment}&time={enc_time}")
            if hn_actual_col:
                local_col_updates[hn_actual_col] = ""
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={requests.utils.quote(hn_actual_col)}&new_value=%20")
        elif act == "Hold":
            urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&action=Hold&comment={enc_comment}&time={enc_time}")
            if hn_actual_col and raw_comment_str:
                local_col_updates[hn_actual_col] = raw_comment_str
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={requests.utils.quote(hn_actual_col)}&new_value={enc_comment}")
        elif act == "Unhold":
            urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&action=Unhold&comment={enc_comment}&time={enc_time}")
            if hn_actual_col:
                local_col_updates[hn_actual_col] = ""
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={requests.utils.quote(hn_actual_col)}&new_value=%20")
        elif act == "Rework":
            curr_step = clean_step(pa["s_no"])
            target_step = clean_step(pa.get("jump_step") or curr_step) or curr_step
            avail = [clean_step(x) for x in (pa.get("avail_steps") or [])]

            max_prev_rw = 0
            rw_col_orig = find_rework_col(pa["orig_row"].keys())
            if rw_col_orig:
                max_prev_rw = parse_rework_int(pa["orig_row"].get(rw_col_orig, ""))

            df_r_rw_chk, _ = fetch_route_data_via_csv("route_template")
            if df_r_rw_chk is not None and not df_r_rw_chk.empty:
                wc_rw = next((c for c in df_r_rw_chk.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
                sc_rw = next((c for c in df_r_rw_chk.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
                fc_rw = next((c for c in df_r_rw_chk.columns if "check out" in str(c).lower()), "Check out Time")
                rc_rw = find_rework_col(df_r_rw_chk.columns)
                if wc_rw in df_r_rw_chk.columns and sc_rw in df_r_rw_chk.columns and rc_rw:
                    if curr_step in avail and target_step in avail:
                        ci_r, ti_r = avail.index(curr_step), avail.index(target_step)
                        rng_steps = set(avail[min(ci_r, ti_r) : max(ci_r, ti_r) + 1])
                    else:
                        rng_steps = {curr_step, target_step}
                    sub_w_rw = df_r_rw_chk[
                        (df_r_rw_chk[wc_rw].astype(str).str.strip().str.upper() == str(pa["w_id"]).strip().upper())
                        & (df_r_rw_chk[sc_rw].apply(clean_step).isin(rng_steps))
                    ]
                    for _, r_rw_it in sub_w_rw.iterrows():
                        if str(r_rw_it.get(fc_rw, "")).strip().upper() != "SKIP":
                            v_i = parse_rework_int(r_rw_it.get(rc_rw, ""))
                            if v_i > max_prev_rw:
                                max_prev_rw = v_i

            next_rw_num = max_prev_rw + 1
            expected_rw_cnt_str = str(next_rw_num)
            if target_step != curr_step:
                rw_tag_prefix = f"[Rework #{next_rw_num} | Step {curr_step} ➔ Step {target_step}]"
            else:
                rw_tag_prefix = f"[Rework #{next_rw_num} | Step {curr_step} 本站重工]"
            raw_comment_str = f"{rw_tag_prefix} {raw_comment_str}".strip()
            enc_rw_comment = requests.utils.quote(raw_comment_str)
            enc_target = requests.utils.quote(gas_safe_step(target_step))
            urls_to_send.append(
                f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}"
                f"&action=Rework&target_step={enc_target}&comment={enc_rw_comment}"
                f"&time={enc_time}&rework_count={next_rw_num}"
            )
        elif act == "Bank":
            urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&action=Bank&comment={enc_comment}&time={enc_time}")
        elif act == "Jump / Skip Stage":
            curr_step = clean_step(pa["s_no"])
            target_step = clean_step(pa["jump_step"])
            avail = [clean_step(x) for x in pa["avail_steps"]]
            try:
                curr_idx = avail.index(curr_step)
                tgt_idx = avail.index(target_step)
            except Exception:
                curr_idx, tgt_idx = 0, 0
                st.error(f"Cannot find Step Index: {curr_step} or {target_step}")

            if tgt_idx < curr_idx:
                for i in range(tgt_idx, curr_idx + 1):
                    enc_step = requests.utils.quote(gas_safe_step(avail[i]))
                    urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_step}&column_name=Check%20out%20Time&new_value=%20")
            elif tgt_idx > curr_idx:
                enc_target = requests.utils.quote(gas_safe_step(target_step))
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&action=Skip&comment={enc_comment}&time={enc_time}&target_step={enc_target}")

        raw_tlog_files_og = pa.get("tool_logs") or []
        if not isinstance(raw_tlog_files_og, list):
            raw_tlog_files_og = [raw_tlog_files_og]
        tool_log_payloads_og = []
        for f_tl in raw_tlog_files_og:
            if f_tl is not None:
                tb = f_tl.getvalue()
                if tb:
                    tool_log_payloads_og.append((
                        getattr(f_tl, "name", "tool_log.dat") or "tool_log.dat",
                        getattr(f_tl, "type", "") or "application/octet-stream",
                        tb,
                    ))

        # 立即在本地記憶體更新畫面資料，不等待外部網路
        _apply_optimistic_route_and_log_patch(
            w_id=pa["w_id"],
            s_no=pa["s_no"],
            col_updates=local_col_updates,
            action_name="" if act == "Key in data" else act,
            comment_str=raw_comment_str,
            now_str=now_str,
            jump_step=pa.get("jump_step", ""),
            avail_steps=pa.get("avail_steps", []),
            spc_val=new_spc_val,
            rework_count_val=locals().get("expected_rw_cnt_str", ""),
        )
        if tool_log_payloads_og:
            tf_o, sf_o, lf_o, wf_o = resolve_tool_log_folder_path(pa["tool"], pa["s_no"], pa["w_id"])
            names_preview_o = "、".join(x[0] for x in tool_log_payloads_og)
            _apply_optimistic_route_and_log_patch(
                w_id=pa["w_id"],
                s_no=pa["s_no"],
                action_name="Tool Log",
                comment_str=f"[Tool Log] ⏳ 正在背景歸檔至 Lot Action - Tool Log / {tf_o} / {sf_o} / {lf_o} / {wf_o} ({names_preview_o})",
                now_str=now_str,
            )

        if urls_to_send or img_payloads_og or mdef_bg_plan_og is not None or spc_payload_og is not None or tool_log_payloads_og:
            def _bg_ongoing_job(
                u_list=list(urls_to_send),
                img_pls=list(img_payloads_og),
                mdef_plan=mdef_bg_plan_og,
                ex_imgs=list(existing_og_imgs),
                ew=enc_w_id,
                es=enc_s_no,
                spc_pl=spc_payload_og,
                tlog_pls=list(tool_log_payloads_og),
                t_str_snap=str(pa["tool"]),
                s_str_snap=str(pa["s_no"]),
                w_str_snap=str(pa["w_id"]),
                now_snap=now_str,
            ):
                final_urls = list(u_list)
                if mdef_plan is not None:
                    merged_tagged = resolve_multi_defect_cloud_result_str(mdef_plan)
                    safe_m_res = merged_tagged if merged_tagged != "" else " "
                    final_urls.insert(
                        0,
                        f"{MY_ORGANIZATION_GAS_URL}?wafer_id={ew}&step_no={es}&column_name=Result&new_value={requests.utils.quote(safe_m_res)}",
                    )
                elif img_pls:
                    new_cloud_urls = upload_image_bytes_list_to_freeimage(img_pls)
                    if new_cloud_urls:
                        keep_http = [u for u in ex_imgs if u.lower().startswith(("http://", "https://"))]
                        merged_res_str = join_result_image_urls(keep_http + new_cloud_urls)
                        final_urls.insert(
                            0,
                            f"{MY_ORGANIZATION_GAS_URL}?wafer_id={ew}&step_no={es}&column_name=Result&new_value={requests.utils.quote(merged_res_str)}",
                        )
                err_parts = []
                if tlog_pls:
                    tl_res = upload_tool_log_files_to_gas_drive(tlog_pls, t_str_snap, s_str_snap, w_str_snap)
                    if tl_res.get("uploaded"):
                        tl_comment = pack_tool_log_action_record(
                            tl_res["folder_path"], tl_res["uploaded"], tl_res.get("folder_url", "")
                        )
                        _replace_optimistic_tool_log_entry(w_str_snap, s_str_snap, now_snap, tl_comment)
                        final_urls.append(
                            f"{MY_ORGANIZATION_GAS_URL}?wafer_id={ew}&step_no={es}&action=Tool%20Log"
                            f"&comment={requests.utils.quote(tl_comment)}&time={requests.utils.quote(now_snap)}"
                        )
                    if tl_res.get("errors"):
                        err_parts.extend(tl_res["errors"])

                if final_urls:
                    u_err = _run_sequential_gas_urls(final_urls)
                    if u_err:
                        err_parts.append(u_err)
                if spc_pl is not None:
                    r_spc = requests.post(MY_ORGANIZATION_GAS_URL, json=spc_pl, timeout=30)
                    if not (r_spc.status_code == 200 and "Success" in r_spc.text):
                        err_parts.append(f"SPC Viewer 寫入失敗 ({r_spc.status_code}): {r_spc.text[:140]}")
                return " | ".join(err_parts)

            aff_sheets_og = ("route_template", "wafer_status", "SPC Viewer") if spc_payload_og is not None else ("route_template", "wafer_status")
            enqueue_background_cloud_job(
                f"{pa['w_id']} Step {pa['s_no']} ({act})",
                _bg_ongoing_job,
                affected_sheets=aff_sheets_og,
            )

        old_key = f"ongoing_wafer_table_{st.session_state.ongoing_table_ver}"
        st.session_state.ongoing_table_ver += 1
        st.session_state.pop(old_key, None)
        if act == "Rework":
            tgt_rw_s = clean_step(pa.get("jump_step") or pa["s_no"])
            st.session_state._instant_toast_msg = (
                f"已即時執行 {pa['w_id']} Rework 跳回 Step {tgt_rw_s}（Rework次數: {locals().get('expected_rw_cnt_str', '1')}，背景同步試算表中）"
            )
        else:
            st.session_state._instant_toast_msg = f"已即時更新 {pa['w_id']} (Step {pa['s_no']}) 貨況（背景同步試算表中）"
        st.rerun()

    df_route, conn_status = fetch_route_data_via_csv("route_template")
    df_ongoing_logs, _ = fetch_route_data_via_csv("wafer_status")
    ongoing_hold_map = build_log_hold_note_map(df_ongoing_logs) if not df_ongoing_logs.empty else {}
    
    if not df_route.empty:
        wafer_col = next((c for c in df_route.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
        step_col = next((c for c in df_route.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
        owner_col = next((c for c in df_route.columns if "owner" in str(c).lower()), "Stage Owner")
        desc_col = next((c for c in df_route.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
        fco_col = next((c for c in df_route.columns if "check out" in str(c).lower()), "Check out Time")
        tool_col = next((c for c in df_route.columns if "tool" in str(c).lower()), "Process Tool")
        recipe_col = next((c for c in df_route.columns if "recipe" in str(c).lower()), "Recipe")
        module_col = next((c for c in df_route.columns if "module" in str(c).lower()), "Module")
        hold_note_col = find_mother_record_col(df_route.columns) or "Hold Note"
        tech_col_og = find_tech_col(df_route.columns)
        
        if wafer_col in df_route.columns:
            def get_lot_number(wid):
                match = re.search(r'lot(\d+)', str(wid).lower())
                return int(match.group(1)) if match else 999999
                
            df_route['_lot_num'] = df_route[wafer_col].apply(get_lot_number)
            df_route = df_route.sort_values(by=['_lot_num', wafer_col])
            wip_data_list = []

            for wid, w_group in df_route.groupby(wafer_col, sort=False):
                if not str(wid).strip():
                    continue
                w_group = w_group.reset_index(drop=True)
                total_steps = len(w_group)
                has_scrap, is_banked = False, False
                wip_idx = total_steps
                active_row = None
                lot_owner = ""
                
                for _, row in w_group.iterrows():
                    raw_s = clean_step(row.get(step_col, ""))
                    if raw_s == "1":
                        lot_owner = str(row.get(owner_col, ""))
                        break
                if not lot_owner and not w_group.empty:
                    lot_owner = extract_first_non_empty(w_group, owner_col)
                
                for idx, row in w_group.iterrows():
                    fco = str(row.get(fco_col, "")).strip().upper()
                    if fco == "SCRP":
                        has_scrap = True
                        wip_idx = idx
                        active_row = row
                        break
                        
                if not has_scrap:
                    for idx, row in w_group.iterrows():
                        fco = str(row.get(fco_col, "")).strip().upper()
                        if fco in ["", "NAN", "INPR", "HOLD", "BANK"]:
                            wip_idx = idx
                            active_row = row
                            if fco == "BANK":
                                is_banked = True
                            break
                
                if is_banked:
                    continue
                if wip_idx == total_steps and not has_scrap:
                    continue
                
                if active_row is not None:
                    raw_step = clean_step(active_row.get(step_col, ""))
                    active_fco = str(active_row.get(fco_col, "")).strip().upper()
                    
                    s_hold_note = ""
                    if active_fco in ["HOLD", "SCRP"]:
                        s_hold_note = str(active_row.get(hold_note_col, "")).strip()
                        if not s_hold_note:
                            s_hold_note = ongoing_hold_map.get((str(wid).strip().upper(), raw_step), "")
                    
                    w_tech_str = extract_wafer_tech(w_group, tech_col_og)
                    target_denom = get_total_target_steps(w_tech_str, w_group, step_col)

                    sub_steps = [clean_step(x) for x in w_group[step_col] if "." in clean_step(x)]
                    has_sub_route = len(sub_steps) > 0
                    
                    if "." in raw_step:
                        parts = raw_step.split(".")
                        curr_main_val = int(re.findall(r'\d+', parts[0])[0]) if re.findall(r'\d+', parts[0]) else 0
                        wip_step_no = f"{curr_main_val}/92 (Sub: {parts[1]}/{len(sub_steps)})"
                    elif has_sub_route:
                        curr_main_val = int(re.findall(r'\d+', raw_step)[0]) if re.findall(r'\d+', raw_step) else 0
                        sub_main_str = sub_steps[0].split(".")[0]
                        sub_main_val = int(re.findall(r'\d+', sub_main_str)[0]) if re.findall(r'\d+', sub_main_str) else 0
                        curr_sub_val = len(sub_steps) if curr_main_val > sub_main_val else 0
                        wip_step_no = f"{curr_main_val}/92 (Sub: {curr_sub_val}/{len(sub_steps)})"
                    else:
                        curr_main_val = int(re.findall(r'\d+', raw_step)[0]) if re.findall(r'\d+', raw_step) else 0
                        wip_step_no = f"{curr_main_val}/{target_denom}"
                    
                    wip_data_list.append({
                        "Lot Owner": lot_owner,
                        "ID (Wafer)": wid,
                        "Step": wip_step_no,
                        "Stage Owner": str(active_row.get(owner_col, "")),
                        "Module": str(active_row.get(module_col, "")),
                        "Step Description": str(active_row.get(desc_col, "")),
                        "Process Tool": str(active_row.get(tool_col, active_row.get("Process Tool", ""))),
                        "Recipe": str(active_row.get(recipe_col, active_row.get("Recipe", ""))),
                        "Hold Note": s_hold_note,
                        "_is_hold": (active_fco == "HOLD"),
                        "_raw_step": raw_step,
                        "_avail_steps": [clean_step(x) for x in w_group[step_col].tolist()],
                        "_row_dict": active_row.to_dict()
                    })
            
            if wip_data_list:
                render_ongoing_table_fragment(wip_data_list)
            else:
                st.info("No Ongoing Wafers at this moment.")
        else:
            st.warning("⚠️ Wafer ID column not found in database.")
    else:
        st.error(f"⚠️ 無法連線讀取雲端母表：{conn_status}")
        if st.button("🔄 清除快取並重新連線", key="retry_ongoing_btn"):
            clear_all_caches_and_overrides()
            st.rerun()

# =========================================================================
# 📜 頁籤 2: Wafer History (Hold Note 改為 Action Record，依 Step 號碼對應讀取)
# =========================================================================
with all_tabs[1]:
    st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.5rem;'>Wafer History</div>", unsafe_allow_html=True)
    
    if "history_edit_action" in st.session_state:
        pa = st.session_state.history_edit_action
        del st.session_state["history_edit_action"]

        urls_to_send = []
        local_col_updates = {}
        enc_w_id = requests.utils.quote(str(pa["w_id"]))
        enc_s_no = requests.utils.quote(gas_safe_step(pa["s_no"]))

        multi_defs_h = pa.get("multi_defects")
        mdef_bg_plan_h = None
        img_mode_h = str(pa.get("img_mode") or "overwrite")
        existing_h_imgs = list(pa.get("existing_imgs") or [])
        img_payloads_h = []
        orig_res_cell_h = str(pa["orig_row"].get("Result", "")).strip()

        if multi_defs_h and pa.get("manual_check_res") == "Defect":
            packed_dd_h, opt_res_h, mdef_bg_plan_h, mdef_has_uploads_h = prepare_multi_defect_submission(multi_defs_h)
            eff_def_desc_h = packed_dd_h
            if opt_res_h != orig_res_cell_h:
                local_col_updates["Result"] = opt_res_h
                if not mdef_has_uploads_h:
                    safe_res_h = opt_res_h if opt_res_h != "" else " "
                    urls_to_send.append(
                        f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name=Result&new_value={requests.utils.quote(safe_res_h)}"
                    )
                    mdef_bg_plan_h = None
        else:
            eff_def_desc_h = pa.get("defect_desc", "")
            uploaded_files_h = pa.get("imgs") or []
            if not isinstance(uploaded_files_h, list):
                uploaded_files_h = [uploaded_files_h]
            opt_data_urls_h = []
            if img_mode_h != "clear":
                for f_up in uploaded_files_h:
                    if f_up is not None:
                        rb = f_up.getvalue()
                        if rb:
                            m_t = getattr(f_up, "type", "") or "image/png"
                            img_payloads_h.append((rb, m_t))
                            opt_data_urls_h.append(f"data:{m_t};base64,{base64.b64encode(rb).decode('ascii')}")

            if img_mode_h == "clear" and existing_h_imgs:
                local_col_updates["Result"] = ""
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name=Result&new_value=%20")
            elif opt_data_urls_h:
                if img_mode_h == "append":
                    local_col_updates["Result"] = join_result_image_urls(existing_h_imgs + opt_data_urls_h)
                else:
                    local_col_updates["Result"] = join_result_image_urls(opt_data_urls_h)

        tw_tz_h = datetime.timezone(datetime.timedelta(hours=8))
        now_h_str = datetime.datetime.now(tw_tz_h).strftime("%Y-%m-%d %H:%M:%S")
        spc_grp_h = str(pa.get("spc_group") or "").strip()
        spc_metrics_h = compute_spc_5pt_metrics(pa.get("spc_5pts")) if spc_grp_h else None

        new_spc = str(pa["spc"]).strip()
        spc_payload_hist = None
        if spc_metrics_h is not None:
            pts_f_h, avg_auto_h, unif_auto_h = spc_metrics_h
            orig_spc_prev = str(pa["orig_row"].get("SPC data", "")).strip()
            if not new_spc or new_spc == orig_spc_prev:
                new_spc = avg_auto_h
            cand_fco_t = str(pa.get("fco") or "").strip()
            rec_time_h = format_spc_time_str(cand_fco_t if _ppt_parse_dt(cand_fco_t) is not None else now_h_str)
            _upsert_local_spc_viewer_df(
                spc_group=spc_grp_h,
                time_str=rec_time_h,
                wafer_id=pa["w_id"],
                pts_5=pts_f_h,
                avg_str=avg_auto_h,
                unif_str=unif_auto_h,
                recipe_str=pa["recipe"],
            )
            spc_payload_hist = {
                "action": "update_spc_viewer",
                "group": spc_grp_h,
                "time": rec_time_h,
                "wafer_id": str(pa["w_id"]).strip(),
                "pt_1": pts_f_h[0],
                "pt_2": pts_f_h[1],
                "pt_3": pts_f_h[2],
                "pt_4": pts_f_h[3],
                "pt_5": pts_f_h[4],
                "avg": float(avg_auto_h),
                "unif": float(unif_auto_h),
                "recipe": str(pa["recipe"]).strip(),
            }

        for col_name in ["SPC data", "Comments", "備註"]:
            if col_name in pa["orig_row"]:
                orig_val = str(pa["orig_row"].get(col_name, "")).strip()
                if new_spc != orig_val:
                    local_col_updates[col_name] = new_spc
                    safe_val = new_spc if new_spc != "" else " "
                    urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={requests.utils.quote(col_name)}&new_value={requests.utils.quote(safe_val)}")

        # 歷史資料事後補登：支援任意站點手動指定 Pass / Defect (或清除判定)，若具備完整 SPC 規格與數據則自動計算 Pass / OOC
        spc_res_col_h_save = next(
            (k for k in pa["orig_row"].keys() if str(k).strip().lower() in ("spc result", "spc_result")),
            "SPC Result",
        )
        tgt_k_h = next((k for k in pa["orig_row"].keys() if str(k).strip().lower() == "target"), "Target")
        ucl_k_h = next((k for k in pa["orig_row"].keys() if str(k).strip().lower() == "ucl"), "UCL")
        lcl_k_h = next((k for k in pa["orig_row"].keys() if str(k).strip().lower() == "lcl"), "LCL")
        auto_spc_res_h = evaluate_spc_result_value(
            new_spc,
            spc_grp_h,
            pa["orig_row"].get(tgt_k_h, ""),
            pa["orig_row"].get(ucl_k_h, ""),
            pa["orig_row"].get(lcl_k_h, ""),
        )
        orig_spc_res_h = str(pa["orig_row"].get(spc_res_col_h_save, "")).strip()
        manual_res_h = pa.get("manual_check_res")
        desired_spc_res_h = orig_spc_res_h

        if manual_res_h == "Defect":
            desired_spc_res_h = "Defect"
        elif auto_spc_res_h:
            desired_spc_res_h = auto_spc_res_h
        elif manual_res_h == "Pass":
            desired_spc_res_h = "Pass"
        elif manual_res_h == "__CLEAR__":
            desired_spc_res_h = ""
        elif spc_grp_h and not new_spc and orig_spc_res_h.upper() in ("PASS", "OOC"):
            desired_spc_res_h = ""

        if desired_spc_res_h != orig_spc_res_h:
            local_col_updates[spc_res_col_h_save] = desired_spc_res_h
            safe_res_v = desired_spc_res_h if desired_spc_res_h != "" else " "
            urls_to_send.append(
                f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}"
                f"&column_name={requests.utils.quote(spc_res_col_h_save)}&new_value={requests.utils.quote(safe_res_v)}"
            )

        dd_col_h = find_defect_desc_col(pa["orig_row"].keys()) or "Defect Description"
        fields = {
            "Process Tool": pa["tool"],
            "Recipe": pa["recipe"],
            "Check point": pa["cp"],
            "Check out Time": pa.get("fco", ""),
            dd_col_h: eff_def_desc_h,
        }
        if "rework_cnt" in pa:
            rw_col_h_save = pa.get("rework_col") or find_rework_col(pa["orig_row"].keys()) or "Rework次數"
            fields[rw_col_h_save] = pa.get("rework_cnt", "")
        for f_name, f_val in fields.items():
            orig_val = str(pa["orig_row"].get(f_name, "")).strip()
            new_v_str = str(f_val).strip()
            if new_v_str != orig_val:
                local_col_updates[f_name] = new_v_str
                safe_val = new_v_str if new_v_str != "" else " "
                urls_to_send.append(f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={requests.utils.quote(f_name)}&new_value={requests.utils.quote(safe_val)}")

        raw_tlog_files_h = pa.get("tool_logs") or []
        if not isinstance(raw_tlog_files_h, list):
            raw_tlog_files_h = [raw_tlog_files_h]
        tool_log_payloads_h = []
        for f_tl in raw_tlog_files_h:
            if f_tl is not None:
                tb = f_tl.getvalue()
                if tb:
                    tool_log_payloads_h.append((
                        getattr(f_tl, "name", "tool_log.dat") or "tool_log.dat",
                        getattr(f_tl, "type", "") or "application/octet-stream",
                        tb,
                    ))

        if urls_to_send or img_payloads_h or mdef_bg_plan_h is not None or spc_payload_hist is not None or tool_log_payloads_h:
            if local_col_updates:
                _apply_optimistic_route_and_log_patch(
                    w_id=pa["w_id"],
                    s_no=pa["s_no"],
                    col_updates=local_col_updates,
                )
            if tool_log_payloads_h:
                tf_h, sf_h, lf_h, wf_h = resolve_tool_log_folder_path(pa["tool"], pa["s_no"], pa["w_id"])
                names_preview_h = "、".join(x[0] for x in tool_log_payloads_h)
                _apply_optimistic_route_and_log_patch(
                    w_id=pa["w_id"],
                    s_no=pa["s_no"],
                    action_name="Tool Log",
                    comment_str=f"[Tool Log] ⏳ 正在背景歸檔至 Lot Action - Tool Log / {tf_h} / {sf_h} / {lf_h} / {wf_h} ({names_preview_h})",
                    now_str=now_h_str,
                )

            def _bg_hist_edit_job(
                u_list=list(urls_to_send),
                img_pls=list(img_payloads_h),
                mdef_plan=mdef_bg_plan_h,
                mode_img=img_mode_h,
                ex_imgs=list(existing_h_imgs),
                ew=enc_w_id,
                es=enc_s_no,
                spc_pl=spc_payload_hist,
                tlog_pls=list(tool_log_payloads_h),
                t_str_snap=str(pa["tool"]),
                s_str_snap=str(pa["s_no"]),
                w_str_snap=str(pa["w_id"]),
                now_snap=now_h_str,
            ):
                final_urls = list(u_list)
                if mdef_plan is not None:
                    merged_tagged_h = resolve_multi_defect_cloud_result_str(mdef_plan)
                    safe_m_res_h = merged_tagged_h if merged_tagged_h != "" else " "
                    final_urls.insert(
                        0,
                        f"{MY_ORGANIZATION_GAS_URL}?wafer_id={ew}&step_no={es}&column_name=Result&new_value={requests.utils.quote(safe_m_res_h)}",
                    )
                elif img_pls:
                    new_cloud_urls = upload_image_bytes_list_to_freeimage(img_pls)
                    if new_cloud_urls:
                        if mode_img == "append":
                            keep_http = [u for u in ex_imgs if u.lower().startswith(("http://", "https://"))]
                            merged_str = join_result_image_urls(keep_http + new_cloud_urls)
                        else:
                            merged_str = join_result_image_urls(new_cloud_urls)
                        final_urls.insert(
                            0,
                            f"{MY_ORGANIZATION_GAS_URL}?wafer_id={ew}&step_no={es}&column_name=Result&new_value={requests.utils.quote(merged_str)}",
                        )
                err_parts = []
                if tlog_pls:
                    tl_res = upload_tool_log_files_to_gas_drive(tlog_pls, t_str_snap, s_str_snap, w_str_snap)
                    if tl_res.get("uploaded"):
                        tl_comment = pack_tool_log_action_record(
                            tl_res["folder_path"], tl_res["uploaded"], tl_res.get("folder_url", "")
                        )
                        _replace_optimistic_tool_log_entry(w_str_snap, s_str_snap, now_snap, tl_comment)
                        final_urls.append(
                            f"{MY_ORGANIZATION_GAS_URL}?wafer_id={ew}&step_no={es}&action=Tool%20Log"
                            f"&comment={requests.utils.quote(tl_comment)}&time={requests.utils.quote(now_snap)}"
                        )
                    if tl_res.get("errors"):
                        err_parts.extend(tl_res["errors"])

                if final_urls:
                    u_err = _run_sequential_gas_urls(final_urls)
                    if u_err:
                        err_parts.append(u_err)
                if spc_pl is not None:
                    r_spc = requests.post(MY_ORGANIZATION_GAS_URL, json=spc_pl, timeout=30)
                    if not (r_spc.status_code == 200 and "Success" in r_spc.text):
                        err_parts.append(f"SPC Viewer 補登失敗 ({r_spc.status_code}): {r_spc.text[:140]}")
                return " | ".join(err_parts)

            aff_list_h = ["route_template"]
            if spc_payload_hist is not None:
                aff_list_h.append("SPC Viewer")
            if tool_log_payloads_h:
                aff_list_h.append("wafer_status")
            enqueue_background_cloud_job(
                f"History Edit {pa['w_id']} Step {pa['s_no']}",
                _bg_hist_edit_job,
                affected_sheets=tuple(aff_list_h),
            )
            st.session_state._instant_toast_msg = f"已即時更新 {pa['w_id']} (Step {pa['s_no']}) 資料（背景同步雲端中）"
            st.rerun()
        else:
            st.session_state._instant_toast_msg = "未偵測到欄位變更"
            st.rerun()
    
    if st.session_state.get("_pending_sync_history_wid"):
        st.session_state.search_wafer_id_history = st.session_state._pending_sync_history_wid
        st.session_state._pending_sync_history_wid = None

    col_input1, col_input2 = st.columns([3, 1], vertical_alignment="bottom")
    with col_input1: 
        search_id = st.text_input("Please Key in Wafer ID", key="search_wafer_id_history")
    with col_input2:
        if st.button("Refresh Data", use_container_width=True, key="history_refresh"):
            clear_all_caches_and_overrides()
            st.rerun()

    df_route, route_status = fetch_route_data_via_csv("route_template")
    df_logs, log_status = fetch_route_data_via_csv("wafer_status")
    if df_logs.empty and log_status != "Connected":
        st.warning(f"⚠️ 歷史紀錄分頁 (`wafer_status`) 讀取異常：{log_status}")
    
    if df_route.empty:
        st.error(f"⚠️ 無法連線讀取雲端母表：{route_status}")
    elif search_id:
        wafer_col_list = [c for c in df_route.columns if "Wafer" in c or "wafer" in c]
        if wafer_col_list:
            actual_string_col = wafer_col_list[0]
            filtered_route = df_route[df_route[actual_string_col].astype(str).str.strip().str.upper() == search_id.strip().upper()]
        else:
            filtered_route = df_route
            
        if not filtered_route.empty:
            display_route = filtered_route.copy().reset_index(drop=True)
            step_col_hist = next((c for c in display_route.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
            if step_col_hist in display_route.columns:
                display_route[step_col_hist] = display_route[step_col_hist].apply(clean_step)
            display_route = enrich_route_df_spc_results(display_route)

            original_display_route = display_route.copy()

            hn_col_main = find_mother_record_col(display_route.columns)
            if not hn_col_main:
                display_route["Action Record"] = ""
                hn_col_main = "Action Record"

            # 依 Step 號碼從 wafer_status 讀取所有最新 Action Record (包含 SKIP 備註、HOLD 原因等)
            if not df_logs.empty:
                step_rec_map = build_step_action_record_map(df_logs, search_id)
                for idx, r in display_route.iterrows():
                    s_clean = clean_step(r.get(step_col_hist, ""))
                    if s_clean in step_rec_map:
                        display_route.at[idx, hn_col_main] = step_rec_map[s_clean]
            
            wip_row_idx = 0
            wip_is_hold = False
            fco_col_hist = next((c for c in display_route.columns if "check out" in str(c).lower()), "Check out Time")
            has_scrap = False
            for idx, row in display_route.iterrows():
                co_val = str(row.get(fco_col_hist, "")).strip().upper()
                if co_val == "SCRP":
                    has_scrap = True
                    break
            
            if not has_scrap:
                for idx, row in display_route.iterrows():
                    co_val = str(row.get(fco_col_hist, "")).strip().upper()
                    if co_val in ["", "NAN", "INPR", "HOLD", "BANK"]:
                        wip_row_idx = idx
                        if co_val == "HOLD":
                            wip_is_hold = True
                        break

            target_cols_order = [
                "step", "stage owner", "step description", "process tool", "recipe", 
                "check point", "spc data", "result", "check out time", "rework次數", "q time", 
                "spc group", "target", "ucl", "lcl", "spc result", "defect description"
            ]
            final_cols = []
            for tgt in target_cols_order:
                for c in display_route.columns:
                    if str(c).strip().lower() == tgt:
                        final_cols.append(c)
                        break

            rw_col_hist_main = find_rework_col(display_route.columns)
            if rw_col_hist_main and rw_col_hist_main not in final_cols:
                if "Check out Time" in final_cols:
                    final_cols.insert(final_cols.index("Check out Time") + 1, rw_col_hist_main)
                else:
                    final_cols.append(rw_col_hist_main)

            if hn_col_main and hn_col_main not in final_cols:
                final_cols.append(hn_col_main)

            # 若該晶圓曾發生 Rework，於 Wafer History 頂部自動呈現 Rework 歷史紀錄摘要卡
            rw_events_banner = []
            if not df_logs.empty:
                lw_c_b = [c for c in df_logs.columns if "Wafer" in c or "wafer" in c or "晶圓" in c]
                ls_c_b = next((c for c in df_logs.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
                la_c_b = next((c for c in df_logs.columns if str(c).strip().lower() == "action"), "Action")
                lt_c_b = next((c for c in df_logs.columns if "check out" in str(c).lower()), "Check out Time")
                lr_c_b = find_log_record_col(df_logs.columns)
                lrw_c_b = find_rework_col(df_logs.columns)
                if lw_c_b and la_c_b in df_logs.columns:
                    sub_rw_logs = df_logs[
                        (df_logs[lw_c_b[0]].astype(str).str.strip().str.upper() == search_id.strip().upper())
                        & (df_logs[la_c_b].astype(str).str.strip().str.upper() == "REWORK")
                    ]
                    for _, rwl in sub_rw_logs.iterrows():
                        st_b = clean_step(rwl.get(ls_c_b, ""))
                        tm_b = str(rwl.get(lt_c_b, "")).strip()
                        rc_b = str(rwl.get(lr_c_b, "")).strip()
                        cnt_b = str(rwl.get(lrw_c_b, "")).strip() if lrw_c_b else ""
                        cnt_badge = f" (Rework次數: {html_lib.escape(cnt_b)})" if cnt_b else ""
                        rw_events_banner.append(
                            f"<div style='margin:3px 0; font-size:13.5px;'>"
                            f"<span style='color:#d9480f; font-weight:bold;'>🔄 Step {html_lib.escape(st_b)}</span>"
                            f" ｜ <span style='color:#495057;'>{html_lib.escape(tm_b)}</span>"
                            f"{cnt_badge} — <b>{html_lib.escape(rc_b)}</b></div>"
                        )
            max_mother_rw = (
                max([parse_rework_int(v) for v in display_route[rw_col_hist_main].tolist()] or [0])
                if rw_col_hist_main and rw_col_hist_main in display_route.columns
                else 0
            )
            if rw_events_banner or max_mother_rw > 0:
                hdr_stat = (
                    f"共 {len(rw_events_banner)} 筆 Rework 紀錄 ｜ 單站最高 Rework次數: {max_mother_rw}"
                    if rw_events_banner
                    else f"單站最高 Rework次數: {max_mother_rw}"
                )
                st.markdown(
                    f"<div style='background-color:#fff4e6; border-left:4px solid #fd7e14; padding:10px 15px; border-radius:5px; margin-bottom:10px;'>"
                    f"<div style='font-weight:bold; color:#d9480f; font-size:14.5px; margin-bottom:3px;'>🔄 Wafer Rework 歷史總覽 ({html_lib.escape(hdr_stat)})</div>"
                    f"{''.join(rw_events_banner)}"
                    f"</div>",
                    unsafe_allow_html=True,
                )

            tech_col_hist = find_tech_col(display_route.columns)
            if tech_col_hist and tech_col_hist not in final_cols:
                final_cols.append(tech_col_hist)

            est_col_hist = find_est_ship_col(display_route.columns)
            if est_col_hist and est_col_hist not in final_cols:
                final_cols.append(est_col_hist)
                        
            display_route_show = normalize_df_result_col_for_preview(display_route[final_cols])

            render_wafer_history_fragment(
                search_id,
                display_route_show,
                wip_row_idx,
                has_scrap,
                wip_is_hold,
                original_display_route,
                display_route,
                hn_col_main,
                df_logs
            )
        else:
            st.warning(f"找不到 Wafer ID `{search_id}` 的歷史資料。")
    else:
        st.info("請先於上方搜尋欄輸入特定 Wafer ID 並從表格中選擇特定站點。")

# =========================================================================
# 📤 頁籤 3: Upload New Wafer
# =========================================================================
with all_tabs[2]:
    st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.5rem;'>Upload New Wafer</div>", unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("**1. 使用內建製程範本建立 (Built-in Route Templates)**")
        tp_c1, tp_c2 = st.columns([2.2, 1.8], vertical_alignment="center")
        with tp_c1:
            tpl_choice = st.radio(
                "選擇製程範本：",
                ["有正面製程 (TSV1.5 - 116 站)", "無正面製程 (TSV1.5 - 101 站，無 Step 4~18)"],
                horizontal=True,
                key="upload_tpl_radio"
            )
        with tp_c2:
            dl_c1, dl_c2 = st.columns(2)
            df_dl_with = load_builtin_template_df("with_fs")
            df_dl_no = load_builtin_template_df("no_fs")
            with dl_c1:
                st.download_button(
                    "⬇️ 下載有正面範本",
                    data=df_dl_with.to_csv(index=False).encode("utf-8-sig"),
                    file_name="TSV1.5_有正面製程_空白範本.csv",
                    mime="text/csv",
                    use_container_width=True
                )
            with dl_c2:
                st.download_button(
                    "⬇️ 下載無正面範本",
                    data=df_dl_no.to_csv(index=False).encode("utf-8-sig"),
                    file_name="TSV1.5_無正面製程_空白範本.csv",
                    mime="text/csv",
                    use_container_width=True
                )

        st.caption("以下資訊可自由選填（留空則在下方預覽表格維持空白，亦可於下方表格逐格修改；Wafer ID 若用逗號分隔可一次展開多片晶圓）：")
        in_c1, in_c2, in_c3, in_c4, in_c5 = st.columns([1.6, 1.2, 1.2, 1.4, 1.0])
        with in_c1:
            in_wafer_ids = st.text_input("Wafer ID (可逗號分隔多片)", value="", placeholder="例如: Lot11-01A1, Lot11-02B2")
        with in_c2:
            in_shuttle = st.text_input("Shuttle Name (可留空)", value="", placeholder="例如: T18-C15A")
        with in_c3:
            in_lot_prod = st.text_input("Lot / Product Type (可留空)", value="", placeholder="例如: B/S TSV Lot11")
        with in_c4:
            in_customer = st.text_input("團隊 Customer (可留空)", value="", placeholder="例如: 某某團隊")
        with in_c5:
            in_tech_val = st.text_input("Tech.", value="TSV1.5")

        btn_load1, btn_load2 = st.columns([4, 1])
        with btn_load1:
            if st.button("載入範本至下方編輯表 (Load Template to Editor)", type="secondary", use_container_width=True):
                tpl_key = "with_fs" if "有正面製程" in tpl_choice else "no_fs"
                base_tpl = load_builtin_template_df(tpl_key)
                wids_parsed = [w.strip() for w in re.split(r'[,\n;]+', in_wafer_ids) if w.strip()]
                if not wids_parsed:
                    wids_parsed = [""]

                frames = []
                for w_id_item in wids_parsed:
                    sub_df = base_tpl.copy()
                    sub_df["Wafer ID"] = w_id_item
                    sub_df["Shuttle Name"] = in_shuttle.strip()
                    sub_df["Product Type"] = in_lot_prod.strip()
                    sub_df["Customer"] = in_customer.strip()
                    if "Tech." in sub_df.columns:
                        sub_df["Tech."] = in_tech_val.strip()
                    if not sub_df.empty and "Check out Time" in sub_df.columns:
                        sub_df.at[sub_df.index[0], "Check out Time"] = "BANK"
                    frames.append(sub_df)

                st.session_state.upload_working_df = pd.concat(frames, ignore_index=True)
                st.session_state.upload_editor_ver += 1
                st.rerun()
        with btn_load2:
            if st.button("清空編輯表", use_container_width=True):
                st.session_state.upload_working_df = None
                st.session_state.last_uploaded_file_sig = None
                st.session_state.upload_editor_ver += 1
                st.rerun()

    with st.expander("📂 或從電腦上傳自訂 .csv 檔案 (Upload Custom CSV)", expanded=(st.session_state.upload_working_df is None)):
        uploaded_file = st.file_uploader("Only .csv", type=["csv"], key="custom_csv_uploader")
        if uploaded_file is not None:
            file_sig = f"{uploaded_file.name}_{uploaded_file.size}"
            if st.session_state.last_uploaded_file_sig != file_sig:
                try:
                    raw_bytes = uploaded_file.getvalue()
                    try:
                        df_upload = pd.read_csv(StringIO(raw_bytes.decode("utf-8-sig")), dtype=str).fillna("")
                    except UnicodeDecodeError:
                        df_upload = pd.read_csv(StringIO(raw_bytes.decode("big5")), dtype=str).fillna("")

                    upload_wafer_col = next((c for c in df_upload.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
                    upload_fco_col = next((c for c in df_upload.columns if "check out" in str(c).lower()), "Check out Time")
                    if upload_fco_col not in df_upload.columns:
                        df_upload["Check out Time"] = ""
                        upload_fco_col = "Check out Time"
                    if not any(str(c).strip().lower() in ("spc group", "spc_group") for c in df_upload.columns):
                        if "Target" in df_upload.columns:
                            df_upload.insert(list(df_upload.columns).index("Target"), "SPC Group", "")
                        else:
                            df_upload["SPC Group"] = ""

                    if upload_wafer_col in df_upload.columns:
                        has_non_empty_wid = any(str(x).strip() != "" for x in df_upload[upload_wafer_col])
                        if has_non_empty_wid:
                            for _, group in df_upload.groupby(upload_wafer_col, sort=False):
                                if not group.empty:
                                    df_upload.at[group.index[0], upload_fco_col] = "BANK"
                        elif not df_upload.empty:
                            df_upload.at[df_upload.index[0], upload_fco_col] = "BANK"

                    st.session_state.upload_working_df = df_upload
                    st.session_state.last_uploaded_file_sig = file_sig
                    st.session_state.upload_editor_ver += 1
                except Exception as e:
                    st.error(f"Failed to parse file: {str(e)}")

    if st.session_state.get("upload_direct_submit_pending") and st.session_state.upload_working_df is not None:
        st.session_state.upload_direct_submit_pending = False
        final_submit_df = st.session_state.upload_working_df.fillna("").copy()
        upload_wafer_col = next((c for c in final_submit_df.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
        if upload_wafer_col in final_submit_df.columns and any(str(w).strip() == "" for w in final_submit_df[upload_wafer_col]):
            st.error("⚠️ 偵測到尚有空白的 `Wafer ID`！請先填妥 Wafer ID 後再上傳。")
        else:
            upload_fco_col = next((c for c in final_submit_df.columns if "check out" in str(c).lower()), "Check out Time")
            if upload_wafer_col in final_submit_df.columns and upload_fco_col in final_submit_df.columns:
                for _, grp in final_submit_df.groupby(upload_wafer_col, sort=False):
                    if not grp.empty and str(final_submit_df.at[grp.index[0], upload_fco_col]).strip() == "":
                        final_submit_df.at[grp.index[0], upload_fco_col] = "BANK"

            with st.spinner("Uploading to Cloud Route Template..."):
                payload = {"action": "bulk_upload", "data": final_submit_df.to_dict(orient="records")}
                try:
                    res = requests.post(MY_ORGANIZATION_GAS_URL, json=payload, timeout=300)
                    if res.status_code == 200 and "Success" in res.text:
                        st.session_state.upload_working_df = None
                        st.session_state.last_uploaded_file_sig = None
                        st.session_state.upload_editor_ver += 1
                        clear_all_caches_and_overrides()
                        st.session_state._instant_toast_msg = "✅ 新晶圓製程已成功上傳至雲端母表！"
                        st.rerun()
                    else:
                        st.error(f"Upload failed: {res.text}")
                except Exception as e:
                    st.error(f"Network error: {e}")

    if st.session_state.upload_working_df is not None:
        st.markdown("---")
        st.markdown("**2. 預覽與編輯上傳內容（直接按住左側 `⠿` 上下拖曳移動步驟、點擊右側 `+上` / `+下` 插入步驟，或直接點擊儲存格修改）**")
        render_inline_upload_route_editor(st.session_state.upload_working_df)

# =========================================================================
# 📦 頁籤 4: Bank Wafers
# =========================================================================
with all_tabs[3]:
    df_route_bank, conn_status_bank = fetch_route_data_via_csv("route_template")
    
    if not df_route_bank.empty:
        wafer_col = next((c for c in df_route_bank.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
        step_col = next((c for c in df_route_bank.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
        shuttle_col = next((c for c in df_route_bank.columns if "shuttle" in str(c).lower()), "Shuttle Name")
        owner_col = next((c for c in df_route_bank.columns if "owner" in str(c).lower()), "Stage Owner")
        team_col = next((c for c in df_route_bank.columns if "customer" in str(c).lower()), "Customer")
        fco_col = next((c for c in df_route_bank.columns if "check out" in str(c).lower()), "Check out Time")
        comment_col = next((c for c in df_route_bank.columns if str(c).strip().lower() in ["comments", "備註", "comment"]), "Comments")
        
        if wafer_col in df_route_bank.columns:
            banked_wafers = []
            for wid, w_group in df_route_bank.groupby(wafer_col, sort=False):
                if not str(wid).strip():
                    continue
                w_group = w_group.reset_index(drop=True)
                has_scrap = False
                is_banked = False
                bank_step_no, bank_comment = "", ""
                
                rep_owner = ""
                rep_team = ""
                for _, r in w_group.iterrows():
                    raw_s = clean_step(r.get(step_col, ""))
                    if raw_s == "1":
                        rep_owner = str(r.get(owner_col, "")).strip()
                        rep_team = str(r.get(team_col, "")).strip()
                        break
                if not rep_owner:
                    rep_owner = extract_first_non_empty(w_group, owner_col)
                if not rep_team:
                    rep_team = extract_first_non_empty(w_group, team_col)
                
                for _, row in w_group.iterrows():
                    fco = str(row.get(fco_col, "")).strip().upper()
                    if fco == "SCRP":
                        has_scrap = True
                        break
                        
                if not has_scrap:
                    for _, row in w_group.iterrows():
                        fco = str(row.get(fco_col, "")).strip().upper()
                        if fco in ["", "NAN", "INPR", "HOLD", "BANK"]:
                            if fco == "BANK":
                                is_banked = True
                                bank_step_no = clean_step(row.get(step_col, ""))
                                bank_comment = str(row.get(comment_col, ""))
                            break
                            
                if is_banked:
                    sh_val = extract_first_non_empty(w_group, shuttle_col)
                    sh_disp = sh_val if sh_val else "No Shuttle"
                    lot_tag = extract_lot_id_tag(wid)
                    lot_sort = int(re.findall(r'\d+', lot_tag)[0]) if re.findall(r'\d+', lot_tag) else 999999

                    banked_wafers.append({
                        "Select": False, 
                        "Shuttle Name": sh_val, 
                        "_Shuttle_Key": sh_disp,
                        "_Lot_Tag": lot_tag,
                        "_Lot_Sort": lot_sort,
                        "Owner": rep_owner, 
                        "團隊": rep_team, 
                        "ID (Wafer)": str(wid).strip(),
                        "Bank 停留站點": f"第 {bank_step_no} 步", 
                        "_Raw_Step": bank_step_no, 
                        "備註": bank_comment
                    })

            render_bank_wafers_top_fragment(banked_wafers)
                
            st.markdown("---")
            st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.5rem;'>Shuttle Wafer Status</div>", unsafe_allow_html=True)
            
            def get_lot_number(wid):
                match = re.search(r'lot(\d+)', str(wid).lower())
                return int(match.group(1)) if match else 999999
                
            df_route_bank['_lot_num'] = df_route_bank[wafer_col].apply(get_lot_number)
            df_route_bank = df_route_bank.sort_values(by=['_lot_num', wafer_col])

            shuttle_agg = {}
            for wid, w_group in df_route_bank.groupby(wafer_col, sort=False):
                if not str(wid).strip():
                    continue
                w_group = w_group.reset_index(drop=True)
                sh_name = extract_first_non_empty(w_group, shuttle_col)
                if not sh_name:
                    continue

                total_steps = len(w_group)
                has_scrap = False
                is_banked = False
                wip_idx = total_steps

                for _, row in w_group.iterrows():
                    if str(row.get(fco_col, "")).strip().upper() == "SCRP":
                        has_scrap = True
                        break
                if has_scrap:
                    continue

                for idx, row in w_group.iterrows():
                    fco = str(row.get(fco_col, "")).strip().upper()
                    if fco in ["", "NAN", "INPR", "HOLD", "BANK"]:
                        wip_idx = idx
                        if fco == "BANK":
                            is_banked = True
                        break

                if sh_name not in shuttle_agg:
                    rep_owner, rep_team = "", ""
                    for _, r in w_group.iterrows():
                        if clean_step(r.get(step_col, "")) == "1":
                            rep_owner = str(r.get(owner_col, "")).strip()
                            rep_team = str(r.get(team_col, "")).strip()
                            break
                    if not rep_owner:
                        rep_owner = extract_first_non_empty(w_group, owner_col)
                    if not rep_team:
                        rep_team = extract_first_non_empty(w_group, team_col)
                    shuttle_agg[sh_name] = {
                        "owner": rep_owner,
                        "team": rep_team,
                        "lots": [],
                        "inpr": 0,
                        "bank": 0,
                        "shipped": 0
                    }
                else:
                    if not shuttle_agg[sh_name]["team"]:
                        shuttle_agg[sh_name]["team"] = extract_first_non_empty(w_group, team_col)

                l_tag = extract_lot_id_tag(wid)
                if l_tag and l_tag not in shuttle_agg[sh_name]["lots"]:
                    shuttle_agg[sh_name]["lots"].append(l_tag)

                if is_banked:
                    shuttle_agg[sh_name]["bank"] += 1
                elif wip_idx == total_steps:
                    shuttle_agg[sh_name]["shipped"] += 1
                else:
                    shuttle_agg[sh_name]["inpr"] += 1

            summary_data = []
            for sh_name, st_info in shuttle_agg.items():
                tot_c = st_info["inpr"] + st_info["bank"] + st_info["shipped"]
                if tot_c > 0:
                    summary_data.append({
                        "Shuttle Name": sh_name,
                        "Lot ID": " / ".join(st_info["lots"]),
                        "Owner": st_info["owner"],
                        "團隊": st_info["team"],
                        "INPR (在製中)": st_info["inpr"],
                        "Bank (入庫)": st_info["bank"],
                        "Shipped (已出貨)": st_info["shipped"],
                        "Total (總計)": tot_c
                    })
            
            if summary_data:
                df_summary = pd.DataFrame(summary_data)
                sw_panel_h = min(max(len(df_summary) * 35 + 44, 340), 480)
                sw_tbl_col, sw_chart_col = st.columns([4.75, 5.25], gap="medium")

                with sw_tbl_col:
                    st.dataframe(
                        df_summary,
                        hide_index=True,
                        use_container_width=True,
                        height=sw_panel_h,
                    )

                with sw_chart_col:
                    stock_chart_items = []
                    max_single_bar = 0
                    for s_it in summary_data:
                        sh_nm = str(s_it.get("Shuttle Name", "")).strip()
                        lot_nm = str(s_it.get("Lot ID", "")).strip()
                        x_lbl = f"{sh_nm}<br>({lot_nm})" if lot_nm else sh_nm
                        v_stock = int(pd.to_numeric(s_it.get("Bank (入庫)", 0), errors="coerce") or 0)
                        v_wip = int(pd.to_numeric(s_it.get("INPR (在製中)", 0), errors="coerce") or 0)
                        v_ship = int(pd.to_numeric(s_it.get("Shipped (已出貨)", 0), errors="coerce") or 0)
                        v_tot = int(pd.to_numeric(s_it.get("Total (總計)", 0), errors="coerce") or (v_stock + v_wip + v_ship))
                        max_single_bar = max(max_single_bar, v_stock, v_wip, v_ship)
                        stock_chart_items.append({
                            "x_label": x_lbl,
                            "shuttle": sh_nm,
                            "lot": lot_nm,
                            "owner": str(s_it.get("Owner", "")).strip(),
                            "team": str(s_it.get("團隊", "")).strip(),
                            "stock": v_stock,
                            "wip": v_wip,
                            "ship": v_ship,
                            "total": v_tot,
                        })

                    # Y 軸刻度對齊參考圖：間距為 2，上限為大於最大值之偶數 (至少 12)
                    y_top_even = max(12, ((max_single_bar // 2) + 1) * 2)
                    stock_payload_json = json.dumps(
                        {"items": stock_chart_items, "y_max": y_top_even},
                        ensure_ascii=False,
                    )

                    shuttle_stock_html = f"""
                    <!DOCTYPE html>
                    <html>
                    <head>
                    <meta charset="utf-8">
                    <script src="https://cdn.plot.ly/plotly-2.32.0.min.js"></script>
                    <style>
                        * {{ box-sizing: border-box; font-family: 'Calibri', 'Microsoft JhengHei', sans-serif; }}
                        html, body {{ margin: 0; padding: 0; background: transparent; overflow: hidden; }}
                        .stk-card {{
                            width: 100%;
                            height: {sw_panel_h}px;
                            border: 1px solid #e6eaf1;
                            border-radius: 8px;
                            background: #ffffff;
                            padding: 10px 14px 10px 10px;
                            display: flex;
                            flex-direction: column;
                        }}
                        .stk-title {{
                            text-align: center;
                            font-size: 20px;
                            font-weight: 500;
                            color: #595959;
                            line-height: 1.25;
                            padding-bottom: 4px;
                            flex-shrink: 0;
                            letter-spacing: 0.2px;
                        }}
                        #stk_plot_div {{
                            width: 100%;
                            flex: 1;
                            min-height: 0;
                        }}
                        .stk-legend {{
                            display: flex;
                            justify-content: center;
                            align-items: center;
                            gap: 22px;
                            padding-top: 4px;
                            padding-bottom: 2px;
                            flex-shrink: 0;
                            font-size: 13.5px;
                            color: #595959;
                            user-select: none;
                        }}
                        .stk-leg-item {{
                            display: inline-flex;
                            align-items: center;
                            gap: 6px;
                            white-space: nowrap;
                        }}
                        .stk-leg-box {{
                            width: 11px;
                            height: 11px;
                            display: inline-block;
                            flex-shrink: 0;
                        }}
                    </style>
                    </head>
                    <body>
                        <div class="stk-card">
                            <div class="stk-title">Active interposer &nbsp;Lot wafer stock</div>
                            <div id="stk_plot_div"></div>
                            <div class="stk-legend">
                                <span class="stk-leg-item"><span class="stk-leg-box" style="background:#9999ff;"></span><span>Stock</span></span>
                                <span class="stk-leg-item"><span class="stk-leg-box" style="background:#00b050;"></span><span>WIP</span></span>
                                <span class="stk-leg-item"><span class="stk-leg-box" style="background:#ffc000;"></span><span>Ship</span></span>
                            </div>
                        </div>
                    <script>
                    const STK_DATA = {stock_payload_json};
                    const ROWS = STK_DATA.items || [];
                    const Y_MAX = Number(STK_DATA.y_max || 12);
                    let stkRenderedWidth = 0;

                    function esc(s) {{
                        return String(s || '')
                            .replace(/&/g, '&amp;')
                            .replace(/</g, '&lt;')
                            .replace(/>/g, '&gt;');
                    }}

                    function drawStockChart() {{
                        if (typeof Plotly === 'undefined') return;
                        const plotEl = document.getElementById('stk_plot_div');
                        if (!plotEl || plotEl.clientWidth <= 0 || plotEl.clientHeight <= 0) return;
                        stkRenderedWidth = plotEl.clientWidth;

                        const xLabels = ROWS.map(r => r.x_label);

                        const makeHover = (r, catName, val) =>
                            `<b>${{esc(r.shuttle)}}</b> ${{r.lot ? '(' + esc(r.lot) + ')' : ''}}` +
                            `<br>Owner: ${{esc(r.owner || '—')}} ｜ 團隊: ${{esc(r.team || '—')}}` +
                            `<br>${{catName}}: <b>${{val}} 片</b> (Total: ${{r.total}} 片)`;

                        const traceStock = {{
                            x: xLabels,
                            y: ROWS.map(r => Number(r.stock || 0)),
                            name: 'Stock',
                            type: 'bar',
                            visible: true,
                            marker: {{ color: '#9999ff' }},
                            hovertext: ROWS.map(r => makeHover(r, 'Stock (Bank 入庫)', Number(r.stock || 0))),
                            hoverinfo: 'text'
                        }};

                        const traceWip = {{
                            x: xLabels,
                            y: ROWS.map(r => Number(r.wip || 0)),
                            name: 'WIP',
                            type: 'bar',
                            visible: true,
                            marker: {{ color: '#00b050' }},
                            hovertext: ROWS.map(r => makeHover(r, 'WIP (INPR 在製中)', Number(r.wip || 0))),
                            hoverinfo: 'text'
                        }};

                        const traceShip = {{
                            x: xLabels,
                            y: ROWS.map(r => Number(r.ship || 0)),
                            name: 'Ship',
                            type: 'bar',
                            visible: true,
                            marker: {{ color: '#ffc000' }},
                            hovertext: ROWS.map(r => makeHover(r, 'Ship (已出貨)', Number(r.ship || 0))),
                            hoverinfo: 'text'
                        }};

                        const layout = {{
                            barmode: 'group',
                            bargap: 0.32,
                            bargroupgap: 0.14,
                            margin: {{ l: 38, r: 14, t: 10, b: 46 }},
                            xaxis: {{
                                type: 'category',
                                categoryorder: 'array',
                                categoryarray: xLabels,
                                tickangle: 0,
                                tickfont: {{ size: 11, color: '#595959' }},
                                automargin: true,
                                fixedrange: true,
                                showgrid: false,
                                linecolor: '#d9d9d9'
                            }},
                            yaxis: {{
                                range: [0, Y_MAX],
                                tick0: 0,
                                dtick: 2,
                                tickfont: {{ size: 12, color: '#595959' }},
                                automargin: true,
                                fixedrange: true,
                                gridcolor: '#d9d9d9',
                                zeroline: true,
                                zerolinecolor: '#d9d9d9'
                            }},
                            showlegend: false,
                            hovermode: 'closest',
                            plot_bgcolor: '#ffffff',
                            paper_bgcolor: '#ffffff'
                        }};

                        Plotly.react(
                            plotEl,
                            [traceStock, traceWip, traceShip],
                            layout,
                            {{ responsive: true, displaylogo: false, displayModeBar: false }}
                        );
                    }}

                    function initStockObserver() {{
                        drawStockChart();
                        if (typeof ResizeObserver !== 'undefined') {{
                            const ro = new ResizeObserver(() => {{
                                const el = document.getElementById('stk_plot_div');
                                if (el && el.clientWidth > 0 && Math.abs(el.clientWidth - stkRenderedWidth) > 2) {{
                                    drawStockChart();
                                }}
                            }});
                            ro.observe(document.body);
                        }}
                    }}

                    if (typeof Plotly !== 'undefined') {{
                        initStockObserver();
                    }} else {{
                        window.addEventListener('load', initStockObserver);
                    }}
                    </script>
                    </body>
                    </html>
                    """
                    components.html(shuttle_stock_html, height=sw_panel_h + 4, scrolling=False)
            else:
                st.info("尚無有效的 Shuttle 統計資料。")
        else:
            st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.5rem;'>Bank Wafers & Wait Kick-off Wafers</div>", unsafe_allow_html=True)
            st.warning("⚠️ 母表中找不到 Wafer ID 欄位。")
    else:
        st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.5rem;'>Bank Wafers & Wait Kick-off Wafers</div>", unsafe_allow_html=True)
        st.error(f"⚠️ 無法連線讀取雲端母表：{conn_status_bank}")
        if st.button("🔄 清除快取並重新連線", key="retry_bank_btn"):
            clear_all_caches_and_overrides()
            st.rerun()

# =========================================================================
# 📊 頁籤 5: Wafer Overview
# =========================================================================
with all_tabs[4]:
    if "est_ship_update_action" in st.session_state:
        ea = st.session_state.est_ship_update_action
        del st.session_state["est_ship_update_action"]

        _apply_optimistic_route_and_log_patch(
            w_id=ea["w_id"],
            s_no=ea["last_step"],
            col_updates={str(ea["col_name"]): str(ea["new_val"]).strip()},
        )

        enc_w_id = requests.utils.quote(str(ea["w_id"]))
        enc_s_no = requests.utils.quote(gas_safe_step(ea["last_step"]))
        enc_col = requests.utils.quote(str(ea["col_name"]))
        safe_val = ea["new_val"] if str(ea["new_val"]).strip() != "" else " "
        enc_val = requests.utils.quote(safe_val)
        target_url = f"{MY_ORGANIZATION_GAS_URL}?wafer_id={enc_w_id}&step_no={enc_s_no}&column_name={enc_col}&new_value={enc_val}"

        enqueue_background_cloud_job(
            f"Est. Ship Date {ea['w_id']}",
            lambda u=target_url: _run_sequential_gas_urls([u]),
            affected_sheets=("route_template",),
        )
        st.session_state._instant_toast_msg = f"已即時更新 {ea['w_id']} 預計出貨日（背景同步試算表中）"
        st.rerun()

    df_route, conn_status = fetch_route_data_via_csv("route_template")
    
    if not df_route.empty:
        wafer_col = next((c for c in df_route.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
        step_col = next((c for c in df_route.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
        shuttle_col = next((c for c in df_route.columns if "shuttle" in str(c).lower()), "Shuttle Name")
        owner_col = next((c for c in df_route.columns if "owner" in str(c).lower()), "Stage Owner")
        team_col = next((c for c in df_route.columns if "customer" in str(c).lower()), "Customer")
        fco_col = next((c for c in df_route.columns if "check out" in str(c).lower()), "Check out Time")
        desc_col = next((c for c in df_route.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
        est_ship_col = find_est_ship_col(df_route.columns)
        tech_col = find_tech_col(df_route.columns)
        
        if wafer_col in df_route.columns:
            html_table = (
                '<style>'
                '.overview-table { width: 100%; min-width: 1120px; border-collapse: collapse; font-family: sans-serif; font-size: 14px; }'
                '.overview-table th { background-color: #f8f9fa; padding: 12px 10px; border: 1px solid #dee2e6; text-align: left; font-weight: bold; color: #495057; white-space: nowrap; }'
                '.overview-table td { padding: 10px; border: 1px solid #dee2e6; text-align: left; vertical-align: middle; color: #212529; }'
                '.overview-table .merged-cell { text-align: center; vertical-align: middle; font-weight: bold; background-color: #ffffff; color: #0d6efd; white-space: nowrap; }'
                '.overview-table .owner-team-cell { text-align: center; vertical-align: middle; background-color: #ffffff; }'
                '.overview-table td.due-soon-cell { background-color: #fff3cd !important; font-weight: bold !important; }'
                '.overview-table td.overdue-cell { background-color: #fff3cd !important; color: #cc0000 !important; font-weight: bold !important; }'
                '.overview-table td.overdue-cell span:not(.status-dot) { color: #cc0000 !important; }'
                '.prog-wrapper { display: flex; align-items: center; width: 100%; min-width: 180px; }'
                '.prog-container { background-color: #e9ecef; border-radius: 4px; flex-grow: 1; height: 16px; overflow: hidden; }'
                '.prog-bar { background-color: #28a745; height: 100%; border-radius: 4px; transition: width 0.4s ease; }'
                '.prog-text { margin-left: 10px; font-size: 13px; font-weight: 500; min-width: 45px; text-align: right; }'
                '.status-dot { display: inline-block; width: 10px; height: 10px; border-radius: 50%; margin-right: 6px; }'
                '</style>'
                '<div class="rwd-table-scroll"><table class="overview-table">'
                '<tr>'
                '<th>Shuttle Name</th><th>Owner</th><th>團隊</th>'
                '<th style="width: 75px; text-align: center;">已出貨</th>'
                '<th>ID (Wafer)</th>'
                '<th style="white-space: nowrap;">Tech.</th>'
                '<th style="white-space: nowrap;">下線日期</th>'
                '<th style="white-space: nowrap;">預計出貨日</th>'
                '<th>Step</th><th>Status</th>'
                '<th style="width: 220px;">進度條</th>'
                '</tr>'
            )
            df_route[shuttle_col] = df_route[shuttle_col].fillna("")
            df_route[team_col] = df_route[team_col].fillna("")
            
            def get_lot_number(wid):
                match = re.search(r'lot(\d+)', str(wid).lower())
                return int(match.group(1)) if match else 999999
                
            df_route['_lot_num'] = df_route[wafer_col].apply(get_lot_number)
            df_route = df_route.sort_values(by=['_lot_num', wafer_col])
            
            tw_tz_ov = datetime.timezone(datetime.timedelta(hours=8))
            today_tw = datetime.datetime.now(tw_tz_ov).date()

            valid_shuttles = {}
            team_map_per_shuttle = {}
            all_shipped_data = []
            inpr_for_est_dialog = []

            for wid, w_group in df_route.groupby(wafer_col, sort=False):
                if not str(wid).strip():
                    continue
                w_group = w_group.reset_index(drop=True)

                shuttle = extract_first_non_empty(w_group, shuttle_col)
                if not shuttle:
                    continue

                rep_owner = ""
                rep_team = ""
                for _, r_s1 in w_group.iterrows():
                    if clean_step(r_s1.get(step_col, "")) == "1":
                        rep_owner = str(r_s1.get(owner_col, "")).strip()
                        rep_team = str(r_s1.get(team_col, "")).strip()
                        break
                if not rep_owner:
                    rep_owner = extract_first_non_empty(w_group, owner_col)
                if not rep_team:
                    rep_team = extract_first_non_empty(w_group, team_col)

                total_steps = len(w_group)
                has_scrap, is_banked, wip_idx = False, False, total_steps  

                tech_val_str = extract_wafer_tech(w_group, tech_col)
                target_denom = get_total_target_steps(tech_val_str, w_group, step_col)

                step1_fco_raw = ""
                for _, r_s1 in w_group.iterrows():
                    if clean_step(r_s1.get(step_col, "")) == "1":
                        step1_fco_raw = str(r_s1.get(fco_col, "")).strip()
                        break
                if not step1_fco_raw and not w_group.empty:
                    step1_fco_raw = str(w_group.iloc[0].get(fco_col, "")).strip()
                kickoff_date_str = normalize_date_str(step1_fco_raw, allow_fallback_text=False)

                last_row = w_group.iloc[-1]
                last_step_no = clean_step(last_row.get(step_col, ""))
                raw_est_val = str(last_row.get(est_ship_col, "")).strip() if est_ship_col else ""
                est_ship_str = normalize_date_str(raw_est_val, allow_fallback_text=True)

                actual_ship_date_str = ""
                actual_ship_ts = float("inf")
                for rev_idx in range(len(w_group) - 1, -1, -1):
                    raw_rev_fco = w_group.iloc[rev_idx].get(fco_col, "")
                    cand_dt = normalize_date_str(raw_rev_fco, allow_fallback_text=False)
                    if cand_dt:
                        actual_ship_date_str = cand_dt
                        dt_p_ship = _ppt_parse_dt(raw_rev_fco)
                        if dt_p_ship is not None:
                            actual_ship_ts = dt_p_ship.timestamp()
                        else:
                            try:
                                actual_ship_ts = pd.to_datetime(cand_dt).timestamp()
                            except Exception:
                                actual_ship_ts = float("inf")
                        break

                is_due_soon = False
                is_overdue = False
                if est_ship_str:
                    try:
                        est_dt_obj = pd.to_datetime(est_ship_str).date()
                        days_diff_ov = (est_dt_obj - today_tw).days
                        if days_diff_ov < 0:
                            is_overdue = True
                            is_due_soon = True
                        elif days_diff_ov < 7:
                            is_due_soon = True
                    except Exception:
                        pass
                
                for idx, row in w_group.iterrows():
                    fco = str(row.get(fco_col, "")).strip().upper()
                    if fco == "SCRP":
                        has_scrap, wip_idx = True, idx
                        break
                        
                if not has_scrap:
                    for idx, row in w_group.iterrows():
                        fco = str(row.get(fco_col, "")).strip().upper()
                        if fco in ["", "NAN", "INPR", "HOLD", "BANK"]:
                            wip_idx = idx
                            if fco == "BANK":
                                is_banked = True
                            break
                            
                if is_banked:
                    continue
                is_shipped = True if (wip_idx == total_steps and not has_scrap) else False
                
                if wip_idx < total_steps:
                    active_row = w_group.iloc[wip_idx]
                    raw_step = clean_step(active_row.get(step_col, ""))
                    fco_val = str(active_row.get(fco_col, "")).strip().upper()
                    if fco_val == "SCRP":
                        status_html = f'<span class="status-dot" style="background-color: #dc3545;"></span> SCRAPPED: {active_row.get(desc_col, "")}'
                    elif fco_val == "HOLD":
                        status_html = f'<span class="status-dot" style="background-color: #ffc107;"></span> HOLD: {active_row.get(desc_col, "")}'
                    else:
                        status_html = f'<span class="status-dot" style="background-color: #198754;"></span> INPR: {active_row.get(desc_col, "")}'
                else:
                    raw_step = clean_step(w_group.iloc[-1].get(step_col, ""))
                    status_html = '<span class="status-dot" style="background-color: #0d6efd;"></span> Shipped (已出貨)'
                    
                wip_step_no = str(wip_idx + 1) if raw_step in ["", "nan", "NaN", "None"] else raw_step
                sub_steps = [clean_step(x) for x in w_group[step_col] if "." in clean_step(x)]
                has_sub_route = len(sub_steps) > 0
                max_main_cap = 100 if is_shipped else 99
                
                if "." in wip_step_no:
                    parts = wip_step_no.split(".")
                    curr_main_val = int(re.findall(r'\d+', parts[0])[0]) if re.findall(r'\d+', parts[0]) else 0
                    curr_sub_val = int(re.findall(r'\d+', parts[1])[0]) if re.findall(r'\d+', parts[1]) else 0
                    sub_total = sum(1 for s in w_group[step_col] if str(s).strip().startswith(f"{curr_main_val}."))
                    if sub_total == 0:
                        sub_total = 24
                    main_pct = min(int((curr_main_val / 92) * 100), max_main_cap)
                    sub_pct = min(int((curr_sub_val / sub_total) * 100), 99)
                    step_display = f"{curr_main_val}/92<br><span style='color: #17a2b8; font-weight: bold;'>{curr_sub_val}/{sub_total}</span>"
                    prog_display = f'<div class="prog-wrapper" style="margin-bottom: 4px;"><div class="prog-container"><div class="prog-bar" style="width: {main_pct}%;"></div></div><div class="prog-text">{main_pct}%</div></div><div class="prog-wrapper"><div class="prog-container"><div class="prog-bar" style="width: {sub_pct}%; background-color: #17a2b8;"></div></div><div class="prog-text" style="color: #17a2b8;">{sub_pct}%</div></div>'
                elif has_sub_route:
                    curr_main_val = int(re.findall(r'\d+', wip_step_no)[0]) if re.findall(r'\d+', wip_step_no) else 0
                    main_pct = min(int((curr_main_val / 92) * 100), max_main_cap)
                    sub_main_str = sub_steps[0].split(".")[0]
                    sub_main_val = int(re.findall(r'\d+', sub_main_str)[0]) if re.findall(r'\d+', sub_main_str) else 0
                    sub_total = len(sub_steps)
                    if curr_main_val > sub_main_val:
                        curr_sub_val, sub_pct = sub_total, 100
                    else:
                        curr_sub_val, sub_pct = 0, 0
                    step_display = f"{curr_main_val}/92<br><span style='color: #17a2b8; font-weight: bold;'>{curr_sub_val}/{sub_total}</span>"
                    prog_display = f'<div class="prog-wrapper" style="margin-bottom: 4px;"><div class="prog-container"><div class="prog-bar" style="width: {main_pct}%;"></div></div><div class="prog-text">{main_pct}%</div></div><div class="prog-wrapper"><div class="prog-container"><div class="prog-bar" style="width: {sub_pct}%; background-color: #17a2b8;"></div></div><div class="prog-text" style="color: #17a2b8;">{sub_pct}%</div></div>'
                else:
                    curr_main_val = int(re.findall(r'\d+', wip_step_no)[0]) if re.findall(r'\d+', wip_step_no) else 0
                    main_pct = min(int((curr_main_val / float(target_denom)) * 100), max_main_cap)
                    step_display = f"{curr_main_val}/{target_denom}"
                    prog_display = f'<div class="prog-wrapper"><div class="prog-container"><div class="prog-bar" style="width: {main_pct}%;"></div></div><div class="prog-text">{main_pct}%</div></div>'
                
                w_record = {
                    "id": str(wid).strip(), 
                    "tech": tech_val_str,
                    "shuttle": str(shuttle).strip(),
                    "kickoff_date": kickoff_date_str,
                    "est_ship_date": est_ship_str,
                    "is_due_soon": is_due_soon,
                    "is_overdue": is_overdue,
                    "last_step": last_step_no,
                    "step": step_display, 
                    "status": status_html, 
                    "is_shipped": is_shipped, 
                    "prog_display": prog_display
                }

                if shuttle not in valid_shuttles:
                    valid_shuttles[shuttle] = {"owner": rep_owner, "teams": []}
                    team_map_per_shuttle[shuttle] = {}
                elif not valid_shuttles[shuttle]["owner"] and rep_owner:
                    valid_shuttles[shuttle]["owner"] = rep_owner

                if rep_team not in team_map_per_shuttle[shuttle]:
                    t_obj = {"team_name": rep_team, "wafers": []}
                    valid_shuttles[shuttle]["teams"].append(t_obj)
                    team_map_per_shuttle[shuttle][rep_team] = t_obj
                team_map_per_shuttle[shuttle][rep_team]["wafers"].append(w_record)

                if not is_shipped:
                    inpr_for_est_dialog.append(w_record)
                else:
                    sh_clean = str(shuttle).strip()
                    sh_key = sh_clean if sh_clean else "No Shuttle"
                    lot_tag = extract_lot_id_tag(wid)
                    lot_sort = int(re.findall(r'\d+', lot_tag)[0]) if re.findall(r'\d+', lot_tag) else 999999

                    elapsed_days_num = None
                    if kickoff_date_str and actual_ship_date_str:
                        try:
                            ko_dt = pd.to_datetime(kickoff_date_str).date()
                            sh_dt = pd.to_datetime(actual_ship_date_str).date()
                            elapsed_days_num = int((sh_dt - ko_dt).days)
                        except Exception:
                            elapsed_days_num = None

                    all_shipped_data.append({
                        "Shuttle Name": sh_clean,
                        "_Shuttle_Key": sh_key,
                        "_Lot_Tag": lot_tag,
                        "_Lot_Sort": lot_sort,
                        "_Ship_TS": actual_ship_ts,
                        "Owner": rep_owner,
                        "團隊": rep_team,
                        "ID (Wafer)": str(wid).strip(),
                        "Tech.": tech_val_str,
                        "下線日期": kickoff_date_str,
                        "出貨日": actual_ship_date_str,
                        "經過時間": elapsed_days_num
                    })

            render_overview_header_fragment(inpr_for_est_dialog, est_ship_col)
            st.markdown("<div class='mobile-swipe-hint'>📱 手機檢視可左右滑動表格以維持最佳比例</div>", unsafe_allow_html=True)
            
            has_inpr_wafers = False
            for shuttle, s_data in valid_shuttles.items():
                shuttle_inpr_count = sum(1 for t in s_data["teams"] for w in t["wafers"] if not w["is_shipped"])
                if shuttle_inpr_count == 0:
                    continue
                has_inpr_wafers = True
                
                is_first_in_shuttle = True
                for t_data in s_data["teams"]:
                    inpr_wafers = [w for w in t_data["wafers"] if not w["is_shipped"]]
                    team_rowspan = len(inpr_wafers)
                    if team_rowspan == 0:
                        continue
                    
                    is_first_in_team = True
                    shipped_count = sum(1 for w in t_data["wafers"] if w["is_shipped"])

                    for w_data in inpr_wafers:
                        html_table += "<tr>"
                        if is_first_in_shuttle:
                            html_table += f'<td class="merged-cell" rowspan="{shuttle_inpr_count}">{html_lib.escape(str(shuttle))}</td><td class="owner-team-cell" rowspan="{shuttle_inpr_count}">{html_lib.escape(str(s_data["owner"]))}</td>'
                            is_first_in_shuttle = False
                        
                        if is_first_in_team:
                            html_table += f'<td class="owner-team-cell" rowspan="{team_rowspan}">{html_lib.escape(str(t_data["team_name"]))}</td><td class="merged-cell" rowspan="{team_rowspan}">{shipped_count}</td>'
                            is_first_in_team = False
                        
                        tech_disp = html_lib.escape(w_data.get("tech", ""))
                        ko_disp = html_lib.escape(w_data["kickoff_date"])
                        est_disp = html_lib.escape(w_data["est_ship_date"])
                        due_cls = ' class="overdue-cell"' if w_data.get("is_overdue") else (' class="due-soon-cell"' if w_data.get("is_due_soon") else "")
                        html_table += (
                            f"<td{due_cls} style='white-space: nowrap;'>{html_lib.escape(w_data['id'])}</td>"
                            f"<td{due_cls} style='white-space: nowrap;'>{tech_disp}</td>"
                            f"<td{due_cls} style='white-space: nowrap;'>{ko_disp}</td>"
                            f"<td{due_cls} style='white-space: nowrap;'>{est_disp}</td>"
                            f"<td{due_cls} style='white-space: nowrap;'>{w_data['step']}</td>"
                            f"<td{due_cls}>{w_data['status']}</td>"
                            f"<td>{w_data['prog_display']}</td>"
                        )
                        html_table += "</tr>"
                        
            html_table += "</table></div>"
            
            if has_inpr_wafers:
                st.markdown(html_table, unsafe_allow_html=True)
            else:
                st.info("目前產線上沒有任何進行中 (INPR) 的晶圓。")
                
            st.markdown("---")
            render_shipped_wafers_fragment(all_shipped_data)
                
        else:
            st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.5rem;'>Active Interposer Wafer Status</div>", unsafe_allow_html=True)
            st.warning("⚠️ 母表中找不到 Wafer ID 欄位。")
    else:
        st.markdown("<div style='font-size: 20px; font-weight: bold; padding-bottom: 0.5rem;'>Active Interposer Wafer Status</div>", unsafe_allow_html=True)
        st.error(f"⚠️ 無法連線讀取雲端母表：{conn_status}")
        if st.button("🔄 清除快取並重新連線", key="retry_overview_btn"):
            clear_all_caches_and_overrides()
            st.rerun()

# =========================================================================
# 📈 頁籤 6: Key Stage Report (KSR)
# =========================================================================
with all_tabs[5]:
    df_ksr, ksr_status = fetch_route_data_via_csv("route_template")
    df_ksr_logs, _ = fetch_route_data_via_csv("wafer_status")
    df_ksr_case, _ = fetch_route_data_via_csv("case_center")

    S_POS = {
        "fs_s": 0.0,
        "w2w_s": 12.5,
        "etch_s": 32.0,
        "ecp_s": 48.5,
        "tpad_s": 61.5,
        "bump_s": 76.0,
        "dice_s": 88.5,
        "end": 100.0
    }

    def step_to_x_pos_by_tech(step_str, is_15):
        if "." in step_str:
            parts = step_str.split(".")
            s_val = int(re.findall(r'\d+', parts[1])[0]) if re.findall(r'\d+', parts[1]) else 1
            s_val = max(1, min(s_val, 24))
            return S_POS["tpad_s"] + (s_val / 25.0) * (S_POS["bump_s"] - S_POS["tpad_s"])

        m_val = int(re.findall(r'\d+', step_str)[0]) if re.findall(r'\d+', step_str) else 1
        if is_15:
            m_val = max(1, min(m_val, 116))
            if m_val <= 18:
                return S_POS["fs_s"] + ((m_val - 1) / 18.0) * (S_POS["w2w_s"] - S_POS["fs_s"])
            elif m_val <= 36:
                return S_POS["w2w_s"] + ((m_val - 19) / 18.0) * (S_POS["etch_s"] - S_POS["w2w_s"])
            elif m_val <= 61:
                return S_POS["etch_s"] + ((m_val - 37) / 25.0) * (S_POS["ecp_s"] - S_POS["etch_s"])
            elif m_val <= 68:
                return S_POS["ecp_s"] + ((m_val - 62) / 7.0) * (S_POS["tpad_s"] - S_POS["ecp_s"])
            elif m_val <= 92:
                return S_POS["tpad_s"] + ((m_val - 69) / 24.0) * (S_POS["bump_s"] - S_POS["tpad_s"])
            elif m_val <= 106:
                return S_POS["bump_s"] + ((m_val - 93) / 14.0) * (S_POS["dice_s"] - S_POS["bump_s"])
            else:
                return S_POS["dice_s"] + ((m_val - 107) / 9.0) * (S_POS["end"] - S_POS["dice_s"])
        else:
            m_val = max(1, min(m_val, 92))
            if m_val <= 18:
                return S_POS["fs_s"] + ((m_val - 1) / 18.0) * (S_POS["w2w_s"] - S_POS["fs_s"])
            elif m_val <= 36:
                return S_POS["w2w_s"] + ((m_val - 19) / 18.0) * (S_POS["etch_s"] - S_POS["w2w_s"])
            elif m_val <= 61:
                return S_POS["etch_s"] + ((m_val - 37) / 25.0) * (S_POS["ecp_s"] - S_POS["etch_s"])
            elif m_val <= 68:
                return S_POS["ecp_s"] + ((m_val - 62) / 6.0) * (S_POS["tpad_s"] - S_POS["ecp_s"])
            elif m_val <= 82:
                return S_POS["bump_s"] + ((m_val - 69) / 14.0) * (S_POS["dice_s"] - S_POS["bump_s"])
            else:
                return S_POS["dice_s"] + ((m_val - 83) / 9.0) * (S_POS["end"] - S_POS["dice_s"])

    def format_step_label(step_str):
        if "." in step_str:
            parts = step_str.split(".")
            s_val = int(re.findall(r'\d+', parts[1])[0]) if re.findall(r'\d+', parts[1]) else 1
            return f"T{s_val}"
        return step_str

    def get_section_name_by_tech(step_str, is_15):
        if "." in step_str:
            return "T-Pad Process"
        m_val = int(re.findall(r'\d+', step_str)[0]) if re.findall(r'\d+', step_str) else 1
        if is_15:
            if m_val <= 18:
                return "Frontside Process"
            elif m_val <= 36:
                return "W2W Bonding & Grinding"
            elif m_val <= 61:
                return "TSV Etch Process"
            elif m_val <= 68:
                return "TSV Cu ECP Process"
            elif m_val <= 92:
                return "T-Pad Process"
            elif m_val <= 106:
                return "Bump Process"
            else:
                return "Dicing Process"
        else:
            if m_val <= 18:
                return "Frontside Process"
            elif m_val <= 36:
                return "W2W Bonding & Grinding"
            elif m_val <= 61:
                return "TSV Etch Process"
            elif m_val <= 68:
                return "TSV Cu ECP Process"
            elif m_val <= 82:
                return "Bump Process"
            else:
                return "Dicing Process"

    # 解析 Case Center 中目前處於 DACT 或 PM 之機台清單 (雙腔體如 SE-003-Ti / SE-003-Cu 若任一為 DACT 或 PM 則依嚴重度 DACT > PM 標示)
    ksr_tool_state_map = {}
    if df_ksr_case is not None and not df_ksr_case.empty:
        tid_kc = next((c for c in df_ksr_case.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        tname_kc = next((c for c in df_ksr_case.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")
        down_kc = next((c for c in df_ksr_case.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        rec_kc = next((c for c in df_ksr_case.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        st_kc = next((c for c in df_ksr_case.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        chamber_states_per_phys = {}
        for _, cr_k in df_ksr_case.iterrows():
            raw_tid_k = str(cr_k.get(tid_kc, "")).strip()
            if not raw_tid_k or is_abnormal_case_db_key(raw_tid_k) or is_tool_history_db_key(raw_tid_k):
                continue
            db_k_u = get_case_tool_db_key(raw_tid_k, str(cr_k.get(tname_kc, ""))).upper()
            tk_u = map_case_db_key_to_physical_tid(db_k_u).upper()
            if tk_u in ME_TOOLS_UPPER_SET:
                continue
            hd_k = str(cr_k.get(down_kc, "")).strip().upper() in ["TRUE", "1", "YES", "Y", "DOWN"]
            exp_sk = str(cr_k.get(st_kc, "")).strip() if st_kc else ""
            st_parsed, _ = extract_tool_state_and_record(cr_k.get(rec_kc, ""), exp_sk, hd_k)
            chamber_states_per_phys.setdefault(tk_u, {})[db_k_u] = st_parsed
        for tk_u, ch_map in chamber_states_per_phys.items():
            vals_st = set(ch_map.values())
            if "DACT" in vals_st:
                ksr_tool_state_map[tk_u] = "DACT"
            elif "PM" in vals_st:
                ksr_tool_state_map[tk_u] = "PM"

    if not df_ksr.empty:
        wafer_col = next((c for c in df_ksr.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
        step_col = next((c for c in df_ksr.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
        shuttle_col = next((c for c in df_ksr.columns if "shuttle" in str(c).lower()), "Shuttle Name")
        fco_col = next((c for c in df_ksr.columns if "check out" in str(c).lower()), "Check out Time")
        desc_col = next((c for c in df_ksr.columns if ("step description" in str(c).lower() or ("description" in str(c).lower() and "defect" not in str(c).lower()))), "Step description")
        mod_col = next((c for c in df_ksr.columns if "module" in str(c).lower()), "Module")
        tool_col = next((c for c in df_ksr.columns if "tool" in str(c).lower()), "Process Tool")
        hold_note_col = find_mother_record_col(df_ksr.columns) or "Hold Note"
        tech_col_ksr = find_tech_col(df_ksr.columns)

        log_hold_map = build_log_hold_note_map(df_ksr_logs)
        ksr_records = []
        has_wafer_col = (wafer_col in df_ksr.columns)

        if has_wafer_col:
            for wid, w_group in df_ksr.groupby(wafer_col, sort=False):
                if not str(wid).strip():
                    continue
                w_group = w_group.reset_index(drop=True)
                total_steps = len(w_group)
                has_scrap, is_banked = False, False
                wip_idx = total_steps
                active_row = None
                
                shuttle_val = extract_first_non_empty(w_group, shuttle_col)
                if not shuttle_val:
                    shuttle_val = "No Shuttle"

                w_tech_raw = extract_wafer_tech(w_group, tech_col_ksr)
                is_15 = is_tsv15_wafer(w_tech_raw, w_group, step_col)
                tech_cat_str = normalize_tech_category(w_tech_raw, is_15)

                for idx, row in w_group.iterrows():
                    fco = str(row.get(fco_col, "")).strip().upper()
                    if fco == "SCRP":
                        has_scrap = True
                        wip_idx = idx
                        active_row = row
                        break

                if not has_scrap:
                    for idx, row in w_group.iterrows():
                        fco = str(row.get(fco_col, "")).strip().upper()
                        if fco in ["", "NAN", "INPR", "HOLD", "BANK"]:
                            wip_idx = idx
                            active_row = row
                            if fco == "BANK":
                                is_banked = True
                            break

                if is_banked or (wip_idx == total_steps and not has_scrap):
                    continue

                if active_row is not None:
                    raw_step = clean_step(active_row.get(step_col, ""))
                    step_str = str(wip_idx + 1) if raw_step in ["", "nan", "NaN", "None"] else raw_step
                    sub_steps_ksr = [clean_step(x) for x in w_group[step_col] if "." in clean_step(x)]
                    is_15_effective = is_15 and (len(sub_steps_ksr) == 0)

                    axis_lbl = format_step_label(step_str)
                    fco_status = str(active_row.get(fco_col, "")).strip().upper()
                    
                    hold_note_str = str(active_row.get(hold_note_col, "")).strip()
                    if not hold_note_str:
                        hold_note_str = log_hold_map.get((str(wid).strip().upper(), step_str), "")

                    if fco_status == "SCRP":
                        status_cat = "Scrap (報廢)"
                        bar_color = "#d9534f"
                    elif fco_status == "HOLD":
                        status_cat = "Hold Wafer"
                        bar_color = "#92278f"
                    else:
                        status_cat = "Normal Run"
                        bar_color = "#009944"

                    curr_sec_ksr = get_section_name_by_tech(step_str, is_15_effective)

                    # 只要停機/保養機台 (DACT / PM) 位於目前有貨站點的同一個製程 Section 即插旗 (扣除量測站點與 SKIP 站點)
                    # 優先標示當站及同 Section 後續未過站點；若該機台僅位於同 Section 前段已過站點亦一併插旗
                    upcoming_flags = []
                    if fco_status != "SCRP" and ksr_tool_state_map:
                        seen_fl_tools_web = set()
                        same_sec_indices_web = list(range(wip_idx, total_steps)) + list(range(wip_idx - 1, -1, -1))
                        for look_i in same_sec_indices_web:
                            r_look = w_group.iloc[look_i]
                            fco_look = str(r_look.get(fco_col, "")).strip().upper()
                            if look_i != wip_idx and fco_look == "SKIP":
                                continue
                            raw_look_step = clean_step(r_look.get(step_col, "")) or str(look_i + 1)
                            if get_section_name_by_tech(raw_look_step, is_15_effective) != curr_sec_ksr:
                                continue
                            canon_t = _match_route_tool_to_canonical(r_look.get(tool_col, ""))
                            mod_v = str(r_look.get(mod_col, "")).strip()
                            if is_me_measurement_step(mod_v, canon_t):
                                continue
                            if canon_t and canon_t.upper() in ksr_tool_state_map and canon_t.upper() not in seen_fl_tools_web:
                                seen_fl_tools_web.add(canon_t.upper())
                                t_st = ksr_tool_state_map[canon_t.upper()]
                                upcoming_flags.append({
                                    "tool_id": canon_t,
                                    "tool_state": t_st,
                                    "flag_step": raw_look_step,
                                    "flag_step_label": format_step_label(raw_look_step),
                                    "flag_x_pos": step_to_x_pos_by_tech(raw_look_step, is_15_effective),
                                    "section": curr_sec_ksr,
                                })

                    lot_tag = extract_lot_id_tag(wid)
                    lot_num_sort = int(re.findall(r'\d+', lot_tag)[0]) if re.findall(r'\d+', lot_tag) else 999999

                    ksr_records.append({
                        "Wafer ID": str(wid).strip(),
                        "Shuttle": shuttle_val,
                        "Tech_Cat": tech_cat_str,
                        "Lot_Tag": lot_tag,
                        "Lot_Sort": lot_num_sort,
                        "Step": step_str,
                        "Step_Label": axis_lbl,
                        "Section": curr_sec_ksr,
                        "Status": status_cat,
                        "Color": bar_color,
                        "Hold_Note": hold_note_str,
                        "Step Description": str(active_row.get(desc_col, "")).strip(),
                        "x_pos": step_to_x_pos_by_tech(step_str, is_15_effective),
                        "Upcoming_Flags": upcoming_flags,
                    })

        pf_svgs_cached = build_process_flow_svgs()
        render_ksr_chart_fragment(ksr_records, has_wafer_col, S_POS, pf_svgs_cached)
    else:
        st.markdown('<div class="ksr-title">Wafer in Process by Stage</div><div class="ksr-divider"></div>', unsafe_allow_html=True)
        st.error(f"⚠️ 無法連線讀取雲端母表：{ksr_status}")
        if st.button("🔄 清除快取並重新連線", key="retry_ksr_btn"):
            clear_all_caches_and_overrides()
            st.rerun()

# =========================================================================
# 🛠️ 頁籤 7: Case Center (上下顯示：上方 Module 總表 + 下方篩選機台與 NotePad 雲端機況管理)
# =========================================================================
with all_tabs[6]:
    df_route_cc, cc_route_status = fetch_route_data_via_csv("route_template")
    df_case_db, _ = fetch_route_data_via_csv("case_center")
    df_spc_cc, _ = fetch_route_data_via_csv("SPC Viewer")
    df_logs_cc, _ = fetch_route_data_via_csv("wafer_status")

    latest_sat_noon_cc = get_latest_saturday_noon_tw()
    sat_cycle_str_cc = latest_sat_noon_cc.strftime("%Y-%m-%d %H:%M:%S")

    def _parse_case_db_to_map(df_c_in, sat_cutoff_dt=latest_sat_noon_cc):
        db_m = {}
        abn_m = {}
        expired_reset_jobs = []
        if df_c_in is None or df_c_in.empty:
            return db_m, abn_m, expired_reset_jobs
        mod_col_cc = next((c for c in df_c_in.columns if "module" in str(c).lower()), "Module")
        tid_col_cc = next((c for c in df_c_in.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        tname_col_cc = next((c for c in df_c_in.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")
        down_col_cc = next((c for c in df_c_in.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        hrs_col_cc = next((c for c in df_c_in.columns if "hours" in str(c).lower() or "時數" in str(c)), "Downtime Hours")
        rec_col_cc = next((c for c in df_c_in.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        upd_col_cc = next((c for c in df_c_in.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")
        st_col_cc = next((c for c in df_c_in.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        oth_col_cc = next((c for c in df_c_in.columns if "other" in str(c).lower() or "其他" in str(c)), "")

        crpt_chunks_collector = {}
        for idx_row, crow in df_c_in.iterrows():
            raw_tid_val = str(crow.get(tid_col_cc, "")).strip()
            if not raw_tid_val:
                continue
            raw_mod_val = str(crow.get(mod_col_cc, "")).strip()
            raw_tname_val = str(crow.get(tname_col_cc, "")).strip()
            raw_rec_cell = crow.get(rec_col_cc, "")
            upd_str_val = str(crow.get(upd_col_cc, "")).strip()
            exp_st = str(crow.get(st_col_cc, "")).strip() if st_col_cc else ""
            exp_oth = str(crow.get(oth_col_cc, "")).strip() if oth_col_cc else ""

            if is_tool_history_db_key(raw_tid_val):
                continue

            if is_closure_report_chunk_db_key(raw_tid_val):
                parent_k, ch_idx = parse_closure_report_chunk_key(raw_tid_val)
                if parent_k is not None and ch_idx is not None:
                    crpt_chunks_collector.setdefault(parent_k, {})[ch_idx] = str(raw_rec_cell or "").strip()
                continue

            if is_abnormal_case_db_key(raw_tid_val):
                c_st_p, d_type_p, fb_clean_p, cr_meta_p, f_time_p = unpack_abnormal_case_record_full(
                    raw_rec_cell, explicit_status=exp_st, explicit_others=exp_oth
                )
                abn_m[raw_tid_val.upper()] = {
                    "status": c_st_p,
                    "defect_type": d_type_p,
                    "filed_time": f_time_p,
                    "feedback": fb_clean_p,
                    "closure_meta": cr_meta_p,
                    "closure_chunks": [],
                    "updated_at": upd_str_val,
                }
                continue

            db_key_orig = get_case_tool_db_key(raw_tid_val, raw_tname_val)
            t_key = db_key_orig.upper()
            raw_down = str(crow.get(down_col_cc, "")).strip().upper()
            had_d = raw_down in ["TRUE", "1", "YES", "Y", "DOWN"]
            hrs_s = _format_hours_str(crow.get(hrs_col_cc, "0"))
            dts_tag_str = extract_downtime_ts_tag(raw_rec_cell)

            t_state_parsed, clean_tool_rec, clean_others_rec = extract_tool_state_record_and_others(
                raw_rec_cell,
                explicit_status=exp_st,
                explicit_others=exp_oth,
                had_downtime=had_d,
            )

            try:
                hrs_num_val = float(hrs_s or 0.0)
            except Exception:
                hrs_num_val = 0.0

            # 每週六中午 12:00 (台灣時間) 自動清除過期的「本週曾停機」與「本週停機時數」
            if sat_cutoff_dt is not None and (had_d or hrs_num_val > 0):
                ref_dt = _ppt_parse_dt(dts_tag_str) or _ppt_parse_dt(upd_str_val)
                if ref_dt is not None and ref_dt < sat_cutoff_dt:
                    had_d = False
                    hrs_s = "0"
                    dts_tag_str = ""
                    expired_reset_jobs.append({
                        "row_idx": idx_row,
                        "db_key": db_key_orig,
                        "module": raw_mod_val,
                        "tool_name": raw_tname_val,
                        "tool_state": t_state_parsed,
                        "tool_record": clean_tool_rec,
                        "others_record": clean_others_rec,
                        "orig_updated_at": upd_str_val,
                    })

            db_m[t_key] = {
                "tool_state": t_state_parsed,
                "had_downtime": had_d,
                "downtime_hours": hrs_s,
                "downtime_ts": dts_tag_str,
                "tool_record": clean_tool_rec,
                "others_record": clean_others_rec,
                "updated_at": upd_str_val,
            }

        for pk_u, idx_dict in crpt_chunks_collector.items():
            if pk_u in abn_m:
                cnt_need = int((abn_m[pk_u].get("closure_meta") or {}).get("count", 0) or 0)
                if cnt_need > 0:
                    abn_m[pk_u]["closure_chunks"] = [idx_dict.get(i_c, "") for i_c in range(cnt_need)]
                else:
                    abn_m[pk_u]["closure_chunks"] = [idx_dict[k_i] for k_i in sorted(idx_dict.keys())]

        return db_m, abn_m, expired_reset_jobs

    case_db_map, abnormal_case_db_map, expired_weekly_rows = _parse_case_db_to_map(df_case_db)

    # 若偵測到跨過週六中午 12:00 尚未歸零之舊停機時數，自動於背景將雲端試算表同步歸零 (保留原本機況與機台紀錄)
    if expired_weekly_rows and "case_center_save_action" not in st.session_state and df_case_db is not None and not df_case_db.empty:
        mgr_cc = _get_bg_sync_manager()
        pending_cloud_resets = []
        with mgr_cc["lock"]:
            for ej in expired_weekly_rows:
                cyc_k = (sat_cycle_str_cc, ej["db_key"].upper())
                if cyc_k not in mgr_cc["weekly_reset_keys"]:
                    mgr_cc["weekly_reset_keys"].add(cyc_k)
                    pending_cloud_resets.append(ej)

        if pending_cloud_resets:
            df_c_rst = df_case_db.copy()
            down_c_r = next((c for c in df_c_rst.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
            hrs_c_r = next((c for c in df_c_rst.columns if "hours" in str(c).lower() or "時數" in str(c)), "Downtime Hours")
            rec_c_r = next((c for c in df_c_rst.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
            upd_c_r = next((c for c in df_c_rst.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")

            for ej in pending_cloud_resets:
                r_i = ej["row_idx"]
                if r_i in df_c_rst.index:
                    df_c_rst.at[r_i, down_c_r] = "FALSE"
                    df_c_rst.at[r_i, hrs_c_r] = "0"
                    df_c_rst.at[r_i, rec_c_r] = pack_tool_state_and_record(
                        ej["tool_state"], ej["tool_record"], ej["others_record"], downtime_ts=""
                    )
                    if upd_c_r in df_c_rst.columns:
                        df_c_rst.at[r_i, upd_c_r] = sat_cycle_str_cc

            set_optimistic_sheet_df("case_center", df_c_rst)
            df_case_db = df_c_rst

            def _bg_weekly_reset_job(jobs_snap=list(pending_cloud_resets), ts_reset=sat_cycle_str_cc):
                for item_r in jobs_snap:
                    mod_r = item_r["module"]
                    tname_r = item_r["tool_name"]
                    if not mod_r or not tname_r:
                        for cm_k, c_tid, c_tname in CASE_CENTER_TOOLS:
                            if get_case_tool_db_key(c_tid, c_tname).upper() == item_r["db_key"].upper():
                                mod_r = mod_r or cm_k
                                tname_r = tname_r or c_tname
                                break
                    res_rec_r = _resolve_pasted_images_before_save(item_r["tool_record"])
                    res_oth_r = _resolve_pasted_images_before_save(item_r["others_record"])
                    pl_rst = {
                        "action": "update_tool_case",
                        "module": mod_r,
                        "tool_id": item_r["db_key"],
                        "tool_name": tname_r,
                        "tool_status": item_r["tool_state"],
                        "had_downtime": False,
                        "downtime_hours": "0",
                        "tool_record": pack_tool_state_and_record(item_r["tool_state"], res_rec_r, res_oth_r, downtime_ts=""),
                        "others": res_oth_r,
                        "updated_at": ts_reset,
                    }
                    resp_r = requests.post(MY_ORGANIZATION_GAS_URL, json=pl_rst, timeout=30)
                    if not (resp_r.status_code == 200 and "Success" in resp_r.text):
                        return f"週六 12:00 停機時數自動歸零失敗 ({resp_r.status_code}): {resp_r.text[:160]}"
                return ""

            enqueue_background_cloud_job(
                "Case Center 週六 12:00 停機時數自動歸零",
                _bg_weekly_reset_job,
                affected_sheets=("case_center",),
            )

    if "case_center_save_action" in st.session_state:
        ca = st.session_state.case_center_save_action
        del st.session_state["case_center_save_action"]
        st.session_state.case_notepad_open = False

        tw_tz_cc = datetime.timezone(datetime.timedelta(hours=8))
        now_cc_str = datetime.datetime.now(tw_tz_cc).strftime("%Y-%m-%d %H:%M:%S")
        save_db_key = str(ca.get("db_key") or get_case_tool_db_key(ca["tool_id"], ca["tool_name"])).strip()
        chosen_state = str(ca.get("tool_state", "UP")).strip().upper()
        raw_rec_local = str(ca.get("tool_record", "")).strip()
        raw_oth_local = str(ca.get("others_record", "")).strip()
        try:
            has_down_to_save = bool(ca.get("had_downtime")) or float(ca.get("downtime_hours") or 0.0) > 0
        except Exception:
            has_down_to_save = bool(ca.get("had_downtime"))
        dts_to_save = now_cc_str if has_down_to_save else ""
        packed_local = pack_tool_state_and_record(chosen_state, raw_rec_local, raw_oth_local, downtime_ts=dts_to_save)

        # 1. 立即更新本地記憶體中的 df_case_db (包含貼上的 data:image 截圖亦可瞬間渲染，無須等待圖床與 GAS)
        std_cc_cols = ["Module", "Tool ID", "Tool Name", "Had Downtime", "Downtime Hours", "Tool Record", "Updated At"]
        if df_case_db is None or df_case_db.empty:
            df_c_opt = pd.DataFrame(columns=std_cc_cols)
        else:
            df_c_opt = df_case_db.copy()
            for sc in std_cc_cols:
                if sc not in df_c_opt.columns:
                    df_c_opt[sc] = ""

        tid_c_opt = next((c for c in df_c_opt.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        tname_c_opt = next((c for c in df_c_opt.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")
        mod_c_opt = next((c for c in df_c_opt.columns if "module" in str(c).lower()), "Module")
        down_c_opt = next((c for c in df_c_opt.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        hrs_c_opt = next((c for c in df_c_opt.columns if "hours" in str(c).lower() or "時數" in str(c)), "Downtime Hours")
        rec_c_opt = next((c for c in df_c_opt.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        upd_c_opt = next((c for c in df_c_opt.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")
        st_c_opt = next((c for c in df_c_opt.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        oth_c_opt = next((c for c in df_c_opt.columns if "other" in str(c).lower() or "其他" in str(c)), "")

        def _upsert_local_case_row(df_target, db_k, mod_v, tname_v, st_v, hd_v, hrs_v, packed_v, oth_v):
            row_keys = [
                get_case_tool_db_key(str(r.get(tid_c_opt, "")), str(r.get(tname_c_opt, ""))).upper()
                for _, r in df_target.iterrows()
            ]
            hit_indices = [idx_r for idx_r, rk in zip(df_target.index, row_keys) if rk == db_k.upper()]
            if hit_indices:
                for hi in hit_indices:
                    df_target.at[hi, mod_c_opt] = mod_v
                    df_target.at[hi, tid_c_opt] = db_k
                    df_target.at[hi, tname_c_opt] = tname_v
                    df_target.at[hi, down_c_opt] = "TRUE" if hd_v else "FALSE"
                    df_target.at[hi, hrs_c_opt] = str(hrs_v)
                    df_target.at[hi, rec_c_opt] = packed_v
                    df_target.at[hi, upd_c_opt] = now_cc_str
                    if st_c_opt:
                        df_target.at[hi, st_c_opt] = st_v
                    if oth_c_opt:
                        df_target.at[hi, oth_c_opt] = oth_v
                return df_target
            else:
                nr = {c: "" for c in df_target.columns}
                nr[mod_c_opt] = mod_v
                nr[tid_c_opt] = db_k
                nr[tname_c_opt] = tname_v
                nr[down_c_opt] = "TRUE" if hd_v else "FALSE"
                nr[hrs_c_opt] = str(hrs_v)
                nr[rec_c_opt] = packed_v
                nr[upd_c_opt] = now_cc_str
                if st_c_opt:
                    nr[st_c_opt] = st_v
                if oth_c_opt:
                    nr[oth_c_opt] = oth_v
                return pd.concat([df_target, pd.DataFrame([nr])], ignore_index=True)

        # 若此機台在雲端已有舊版紀錄且尚未建立過 TOOL_HIST:: 快照，先自動封存一筆修改前基準快照，確保首次修改前內容不遺失
        extra_hist_snapshots = []
        prev_tool_info = case_db_map.get(save_db_key.upper())
        has_any_hist_rows = any(
            parse_tool_history_parent_key(str(r.get(tid_c_opt, ""))) == save_db_key.upper()
            for _, r in df_c_opt.iterrows()
        )
        if prev_tool_info and not has_any_hist_rows and (
            str(prev_tool_info.get("tool_record", "")).strip()
            or str(prev_tool_info.get("others_record", "")).strip()
        ):
            prev_ts_s = str(prev_tool_info.get("updated_at", "")).strip() or "2026-01-01 00:00:00"
            base_hist_key = make_tool_history_db_key(save_db_key, prev_ts_s)
            prev_st_s = str(prev_tool_info.get("tool_state", "UP")).strip().upper()
            prev_hd_b = bool(prev_tool_info.get("had_downtime", False))
            prev_hrs_s = _format_hours_str(prev_tool_info.get("downtime_hours", "0"))
            prev_rec_s = str(prev_tool_info.get("tool_record", "")).strip()
            prev_oth_s = str(prev_tool_info.get("others_record", "")).strip()
            prev_packed = pack_tool_state_and_record(prev_st_s, prev_rec_s, prev_oth_s)
            nr_base = {c: "" for c in df_c_opt.columns}
            nr_base[mod_c_opt] = ca["module"]
            nr_base[tid_c_opt] = base_hist_key
            nr_base[tname_c_opt] = ca["tool_name"]
            nr_base[down_c_opt] = "TRUE" if prev_hd_b else "FALSE"
            nr_base[hrs_c_opt] = prev_hrs_s
            nr_base[rec_c_opt] = prev_packed
            nr_base[upd_c_opt] = prev_ts_s
            if st_c_opt:
                nr_base[st_c_opt] = prev_st_s
            if oth_c_opt:
                nr_base[oth_c_opt] = prev_oth_s
            df_c_opt = pd.concat([df_c_opt, pd.DataFrame([nr_base])], ignore_index=True)
            extra_hist_snapshots.append({
                "hist_key": base_hist_key,
                "tool_state": prev_st_s,
                "had_downtime": prev_hd_b,
                "downtime_hours": prev_hrs_s,
                "tool_record": prev_rec_s,
                "others_record": prev_oth_s,
                "updated_at": prev_ts_s,
            })

        df_c_opt = _upsert_local_case_row(
            df_c_opt,
            save_db_key,
            ca["module"],
            ca["tool_name"],
            chosen_state,
            ca["had_downtime"],
            ca["downtime_hours"],
            packed_local,
            raw_oth_local,
        )

        # 同步新增本次儲存之歷史編輯快照 (TOOL_HIST::<DB_KEY>::<STAMP>)
        curr_hist_key = make_tool_history_db_key(save_db_key, now_cc_str)
        nr_hist = {c: "" for c in df_c_opt.columns}
        nr_hist[mod_c_opt] = ca["module"]
        nr_hist[tid_c_opt] = curr_hist_key
        nr_hist[tname_c_opt] = ca["tool_name"]
        nr_hist[down_c_opt] = "TRUE" if ca["had_downtime"] else "FALSE"
        nr_hist[hrs_c_opt] = str(ca["downtime_hours"])
        nr_hist[rec_c_opt] = packed_local
        nr_hist[upd_c_opt] = now_cc_str
        if st_c_opt:
            nr_hist[st_c_opt] = chosen_state
        if oth_c_opt:
            nr_hist[oth_c_opt] = raw_oth_local
        df_c_opt = pd.concat([df_c_opt, pd.DataFrame([nr_hist])], ignore_index=True)

        sibling_jobs = []

        set_optimistic_sheet_df("case_center", df_c_opt)
        df_case_db = df_c_opt
        case_db_map, abnormal_case_db_map, _ = _parse_case_db_to_map(df_case_db)

        # 2. 將貼圖上傳圖床與 GAS POST 寫入丟到背景執行緒，本輪當下直接繼續渲染更新後的表格 (連 st.rerun 都省掉！)
        def _bg_case_save_job(
            ca_snap=dict(ca),
            db_k=save_db_key,
            st_snap=chosen_state,
            ts_snap=now_cc_str,
            dts_snap=dts_to_save,
            sibs=list(sibling_jobs),
            hist_k_curr=curr_hist_key,
            pre_hists=list(extra_hist_snapshots),
        ):
            res_rec = _resolve_pasted_images_before_save(ca_snap.get("tool_record", ""))
            res_oth = _resolve_pasted_images_before_save(ca_snap.get("others_record", ""))
            pk_main = pack_tool_state_and_record(st_snap, res_rec, res_oth, downtime_ts=dts_snap)

            payloads = []
            for ph in pre_hists:
                ph_rec = _resolve_pasted_images_before_save(ph["tool_record"])
                ph_oth = _resolve_pasted_images_before_save(ph["others_record"])
                payloads.append({
                    "action": "update_tool_case",
                    "module": ca_snap["module"],
                    "tool_id": ph["hist_key"],
                    "tool_name": ca_snap["tool_name"],
                    "tool_status": ph["tool_state"],
                    "had_downtime": ph["had_downtime"],
                    "downtime_hours": ph["downtime_hours"],
                    "tool_record": pack_tool_state_and_record(ph["tool_state"], ph_rec, ph_oth),
                    "others": ph_oth,
                    "updated_at": ph["updated_at"],
                })

            payloads.append({
                "action": "update_tool_case",
                "module": ca_snap["module"],
                "tool_id": db_k,
                "tool_name": ca_snap["tool_name"],
                "tool_status": st_snap,
                "had_downtime": ca_snap["had_downtime"],
                "downtime_hours": ca_snap["downtime_hours"],
                "tool_record": pk_main,
                "others": res_oth,
                "updated_at": ts_snap,
            })
            payloads.append({
                "action": "update_tool_case",
                "module": ca_snap["module"],
                "tool_id": hist_k_curr,
                "tool_name": ca_snap["tool_name"],
                "tool_status": st_snap,
                "had_downtime": ca_snap["had_downtime"],
                "downtime_hours": ca_snap["downtime_hours"],
                "tool_record": pk_main,
                "others": res_oth,
                "updated_at": ts_snap,
            })
            for s_mod, s_dbk, s_tname, s_rec, s_oth in sibs:
                s_rec_res = _resolve_pasted_images_before_save(s_rec)
                s_oth_res = _resolve_pasted_images_before_save(s_oth)
                payloads.append({
                    "action": "update_tool_case",
                    "module": s_mod,
                    "tool_id": s_dbk,
                    "tool_name": s_tname,
                    "tool_status": st_snap,
                    "had_downtime": ca_snap["had_downtime"],
                    "downtime_hours": ca_snap["downtime_hours"],
                    "tool_record": pack_tool_state_and_record(st_snap, s_rec_res, s_oth_res),
                    "others": s_oth_res,
                    "updated_at": ts_snap,
                })

            for pl_item in payloads:
                r = requests.post(MY_ORGANIZATION_GAS_URL, json=pl_item, timeout=30)
                if not (r.status_code == 200 and "Success" in r.text):
                    return f"GAS 回應失敗 ({r.status_code}): {r.text[:160]}"
            return ""

        enqueue_background_cloud_job(
            f"Case Center {ca['tool_id']} ({ca['tool_name']})",
            _bg_case_save_job,
            affected_sheets=("case_center",),
        )
        st.session_state.case_tool_table_ver += 1
        try:
            st.toast(f"已即時更新 {ca['tool_id']} ({ca['tool_name']}) 機況為 {chosen_state}（背景同步試算表中）", icon="⚡")
        except Exception:
            pass

    if "cc_legacy_crpt_maintenance_action" in st.session_state:
        maint_mode = st.session_state.pop("cc_legacy_crpt_maintenance_action", "")
        tw_tz_m = datetime.timezone(datetime.timedelta(hours=8))
        now_m_str = datetime.datetime.now(tw_tz_m).strftime("%Y-%m-%d %H:%M:%S")
        migrated_cnt = 0
        maint_err = ""

        if df_case_db is not None and not df_case_db.empty:
            tid_c_m = next((c for c in df_case_db.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
            mod_c_m = next((c for c in df_case_db.columns if "module" in str(c).lower()), "Module")
            tname_c_m = next((c for c in df_case_db.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")

            if maint_mode == "migrate_and_clean":
                with st.spinner("☁️ 正在將舊版分段結案報告轉存至 Google Drive 並清理試算表分段列..."):
                    for case_k_u, abn_info in list(abnormal_case_db_map.items()):
                        c_meta_old = abn_info.get("closure_meta") or {}
                        if c_meta_old.get("mode") != "chunks":
                            continue
                        chunks_old = abn_info.get("closure_chunks") or []
                        need_n = int(c_meta_old.get("count", 0) or 0)
                        if not chunks_old or (need_n > 0 and (len(chunks_old) < need_n or any(not x for x in chunks_old[:need_n]))):
                            continue
                        try:
                            raw_bytes_old = decode_crpt_chunks_to_file_bytes(chunks_old[:need_n] if need_n > 0 else chunks_old)
                        except Exception:
                            continue
                        if not raw_bytes_old:
                            continue
                        f_nm_old = str(c_meta_old.get("name") or "Closure_Report.pptx").strip()
                        f_mm_old = str(c_meta_old.get("mime") or guess_closure_report_mime(f_nm_old)).strip()
                        parts_k = case_k_u.split("::")
                        wid_k = parts_k[1] if len(parts_k) >= 2 else ""
                        up_m = upload_closure_report_to_gas_drive(
                            orig_fname=f_nm_old,
                            mime_type=f_mm_old,
                            file_bytes=raw_bytes_old,
                            wafer_id=wid_k,
                            cleanup_case_key=case_k_u,
                        )
                        if not up_m.get("ok"):
                            maint_err = up_m.get("error", "上傳至 Google Drive 失敗")
                            break

                        new_url_meta = {
                            "mode": "url",
                            "name": f_nm_old,
                            "url": up_m["url"],
                            "file_id": up_m.get("file_id", ""),
                            "size": len(raw_bytes_old),
                        }
                        hit_r = df_case_db[df_case_db[tid_c_m].astype(str).str.strip().str.upper() == case_k_u]
                        mod_v_m = str(hit_r.iloc[0].get(mod_c_m, "")).strip() if not hit_r.empty else ""
                        tnm_v_m = str(hit_r.iloc[0].get(tname_c_m, "")).strip() if not hit_r.empty else ""
                        pk_migrated = pack_abnormal_case_record(
                            abn_info.get("status", "Open"),
                            abn_info.get("feedback", ""),
                            defect_type=abn_info.get("defect_type", ""),
                            closure_meta=new_url_meta,
                            filed_time=abn_info.get("filed_time", ""),
                        )
                        pl_upd_m = {
                            "action": "update_tool_case",
                            "module": mod_v_m,
                            "tool_id": case_k_u,
                            "tool_name": tnm_v_m,
                            "tool_status": abn_info.get("status", "Open"),
                            "had_downtime": False,
                            "downtime_hours": "0",
                            "tool_record": pk_migrated,
                            "others": abn_info.get("defect_type", ""),
                            "updated_at": now_m_str,
                        }
                        requests.post(MY_ORGANIZATION_GAS_URL, json=pl_upd_m, timeout=30)
                        migrated_cnt += 1

            if not maint_err:
                with st.spinner("🧹 正在從 Google 試算表刪除所有 ::CRPT:: 分段列..."):
                    cl_res = cleanup_gas_crpt_rows(all_crpt=True)
                if not cl_res.get("ok"):
                    maint_err = cl_res.get("error", "清理失敗")
                else:
                    if maint_mode == "purge_only":
                        for case_k_u, abn_info in list(abnormal_case_db_map.items()):
                            if (abn_info.get("closure_meta") or {}).get("mode") == "chunks":
                                hit_r = df_case_db[df_case_db[tid_c_m].astype(str).str.strip().str.upper() == case_k_u]
                                mod_v_m = str(hit_r.iloc[0].get(mod_c_m, "")).strip() if not hit_r.empty else ""
                                tnm_v_m = str(hit_r.iloc[0].get(tname_c_m, "")).strip() if not hit_r.empty else ""
                                pk_purged = pack_abnormal_case_record(
                                    abn_info.get("status", "Open"),
                                    abn_info.get("feedback", ""),
                                    defect_type=abn_info.get("defect_type", ""),
                                    closure_meta={},
                                    filed_time=abn_info.get("filed_time", ""),
                                )
                                requests.post(
                                    MY_ORGANIZATION_GAS_URL,
                                    json={
                                        "action": "update_tool_case",
                                        "module": mod_v_m,
                                        "tool_id": case_k_u,
                                        "tool_name": tnm_v_m,
                                        "tool_status": abn_info.get("status", "Open"),
                                        "had_downtime": False,
                                        "downtime_hours": "0",
                                        "tool_record": pk_purged,
                                        "others": abn_info.get("defect_type", ""),
                                        "updated_at": now_m_str,
                                    },
                                    timeout=30,
                                )
                    del_n = cl_res.get("deleted_crpt_rows", 0)
                    clear_all_caches_and_overrides()
                    st.session_state.case_tool_table_ver += 1
                    st.session_state._instant_toast_msg = (
                        f"✅ 已轉存 {migrated_cnt} 份結案報告至 Google Drive，並從試算表清除 {del_n} 列分段亂碼！"
                        if maint_mode == "migrate_and_clean"
                        else f"✅ 已從試算表清除 {del_n} 列 ::CRPT:: 分段編碼！"
                    )
                    st.rerun()

        if maint_err:
            st.error(f"⚠️ 執行清理時發生異常：{maint_err}")

    if "abnormal_case_save_action" in st.session_state:
        abn = st.session_state.abnormal_case_save_action
        del st.session_state["abnormal_case_save_action"]
        st.session_state.case_notepad_open = False

        tw_tz_ab = datetime.timezone(datetime.timedelta(hours=8))
        now_ab_str = datetime.datetime.now(tw_tz_ab).strftime("%Y-%m-%d %H:%M:%S")
        abn_db_key = str(abn["db_key"]).strip().upper()
        abn_status = normalize_case_track_status(abn.get("status", "Open"))
        abn_dtype = str(abn.get("defect_type", "")).strip()
        abn_ftime = str(abn.get("filed_time", "")).strip()
        abn_fb_local = str(abn.get("feedback", "")).strip()

        # 解析結案報告變更：新上傳至 Google Drive > 新貼上外部連結 > 移除現有報告 > 維持現有報告 (全程 0 ::CRPT:: 分段列)
        prev_cr_meta = dict(abn.get("existing_cr_meta") or {})
        up_drive_meta = abn.get("uploaded_drive_meta")
        cr_url_in = str(abn.get("cr_url_input", "")).strip()
        remove_cr_flag = bool(abn.get("remove_cr", False))
        need_cleanup_old_crpt = False

        if isinstance(up_drive_meta, dict) and up_drive_meta.get("url"):
            final_cr_meta = dict(up_drive_meta)
            if prev_cr_meta.get("mode") == "chunks":
                need_cleanup_old_crpt = True
        elif cr_url_in and not remove_cr_flag:
            url_disp_nm = prev_cr_meta.get("name") if (prev_cr_meta.get("mode") == "url" and prev_cr_meta.get("url") == cr_url_in) else ""
            if not url_disp_nm:
                tail_u = cr_url_in.rstrip("/").split("/")[-1].split("?")[0]
                url_disp_nm = tail_u if (tail_u and len(tail_u) <= 36) else "雲端結案報告"
            final_cr_meta = {
                "mode": "url",
                "name": url_disp_nm,
                "url": cr_url_in,
            }
            if prev_cr_meta.get("mode") == "chunks":
                need_cleanup_old_crpt = True
        elif remove_cr_flag or (prev_cr_meta.get("mode") == "url" and not cr_url_in):
            final_cr_meta = {}
            if prev_cr_meta.get("mode") == "chunks":
                need_cleanup_old_crpt = True
        else:
            final_cr_meta = prev_cr_meta

        packed_abn_local = pack_abnormal_case_record(
            abn_status, abn_fb_local, defect_type=abn_dtype, closure_meta=final_cr_meta, filed_time=abn_ftime
        )

        std_cc_cols_ab = ["Module", "Tool ID", "Tool Name", "Had Downtime", "Downtime Hours", "Tool Record", "Updated At"]
        if df_case_db is None or df_case_db.empty:
            df_ab_opt = pd.DataFrame(columns=std_cc_cols_ab)
        else:
            df_ab_opt = df_case_db.copy()
            for sc in std_cc_cols_ab:
                if sc not in df_ab_opt.columns:
                    df_ab_opt[sc] = ""

        tid_ab_c = next((c for c in df_ab_opt.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        tname_ab_c = next((c for c in df_ab_opt.columns if "tool name" in str(c).lower() or "名稱" in str(c)), "Tool Name")
        mod_ab_c = next((c for c in df_ab_opt.columns if "module" in str(c).lower()), "Module")
        down_ab_c = next((c for c in df_ab_opt.columns if "had downtime" in str(c).lower() or "停機" in str(c)), "Had Downtime")
        hrs_ab_c = next((c for c in df_ab_opt.columns if "hours" in str(c).lower() or "時數" in str(c)), "Downtime Hours")
        rec_ab_c = next((c for c in df_ab_opt.columns if "record" in str(c).lower() or "紀錄" in str(c)), "Tool Record")
        upd_ab_c = next((c for c in df_ab_opt.columns if "updated" in str(c).lower() or "時間" in str(c)), "Updated At")
        st_ab_c = next((c for c in df_ab_opt.columns if "status" in str(c).lower() or "state" in str(c).lower() or "機況" in str(c)), "")
        oth_ab_c = next((c for c in df_ab_opt.columns if "other" in str(c).lower() or "其他" in str(c)), "")

        def _upsert_abn_row_local(df_t, key_u, rec_val, st_val="", dt_val=""):
            hits = [i_r for i_r, r in df_t.iterrows() if str(r.get(tid_ab_c, "")).strip().upper() == key_u]
            if hits:
                for hi in hits:
                    df_t.at[hi, mod_ab_c] = abn["module"]
                    df_t.at[hi, tid_ab_c] = key_u
                    df_t.at[hi, tname_ab_c] = abn["tool_name"]
                    df_t.at[hi, down_ab_c] = "FALSE"
                    df_t.at[hi, hrs_ab_c] = "0"
                    df_t.at[hi, rec_ab_c] = rec_val
                    df_t.at[hi, upd_ab_c] = now_ab_str
                    if st_ab_c:
                        df_t.at[hi, st_ab_c] = st_val
                    if oth_ab_c:
                        df_t.at[hi, oth_ab_c] = dt_val
                return df_t
            nr_new = {c: "" for c in df_t.columns}
            nr_new[mod_ab_c] = abn["module"]
            nr_new[tid_ab_c] = key_u
            nr_new[tname_ab_c] = abn["tool_name"]
            nr_new[down_ab_c] = "FALSE"
            nr_new[hrs_ab_c] = "0"
            nr_new[rec_ab_c] = rec_val
            nr_new[upd_ab_c] = now_ab_str
            if st_ab_c:
                nr_new[st_ab_c] = st_val
            if oth_ab_c:
                nr_new[oth_ab_c] = dt_val
            return pd.concat([df_t, pd.DataFrame([nr_new])], ignore_index=True)

        if need_cleanup_old_crpt or (isinstance(up_drive_meta, dict) and up_drive_meta.get("url")):
            crpt_prefix_u = f"{abn_db_key}::CRPT::"
            keep_mask = ~df_ab_opt[tid_ab_c].astype(str).str.strip().str.upper().str.startswith(crpt_prefix_u)
            df_ab_opt = df_ab_opt[keep_mask].reset_index(drop=True)

        df_ab_opt = _upsert_abn_row_local(df_ab_opt, abn_db_key, packed_abn_local, abn_status, abn_dtype)

        set_optimistic_sheet_df("case_center", df_ab_opt)
        df_case_db = df_ab_opt
        case_db_map, abnormal_case_db_map, _ = _parse_case_db_to_map(df_case_db)

        def _bg_abn_case_save_job(
            ab_snap=dict(abn),
            db_k=abn_db_key,
            st_s=abn_status,
            dt_s=abn_dtype,
            ft_s=abn_ftime,
            cr_meta_s=dict(final_cr_meta),
            clean_old_crpt=bool(need_cleanup_old_crpt),
            ts_s=now_ab_str,
        ):
            if clean_old_crpt:
                cleanup_gas_crpt_rows(case_key=db_k, all_crpt=False)

            res_fb = _resolve_pasted_images_before_save(ab_snap.get("feedback", ""))
            pk_cloud = pack_abnormal_case_record(st_s, res_fb, defect_type=dt_s, closure_meta=cr_meta_s, filed_time=ft_s)
            pl_ab = {
                "action": "update_tool_case",
                "module": ab_snap["module"],
                "tool_id": db_k,
                "tool_name": ab_snap["tool_name"],
                "tool_status": st_s,
                "had_downtime": False,
                "downtime_hours": "0",
                "tool_record": pk_cloud,
                "others": dt_s,
                "updated_at": ts_s,
            }
            r = requests.post(MY_ORGANIZATION_GAS_URL, json=pl_ab, timeout=30)
            if not (r.status_code == 200 and "Success" in r.text):
                return f"Case Feedback 同步失敗 ({r.status_code}): {r.text[:160]}"
            return ""

        enqueue_background_cloud_job(
            f"Case Center {abn.get('wafer_id', '')} S{abn.get('step', '')} ({abn_status})",
            _bg_abn_case_save_job,
            affected_sheets=("case_center",),
        )
        st.session_state.case_tool_table_ver += 1
        try:
            st.toast(f"已即時更新 {abn.get('wafer_id', '')} (Step {abn.get('step', '')}) Case 狀態為 {abn_status}（背景同步雲端中）", icon="⚡")
        except Exception:
            pass

    _cc_cache_sig = (id(df_route_cc), id(df_case_db), id(df_spc_cc), id(df_logs_cc), sat_cycle_str_cc)
    _cc_cached_bundle = st.session_state.get("_cc_assembled_cache")
    if _cc_cached_bundle and _cc_cached_bundle.get("sig") == _cc_cache_sig:
        module_summary_rows = _cc_cached_bundle["module_summary_rows"]
        tool_detail_map = _cc_cached_bundle["tool_detail_map"]
        tool_wip_wafers_map = _cc_cached_bundle["tool_wip_wafers_map"]
        ooc_cases_list = _cc_cached_bundle["ooc_cases_list"]
        defect_cases_list = _cc_cached_bundle["defect_cases_list"]
    else:
        module_wip_counts = {m: 0 for m in CASE_CENTER_MODULES}
        module_ooc_counts = {m: 0 for m in CASE_CENTER_MODULES}
        module_defect_counts = {m: 0 for m in CASE_CENTER_MODULES}
        module_ooc_details = {m: [] for m in CASE_CENTER_MODULES}
        module_defect_details = {m: [] for m in CASE_CENTER_MODULES}
        ooc_cases_list = []
        defect_cases_list = []
        tool_wip_counts = {}
        tool_wip_wafers_map = {}
        for m, tid, _ in CASE_CENTER_TOOLS:
            tool_wip_counts[(m, tid)] = 0
            tool_wip_wafers_map[(m, tid)] = []
        mod_norm_lookup = {m.upper(): m for m in CASE_CENTER_MODULES}

        spc_specs_cc, spc_recs_cc = build_spc_group_specs_and_records(df_route_cc, df_spc_cc)

        log_latest_time_map = {}
        log_checkout_time_map = {}
        if df_logs_cc is not None and not df_logs_cc.empty:
            lw_c = [c for c in df_logs_cc.columns if "wafer" in str(c).lower() or "晶圓" in str(c)]
            ls_c = next((c for c in df_logs_cc.columns if str(c).strip().lower() in ["step", "step no", "step no."]), "Step")
            lt_c = next((c for c in df_logs_cc.columns if "check out" in str(c).lower() or "time" in str(c).lower()), "Check out Time")
            la_c = next((c for c in df_logs_cc.columns if str(c).strip().lower() == "action"), "")
            if lw_c and ls_c in df_logs_cc.columns and lt_c in df_logs_cc.columns:
                act_vals_l = df_logs_cc[la_c].tolist() if (la_c and la_c in df_logs_cc.columns) else [""] * len(df_logs_cc)
                for wv_l, sv_l, tv_l, av_l in zip(df_logs_cc[lw_c[0]].tolist(), df_logs_cc[ls_c].tolist(), df_logs_cc[lt_c].tolist(), act_vals_l):
                    tv_s = str(tv_l or "").strip()
                    if _ppt_parse_dt(tv_s) is not None:
                        k_ws = (str(wv_l).strip().upper(), clean_step(sv_l))
                        log_latest_time_map[k_ws] = tv_s
                        if str(av_l or "").strip().upper() == "CHECK OUT":
                            log_checkout_time_map[k_ws] = tv_s

        if not df_route_cc.empty:
            w_col = next((c for c in df_route_cc.columns if str(c).strip().lower() in ["wafer id", "id", "wafer"]), "Wafer ID")
            s_col = next((c for c in df_route_cc.columns if str(c).strip().lower() in ["step", "step no.", "step no"]), "Step")
            m_col = next((c for c in df_route_cc.columns if "module" in str(c).lower()), "Module")
            t_col = next((c for c in df_route_cc.columns if "tool" in str(c).lower()), "Process Tool")
            rec_p_col = next((c for c in df_route_cc.columns if "recipe" in str(c).lower()), "Recipe")
            cp_c_cc = next((c for c in df_route_cc.columns if "check point" in str(c).lower()), "Check point")
            own_c_cc = next((c for c in df_route_cc.columns if "owner" in str(c).lower()), "Stage Owner")
            res_img_col = next((c for c in df_route_cc.columns if str(c).strip().lower() == "result"), "Result")
            f_col = next((c for c in df_route_cc.columns if "check out" in str(c).lower()), "Check out Time")
            d_col = next(
                (c for c in df_route_cc.columns if "step description" in str(c).lower() or (
                    "description" in str(c).lower() and "defect" not in str(c).lower()
                )),
                "Step description",
            )
            def_desc_col_cc = find_defect_desc_col(df_route_cc.columns) or ""
            tech_col_cc = find_tech_col(df_route_cc.columns) or ""
            spc_d_col = next((c for c in df_route_cc.columns if str(c).strip().lower() == "spc data"), "")
            spc_g_col = next((c for c in df_route_cc.columns if str(c).strip().lower() in ("spc group", "spc_group")), "")
            tgt_c_cc = next((c for c in df_route_cc.columns if str(c).strip().lower() == "target"), "")
            ucl_c_cc = next((c for c in df_route_cc.columns if str(c).strip().lower() == "ucl"), "")
            lcl_c_cc = next((c for c in df_route_cc.columns if str(c).strip().lower() == "lcl"), "")
            spc_r_col = next((c for c in df_route_cc.columns if str(c).strip().lower() in ("spc result", "spc_result")), "")

            if w_col in df_route_cc.columns:
                w_list_cc = df_route_cc[w_col].tolist()
                f_opt_raw = [str(x).strip() for x in df_route_cc[f_col].tolist()] if f_col in df_route_cc.columns else [""] * len(w_list_cc)
                f_list_cc = [x.upper() for x in f_opt_raw]
                m_list_cc = df_route_cc[m_col].tolist() if m_col in df_route_cc.columns else [""] * len(w_list_cc)
                t_list_cc = df_route_cc[t_col].tolist() if t_col in df_route_cc.columns else [""] * len(w_list_cc)
                rec_p_list = df_route_cc[rec_p_col].tolist() if rec_p_col in df_route_cc.columns else [""] * len(w_list_cc)
                cp_list_cc = df_route_cc[cp_c_cc].tolist() if cp_c_cc in df_route_cc.columns else [""] * len(w_list_cc)
                own_list_cc = df_route_cc[own_c_cc].tolist() if own_c_cc in df_route_cc.columns else [""] * len(w_list_cc)
                res_img_list = df_route_cc[res_img_col].tolist() if res_img_col in df_route_cc.columns else [""] * len(w_list_cc)
                s_list_cc = df_route_cc[s_col].tolist() if s_col in df_route_cc.columns else [""] * len(w_list_cc)
                d_list_cc = df_route_cc[d_col].tolist() if d_col in df_route_cc.columns else [""] * len(w_list_cc)
                def_desc_list = df_route_cc[def_desc_col_cc].tolist() if def_desc_col_cc and def_desc_col_cc in df_route_cc.columns else [""] * len(w_list_cc)
                tech_list_cc = df_route_cc[tech_col_cc].tolist() if tech_col_cc and tech_col_cc in df_route_cc.columns else [""] * len(w_list_cc)
                spc_d_list = df_route_cc[spc_d_col].tolist() if spc_d_col and spc_d_col in df_route_cc.columns else [""] * len(w_list_cc)
                spc_g_list = df_route_cc[spc_g_col].tolist() if spc_g_col and spc_g_col in df_route_cc.columns else [""] * len(w_list_cc)
                tgt_list_cc = df_route_cc[tgt_c_cc].tolist() if tgt_c_cc and tgt_c_cc in df_route_cc.columns else [""] * len(w_list_cc)
                ucl_list_cc = df_route_cc[ucl_c_cc].tolist() if ucl_c_cc and ucl_c_cc in df_route_cc.columns else [""] * len(w_list_cc)
                lcl_list_cc = df_route_cc[lcl_c_cc].tolist() if lcl_c_cc and lcl_c_cc in df_route_cc.columns else [""] * len(w_list_cc)
                spc_r_list = df_route_cc[spc_r_col].tolist() if spc_r_col and spc_r_col in df_route_cc.columns else [""] * len(w_list_cc)

                # 同步彙整母表 (route_template) 各 SPC Group 已有數值之點位，確保即使未填 5 點亦能於 SPC Chart 完整繪出並標紅點
                route_spc_pts_by_grp = {}
                for r_i_all in range(len(w_list_cc)):
                    if f_list_cc[r_i_all] == "SKIP":
                        continue
                    g_s_all = str(spc_g_list[r_i_all] or "").strip()
                    w_s_all = str(w_list_cc[r_i_all] or "").strip()
                    v_f_all = _parse_first_float(spc_d_list[r_i_all])
                    if g_s_all and w_s_all and v_f_all is not None:
                        route_spc_pts_by_grp.setdefault(g_s_all.upper(), []).append({
                            "wafer_id": w_s_all,
                            "avg": v_f_all,
                            "time": format_spc_time_str(f_opt_raw[r_i_all]),
                        })

                def _build_merged_spc_series(grp_name, focus_w, focus_val_num):
                    g_u = str(grp_name or "").strip().upper()
                    matched_k = _find_matching_spc_group_key(spc_recs_cc, grp_name)
                    base_pts = [
                        {"wafer_id": str(p["wafer_id"]).strip(), "avg": float(p["avg"]), "time": str(p.get("time", ""))}
                        for p in (spc_recs_cc.get(matched_k, []) if matched_k else [])
                    ]
                    seen_w = {p["wafer_id"].upper(): idx_p for idx_p, p in enumerate(base_pts)}
                    for rp in route_spc_pts_by_grp.get(g_u, []):
                        wu = rp["wafer_id"].upper()
                        if wu not in seen_w:
                            seen_w[wu] = len(base_pts)
                            base_pts.append(dict(rp))
                        elif wu == str(focus_w).strip().upper() and focus_val_num is not None:
                            base_pts[seen_w[wu]]["avg"] = float(focus_val_num)
                    if focus_val_num is not None and str(focus_w).strip().upper() not in seen_w:
                        base_pts.append({"wafer_id": str(focus_w).strip(), "avg": float(focus_val_num), "time": ""})
                    return base_pts

                def _resolve_case_module_and_tool(wafer_idxs, pos_in_wafer, is_15_flag=True):
                    """回傳異常歸屬之 (Module, Tool ID, Tool Name, 製程Section, 製程Step, 製程步驟描述)"""
                    row_i = wafer_idxs[pos_in_wafer]
                    c_mod = mod_norm_lookup.get(str(m_list_cc[row_i]).strip().upper(), "")
                    c_tool = _match_route_tool_to_canonical(str(t_list_cc[row_i]).strip())
                    target_idx = None
                    if c_mod and c_mod != "ME":
                        target_idx = row_i
                    elif not c_mod and c_tool:
                        for cm_cand, ctid_cand, _ in CASE_CENTER_TOOLS:
                            if ctid_cand.upper() == c_tool.upper() and cm_cand != "ME":
                                target_idx = row_i
                                break

                    if target_idx is None:
                        for back_p in range(pos_in_wafer - 1, -1, -1):
                            bi = wafer_idxs[back_p]
                            if f_list_cc[bi] == "SKIP":
                                continue
                            bm_raw = str(m_list_cc[bi]).strip()
                            bt_canon = _match_route_tool_to_canonical(str(t_list_cc[bi]).strip())
                            if is_me_measurement_step(bm_raw, bt_canon):
                                continue
                            target_idx = bi
                            break

                    if target_idx is None:
                        target_idx = row_i

                    t_mod_raw = str(m_list_cc[target_idx]).strip()
                    t_tool_raw = str(t_list_cc[target_idx]).strip()
                    t_desc_raw = str(d_list_cc[target_idx]).strip()
                    t_rec_raw = str(rec_p_list[target_idx]).strip()
                    proc_step_s = clean_step(s_list_cc[target_idx]) or str(pos_in_wafer + 1)
                    proc_sec_s = _ppt_get_section_name(proc_step_s, is_15_flag)
                    canon_tid = _match_route_tool_to_canonical(t_tool_raw)
                    canon_mod = mod_norm_lookup.get(t_mod_raw.upper(), "")
                    resolved_tname = ""

                    if canon_tid.upper() == "SE-003":
                        comb_u = f"{t_tool_raw} {t_desc_raw} {t_rec_raw}".upper()
                        if "CU" in comb_u and "TI" not in comb_u and "AL" not in comb_u:
                            resolved_tname = "Sputter-Cu"
                        elif ("TI" in comb_u or "AL" in comb_u) and "CU" in comb_u:
                            resolved_tname = "Sputter-Ti/Al & Cu"
                        else:
                            resolved_tname = "Sputter-Ti/Al"
                        canon_mod = canon_mod or "PVD"
                    else:
                        for cm_cand, ctid_cand, ctname_cand in CASE_CENTER_TOOLS:
                            if ctid_cand.upper() == canon_tid.upper():
                                resolved_tname = ctname_cand
                                if not canon_mod:
                                    canon_mod = cm_cand
                                break

                    final_mod = canon_mod or "ME"
                    final_tid = canon_tid or "—"
                    final_tname = resolved_tname or t_desc_raw or final_tid
                    return final_mod, final_tid, final_tname, proc_sec_s, proc_step_s, t_desc_raw

                wafer_buckets = {}
                for idx_cc, wid_raw in enumerate(w_list_cc):
                    wid_s = str(wid_raw).strip()
                    if wid_s:
                        wafer_buckets.setdefault(wid_s, []).append(idx_cc)

                for wid_s, idxs in wafer_buckets.items():
                    # 判斷此晶圓屬於 TSV1.5 (116 站) 或 TSV1.0 (92 站) 以精準對應製程 Section
                    w_tech_s = next((str(tech_list_cc[i]).strip() for i in idxs if str(tech_list_cc[i]).strip()), "")
                    w_steps_cleaned = [clean_step(s_list_cc[i]) for i in idxs]
                    has_dot_sub = any("." in sc for sc in w_steps_cleaned)
                    max_st_n = max(
                        [int(re.findall(r"\d+", sc)[0]) for sc in w_steps_cleaned if re.findall(r"\d+", sc)] or [0]
                    )
                    is_15_raw_w = ("1.5" in w_tech_s.upper() or "2.0" in w_tech_s.upper() or max_st_n > 92 or has_dot_sub) and ("1.0" not in w_tech_s.upper())
                    is_15_eff_w = is_15_raw_w and (not has_dot_sub)

                    wafer_issue_seq = 0
                    # 掃描此晶圓各站點之 SPC OOC Case 與 Wafer Check Defect Case (忽略 SKIP 站點)
                    for pos_i, r_idx in enumerate(idxs):
                        if f_list_cc[r_idx] == "SKIP":
                            continue
                        auto_ev = evaluate_spc_result_value(
                            spc_d_list[r_idx],
                            spc_g_list[r_idx],
                            tgt_list_cc[r_idx],
                            ucl_list_cc[r_idx],
                            lcl_list_cc[r_idx],
                        )
                        saved_res_u = str(spc_r_list[r_idx] or "").strip().upper()
                        eff_res_u = auto_ev.upper() if auto_ev else saved_res_u

                        if eff_res_u in ("OOC", "DEFECT"):
                            attr_mod, attr_tid, attr_tname, p_sec_s, p_step_s, p_desc_s = _resolve_case_module_and_tool(
                                idxs, pos_i, is_15_flag=is_15_eff_w
                            )
                            mod_abbr = map_module_to_issue_code(attr_mod)
                            st_lbl = clean_step(s_list_cc[r_idx])
                            desc_lbl = str(d_list_cc[r_idx] or "").strip()
                            det_owner_s = str(own_list_cc[r_idx] or "").strip()
                            mother_fco_s = str(f_opt_raw[r_idx] or "").strip()
                            # 重新進站時間：優先抓取母表當站 Check Out Time；若母表為非日期狀態則回查歷史 Check out 紀錄
                            reentry_fco_t = mother_fco_s if _ppt_parse_dt(mother_fco_s) is not None else log_checkout_time_map.get((wid_s.upper(), st_lbl), "")
                            raw_fco_t = mother_fco_s if _ppt_parse_dt(mother_fco_s) is not None else log_latest_time_map.get((wid_s.upper(), st_lbl), mother_fco_s)
                            # 重新進站收件人：抓取下一站 (略過 SKIP) 之 Stage Owner
                            nxt_stage_owner_s = ""
                            for nxt_p_i in range(pos_i + 1, len(idxs)):
                                nxt_ri = idxs[nxt_p_i]
                                if f_list_cc[nxt_ri] == "SKIP":
                                    continue
                                nxt_stage_owner_s = str(own_list_cc[nxt_ri] or "").strip()
                                break
                            def_desc_val = str(def_desc_list[r_idx] or "").strip()

                            if eff_res_u == "OOC":
                                wafer_issue_seq += 1
                                seq_tag = f"{wafer_issue_seq:02d}"
                                issue_id_s = f"ISS-{mod_abbr}-{seq_tag}"
                                qc_id_s = f"QC-{mod_abbr}-{seq_tag}"
                                act_id_s = f"ACT-{mod_abbr}-{seq_tag}"
                                evd_id_s = f"EVD-{mod_abbr}-{seq_tag}"

                                grp_lbl = str(spc_g_list[r_idx] or "").strip()
                                val_lbl = str(spc_d_list[r_idx] or "").strip()
                                c_db_key = make_abnormal_case_db_key("OOC", wid_s, st_lbl)
                                saved_abn = abnormal_case_db_map.get(c_db_key, {})
                                c_status = normalize_case_track_status(saved_abn.get("status", "Open"))
                                c_fb = str(saved_abn.get("feedback", "")).strip()
                                c_cr_meta = dict(saved_abn.get("closure_meta") or {})
                                raw_saved_ft_o = str(saved_abn.get("filed_time", "")).strip()
                                if raw_saved_ft_o.upper() == "NONE":
                                    eff_ft_o, is_cust_ft_o = "", True
                                elif format_filed_date_ampm_str(raw_saved_ft_o):
                                    eff_ft_o, is_cust_ft_o = format_filed_date_ampm_str(raw_saved_ft_o), True
                                else:
                                    eff_ft_o = format_filed_date_ampm_str(raw_fco_t) or format_filed_date_ampm_str(saved_abn.get("updated_at", ""))
                                    is_cust_ft_o = False

                                tgt_num = _parse_first_float(tgt_list_cc[r_idx])
                                ucl_num = _parse_first_float(ucl_list_cc[r_idx])
                                lcl_num = _parse_first_float(lcl_list_cc[r_idx])
                                val_num = _parse_first_float(val_lbl)
                                merged_pts = _build_merged_spc_series(grp_lbl, wid_s, val_num)
                                svg_chart = build_inline_spc_ooc_svg(grp_lbl, tgt_num, ucl_num, lcl_num, merged_pts, focus_wid=wid_s)

                                ooc_cases_list.append({
                                    "case_kind": "OOC",
                                    "db_key": c_db_key,
                                    "issue_id": issue_id_s,
                                    "qc_id": qc_id_s,
                                    "act_id": act_id_s,
                                    "evd_id": (evd_id_s if has_valid_closure_report(c_cr_meta) else ""),
                                    "Module": attr_mod,
                                    "proc_section": p_sec_s,
                                    "proc_step": p_step_s,
                                    "proc_step_desc": p_desc_s,
                                    "Tool ID": attr_tid,
                                    "Tool Name": attr_tname,
                                    "Status": c_status,
                                    "spc_group": grp_lbl,
                                    "spc_val": val_lbl,
                                    "target_str": str(tgt_list_cc[r_idx] or "").strip(),
                                    "ucl_str": str(ucl_list_cc[r_idx] or "").strip(),
                                    "lcl_str": str(lcl_list_cc[r_idx] or "").strip(),
                                    "wafer_id": wid_s,
                                    "filed_time": eff_ft_o,
                                    "filed_time_custom": is_cust_ft_o,
                                    "step": st_lbl,
                                    "step_desc": desc_lbl,
                                    "detect_owner": det_owner_s,
                                    "detect_time_raw": raw_fco_t,
                                    "reentry_time_raw": reentry_fco_t,
                                    "next_stage_owner": nxt_stage_owner_s,
                                    "defect_desc": def_desc_val,
                                    "closure_meta": c_cr_meta,
                                    "updated_at": str(saved_abn.get("updated_at", "")).strip(),
                                    "_raw_feedback": c_fb,
                                    "_chart_svg": svg_chart,
                                    "_spc_series_pts": merged_pts,
                                    "_tgt_num": tgt_num,
                                    "_ucl_num": ucl_num,
                                    "_lcl_num": lcl_num,
                                })

                                if attr_mod in module_ooc_counts:
                                    tag_s = f"[{issue_id_s}] {wid_s} S{st_lbl} ({c_status})" + (f" {grp_lbl}: {val_lbl}" if grp_lbl else "")
                                    module_ooc_details[attr_mod].append(tag_s)
                                    if c_status != "Close":
                                        module_ooc_counts[attr_mod] += 1

                            else:
                                cp_raw_s = re.sub(r"\s+", " ", str(cp_list_cc[r_idx] or "").strip())
                                img_raw_s = str(res_img_list[r_idx] or "").strip()
                                station_def_entries = parse_station_defect_entries(def_desc_val, img_raw_s)
                                total_sub_defs = len(station_def_entries)

                                for sub_pos, d_entry in enumerate(station_def_entries, 1):
                                    wafer_issue_seq += 1
                                    seq_tag = f"{wafer_issue_seq:02d}"
                                    issue_id_s = f"ISS-{mod_abbr}-{seq_tag}"
                                    qc_id_s = f"QC-{mod_abbr}-{seq_tag}"
                                    act_id_s = f"ACT-{mod_abbr}-{seq_tag}"
                                    evd_id_s = f"EVD-{mod_abbr}-{seq_tag}"

                                    sub_slot_idx = int(d_entry.get("idx", sub_pos) or sub_pos)
                                    c_db_key = make_abnormal_case_db_key("DEF", wid_s, st_lbl, sub_idx=sub_slot_idx)
                                    saved_abn = abnormal_case_db_map.get(c_db_key, {})
                                    c_status = normalize_case_track_status(saved_abn.get("status", "Open"))
                                    entry_dt_s = str(d_entry.get("defect_type", "")).strip()
                                    c_dtype = str(saved_abn.get("defect_type", "")).strip() or entry_dt_s or cp_raw_s or "待分類"
                                    c_fb = str(saved_abn.get("feedback", "")).strip()
                                    c_cr_meta = dict(saved_abn.get("closure_meta") or {})
                                    raw_saved_ft_d = str(saved_abn.get("filed_time", "")).strip()
                                    if raw_saved_ft_d.upper() == "NONE":
                                        eff_ft_d, is_cust_ft_d = "", True
                                    elif format_filed_date_ampm_str(raw_saved_ft_d):
                                        eff_ft_d, is_cust_ft_d = format_filed_date_ampm_str(raw_saved_ft_d), True
                                    else:
                                        eff_ft_d = format_filed_date_ampm_str(raw_fco_t) or format_filed_date_ampm_str(saved_abn.get("updated_at", ""))
                                        is_cust_ft_d = False
                                    entry_dd_s = str(d_entry.get("defect_desc", "")).strip()
                                    entry_img_str = join_result_image_urls(d_entry.get("imgs") or [])

                                    defect_cases_list.append({
                                        "case_kind": "DEF",
                                        "db_key": c_db_key,
                                        "sub_defect_idx": sub_pos,
                                        "sub_defect_total": total_sub_defs,
                                        "issue_id": issue_id_s,
                                        "qc_id": qc_id_s,
                                        "act_id": act_id_s,
                                        "evd_id": (evd_id_s if has_valid_closure_report(c_cr_meta) else ""),
                                        "Module": attr_mod,
                                        "proc_section": p_sec_s,
                                        "proc_step": p_step_s,
                                        "proc_step_desc": p_desc_s,
                                        "Tool ID": attr_tid,
                                        "Tool Name": attr_tname,
                                        "Status": c_status,
                                        "Defect Type": c_dtype,
                                        "wafer_id": wid_s,
                                        "filed_time": eff_ft_d,
                                        "filed_time_custom": is_cust_ft_d,
                                        "step": st_lbl,
                                        "step_desc": desc_lbl,
                                        "check_point": cp_raw_s,
                                        "detect_owner": det_owner_s,
                                        "detect_time_raw": raw_fco_t,
                                        "reentry_time_raw": reentry_fco_t,
                                        "next_stage_owner": nxt_stage_owner_s,
                                        "defect_desc": entry_dd_s,
                                        "defect_img_url": entry_img_str,
                                        "closure_meta": c_cr_meta,
                                        "updated_at": str(saved_abn.get("updated_at", "")).strip(),
                                        "_raw_feedback": c_fb,
                                    })

                                    if attr_mod in module_defect_counts:
                                        tag_d = f"[{issue_id_s}] {wid_s} S{st_lbl} ({c_status}) {c_dtype}"
                                        module_defect_details[attr_mod].append(tag_d)
                                        if c_status != "Close":
                                            module_defect_counts[attr_mod] += 1

                    if any(f_list_cc[i] == "SCRP" for i in idxs):
                        continue
                    act_i = None
                    is_banked = False
                    for i in idxs:
                        fv = f_list_cc[i]
                        if fv in ["", "NAN", "INPR", "HOLD", "BANK"]:
                            if fv == "BANK":
                                is_banked = True
                            else:
                                act_i = i
                            break
                    if is_banked or act_i is None:
                        continue

                    raw_mod = str(m_list_cc[act_i]).strip()
                    raw_tool = str(t_list_cc[act_i]).strip()
                    canon_mod = mod_norm_lookup.get(raw_mod.upper(), "")
                    canon_tool = _match_route_tool_to_canonical(raw_tool)

                    if canon_mod in module_wip_counts:
                        module_wip_counts[canon_mod] += 1

                    matched_pair = None
                    if (canon_mod, canon_tool) in tool_wip_counts:
                        matched_pair = (canon_mod, canon_tool)
                    else:
                        for cand_m, cand_tid, _ in CASE_CENTER_TOOLS:
                            if cand_tid.upper() == canon_tool.upper():
                                matched_pair = (cand_m, cand_tid)
                                break

                    if matched_pair is not None:
                        tool_wip_counts[matched_pair] += 1
                        tool_wip_wafers_map[matched_pair].append({
                            "wid": wid_s,
                            "step": clean_step(s_list_cc[act_i]),
                            "desc": str(d_list_cc[act_i]).strip(),
                        })

        module_summary_rows = []
        tool_detail_map = {m: [] for m in CASE_CENTER_MODULES}

        for m_name in CASE_CENTER_MODULES:
            down_badges = []
            module_tool_pills = []
            for mod_k, tid, tname in CASE_CENTER_TOOLS:
                if mod_k != m_name:
                    continue
                db_key_cur = get_case_tool_db_key(tid, tname)
                badge_lbl = get_case_tool_badge_label(tid, tname)
                db_rec = case_db_map.get(db_key_cur.upper(), {})
                had_d = bool(db_rec.get("had_downtime", False))
                t_state_cur = str(db_rec.get("tool_state", "DACT" if had_d else "UP")).strip().upper()
                if t_state_cur not in ("UP", "DACT", "PM"):
                    t_state_cur = "UP"
                hrs_s = _format_hours_str(db_rec.get("downtime_hours", "0"))
                raw_note = str(db_rec.get("tool_record", "")).strip()
                raw_others = str(db_rec.get("others_record", "")).strip()
                wip_val = tool_wip_counts.get((m_name, tid), 0)

                if had_d or t_state_cur == "DACT":
                    down_badges.append(f"{badge_lbl} ({hrs_s}h)")
                elif t_state_cur == "PM":
                    down_badges.append(f"{badge_lbl} (PM)")

                module_tool_pills.append({
                    "label": badge_lbl,
                    "tool_id": tid,
                    "tool_name": tname,
                    "db_key": db_key_cur,
                    "state": t_state_cur,
                    "wip": wip_val,
                })

                tool_detail_map[m_name].append({
                    "Module": m_name,
                    "Tool ID": tid,
                    "Tool Name": tname,
                    "機況": t_state_cur,
                    "WIP": wip_val,
                    "機台紀錄": raw_note,
                    "Others": raw_others,
                    "_db_key": db_key_cur,
                    "_raw_record": raw_note,
                    "_raw_others": raw_others,
                    "_down_hrs": hrs_s,
                    "_had_down": had_d,
                })

            module_summary_rows.append({
                "Module": m_name,
                "當站Wafer數": module_wip_counts.get(m_name, 0),
                "本週停機": "、".join(down_badges) if down_badges else "",
                "SPC OOC": module_ooc_counts.get(m_name, 0),
                "Defect Case": module_defect_counts.get(m_name, 0),
                "_ooc_details": module_ooc_details.get(m_name, []),
                "_defect_details": module_defect_details.get(m_name, []),
                "_has_active_dact": any(p["state"] == "DACT" for p in module_tool_pills),
                "_tool_pills": module_tool_pills,
            })

        st_order_cc = {"Open": 0, "Close": 1}
        mod_order_cc = {m: idx_m for idx_m, m in enumerate(CASE_CENTER_MODULES)}
        ooc_cases_list.sort(key=lambda c: (st_order_cc.get(c["Status"], 9), mod_order_cc.get(c["Module"], 99)))
        defect_cases_list.sort(key=lambda c: (st_order_cc.get(c["Status"], 9), mod_order_cc.get(c["Module"], 99)))

        st.session_state["_cc_assembled_cache"] = {
            "sig": _cc_cache_sig,
            "module_summary_rows": module_summary_rows,
            "tool_detail_map": tool_detail_map,
            "tool_wip_wafers_map": tool_wip_wafers_map,
            "ooc_cases_list": ooc_cases_list,
            "defect_cases_list": defect_cases_list,
        }

    legacy_crpt_rows_now = 0
    if df_case_db is not None and not df_case_db.empty:
        tid_col_cnt = next((c for c in df_case_db.columns if str(c).strip().lower() in ["tool id", "tool"]), "Tool ID")
        if tid_col_cnt in df_case_db.columns:
            legacy_crpt_rows_now = sum(1 for tv in df_case_db[tid_col_cnt].tolist() if is_closure_report_chunk_db_key(tv))

    render_case_center_fragment(
        module_summary_rows,
        tool_detail_map,
        tool_wip_wafers_map,
        case_db_map,
        ooc_cases_list=ooc_cases_list,
        defect_cases_list=defect_cases_list,
        abnormal_case_db_map=abnormal_case_db_map,
        route_err_msg=(cc_route_status if df_route_cc.empty else ""),
        legacy_crpt_cnt=legacy_crpt_rows_now,
    )


# =========================================================================
# 📉 頁籤 8: SPC Viewer (依 SPC Group 分類篩選顯示管制圖、5 點 Wafer Map 與 Data Summary)
# =========================================================================
with all_tabs[7]:
    df_route_spc, _ = fetch_route_data_via_csv("route_template")
    df_spc_sheet, _ = fetch_route_data_via_csv("SPC Viewer")
    render_spc_viewer_fragment(df_route_spc, df_spc_sheet)

# === END OF APP.PY ===
