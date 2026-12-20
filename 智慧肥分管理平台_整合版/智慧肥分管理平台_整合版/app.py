# -*- coding: utf-8 -*-
import os, io, re, math, time, copy, tempfile, zipfile, secrets, pathlib, contextlib
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import gradio as gr
from docx import Document
from modules.environmental_data import run_groundwater_query
try:
    from IPython.display import display
except ImportError:
    display = lambda *a, **kw: None
OUTPUT_DIR=tempfile.mkdtemp(prefix='fertilizer_')
font='/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc'
if os.path.exists(font):
    fm.fontManager.addfont(font)
    plt.rcParams['font.family']=fm.FontProperties(fname=font).get_name()
plt.rcParams['axes.unicode_minus']=False

import os
import re
import sys
import math
import datetime as fertilizer_datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from decimal import Decimal, ROUND_HALF_UP
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsdecls

IN_COLAB = 'google.colab' in sys.modules
if IN_COLAB:
    from google.colab import files


def r_half_up(val, decimals=1):
    fmt = '0' if decimals == 0 else '0.' + '0' * decimals
    return float(Decimal(str(val)).quantize(Decimal(fmt), rounding=ROUND_HALF_UP))


def fmt_num(val, decimals=1, comma=False):
    v = r_half_up(val, decimals)
    if decimals == 0:
        return f"{int(v):,}" if comma else f"{int(v)}"
    return f"{v:,.{decimals}f}" if comma else f"{v:.{decimals}f}"


def fmt_area(val):
    return f"{r_half_up(val, 6):.6f}".rstrip('0').rstrip('.')


def num_to_zh(n):
    return {1: '一', 2: '二', 3: '三', 4: '四', 5: '五', 6: '六'}.get(n, str(n))


def parse_first_float(val, default=0.0):
    if pd.isna(val):
        return default
    m = re.search(r'(\d+(?:\.\d+)?)', str(val).strip())
    return float(m.group(1)) if m else default


def is_nd_text(val):
    """判斷是否為未檢出 / 小於偵測極限格式（如 ND<0.023、<0.05、＜0.05、N.D.、未檢出）。"""
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return False
    s = str(val).strip()
    if not s or '/' in s:
        return False
    s_norm = s.replace('＜', '<').replace('≦', '<=').replace(' ', '')
    if re.fullmatch(r'(?:N\.?D\.?|未檢出)(?:\(?<=?\d+(?:\.\d+)?\)?)?', s_norm, re.I):
        return True
    if re.fullmatch(r'<=?\d+(?:\.\d+)?', s_norm):
        return True
    return False


def parse_nd_value(val):
    """解析一般數值或未檢出(ND/<MDL)文字，回傳 (數值或MDL, 是否為ND, 原始顯示文字)。"""
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None, False, ''
    s = str(val).strip()
    if not s or s.lower() == 'nan' or '/' in s:
        return None, False, ''
    try:
        v = float(s.replace(',', ''))
        if math.isfinite(v):
            clean_s = str(int(v)) if v.is_integer() and '.' not in s else s
            return v, False, clean_s
    except (ValueError, TypeError):
        pass
    if is_nd_text(s):
        m = re.search(r'(\d+(?:\.\d+)?)', s.replace(',', ''))
        mdl = float(m.group(1)) if m else 0.0
        return mdl, True, s
    return None, False, ''


def format_chem_input_cell(val):
    """將檢測總表欄位整理為介面文字（純數字或 ND/<MDL 原文；多筆斜線或缺值回傳空字串）。"""
    num_v, is_nd, raw_s = parse_nd_value(val)
    if num_v is None:
        return ''
    if is_nd:
        return raw_s
    return str(int(num_v)) if float(num_v).is_integer() and '.' not in raw_s else raw_s


# ==================== 10種作物完整參數資料庫 ====================
DEFAULT_GRID_DXA = [594, 794, 794, 657, 993, 708, 709, 851, 709, 709, 851, 992, 710]
CANE_GRID_DXA    = [594, 794, 794, 657, 993, 709, 851, 708, 709, 709, 851, 992, 710]

CROP_DB = {
    '水稻': {'n_req': 100.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 2, 'default_periods': 2, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['水稻']},
    '玉米': {'n_req': 100.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 2, 'default_periods': 2, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['玉米', '食用玉米', '硬質玉米', '青割玉米']},
    '原料甘蔗': {'n_req': 250.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 5, 'default_periods': 1, 'grid_dxa': CANE_GRID_DXA, 'match_keywords': ['原料甘蔗', '甘蔗']},
    '食用甘蔗': {'n_req': 750.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 3, 'default_periods': 1, 'grid_dxa': CANE_GRID_DXA, 'match_keywords': ['食用甘蔗', '白甘蔗', '紅甘蔗']},
    '大蒜': {'n_req': 200.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 4, 'default_periods': 2, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['大蒜', '蒜頭']},
    '花生': {'n_req': 20.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 2, 'default_periods': 2, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['花生', '落花生']},
    '甘藷': {'n_req': 43.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 1, 'default_periods': 3, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['甘藷', '番薯', '地瓜']},
    '甘藍': {'n_req': 250.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 3, 'default_periods': 3, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['甘藍', '高麗菜']},
    '青蔥': {'n_req': 240.0, 'n_req_is_annual': False, 'base_times': 1, 'top_times': 4, 'default_periods': 4, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['青蔥', '蔥']},
    '狼尾草': {'n_req': 680.0, 'n_req_is_annual': True, 'base_times': 1, 'top_times': 3, 'default_periods': 4, 'grid_dxa': DEFAULT_GRID_DXA, 'match_keywords': ['狼尾草', '牧草']},
}

class FertilizerPlanGenerator:
    def __init__(self):
        self.applicant_name = ""
        self.county = ""
        self.farm_name_clean = ""
        self.farm_full_name = ""
        self.animal_type = "pig"
        self.include_hist_table = True

        self.p4_opts = {
            '1': '', '2': '', '2_days': '', '3': '', '4': '', '4_other': '',
            '5': '', '6': '', '7_total': '', '7_choices': [], '7_days': {},
            '8_1': '', '8_2': '', '8_3': ''
        }
        self.transport_opt = ''
        self.transport_vals = {
            'p_inch': '', 'p_hp': '', 'p_vol': '',
            't_cnt': '', 't_max': '', 't_tank': '',
            's_cnt': '', 's_max': '', 's_tank': ''
        }
        self.web_capacity = 14.0
        self.web_frequency = "1"
        self.freq_display_text = "平均每週約進行3-4車次載運作業"
        self.gw_bg_up = None
        self.gw_bg_down = None

        self.pdf_data = None
        self.lands = []
        self.land_summary = {}
        self.crop_results = []
        self.table9_summary = {}
        self.t_nums = {}

    @property
    def animal_zh(self):
        return "養牛" if self.animal_type == "cow" else "養豬"

    @property
    def slurry_term(self):
        return "沼液沼渣" if self.animal_type == "cow" else "沼液"

    def _parse_date_input(self, raw_input):
        if raw_input is None or (isinstance(raw_input, float) and math.isnan(raw_input)):
            raw_str = ""
        elif hasattr(raw_input, 'year') and hasattr(raw_input, 'month') and hasattr(raw_input, 'day'):
            y = raw_input.year - 1911 if raw_input.year > 1911 else raw_input.year
            return f"{y}年{raw_input.month}月{raw_input.day}日"
        else:
            raw_str = str(raw_input).strip()

        if not raw_str or raw_str.lower() == 'nan':
            now = fertilizer_datetime.datetime.now()
            return f"{now.year - 1911}年{now.month}月{now.day}日"

        # 正規化全形數字/符號、移除多餘的「中華民國／民國」前綴與小數點 .0
        trans = str.maketrans('０１２３４５６７８９／－．。', '0123456789/-..')
        s = raw_str.translate(trans).strip()
        s = re.sub(r'^(?:中華民國|民國)\s*', '', s)
        s = re.sub(r'\.0+$', '', s)
        # 若含時間（如 2026-05-13 00:00:00），取日期段
        if ' ' in s and re.match(r'^\d{2,4}[-/.]\d{1,2}[-/.]\d{1,2}\s+\d{1,2}:', s):
            s = s.split()[0]

        # 支援 115年7月7日 / 2026年7月7日 / 115/7/7 / 115-07-07 / 115.07.07 / 2026-05-13
        m = re.match(r'^(\d{2,4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?', s)
        if m:
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if y > 1911:
                y -= 1911
            return f"{y}年{mo}月{d}日"

        # 純數字格式：8碼西元(20260707)、7碼民國(1150707)、6碼民國(115707 或 990707)
        if s.isdigit():
            if len(s) == 8:
                y = int(s[:4])
                if y > 1911:
                    y -= 1911
                return f"{y}年{int(s[4:6])}月{int(s[6:8])}日"
            elif len(s) == 7:
                return f"{int(s[:3])}年{int(s[3:5])}月{int(s[5:7])}日"
            elif len(s) == 6:
                if s.startswith('1'):
                    return f"{int(s[:3])}年{int(s[3:4])}月{int(s[4:6])}日"
                return f"{int(s[:2])}年{int(s[2:4])}月{int(s[4:6])}日"
        return s

    def _get_soil_depth_str(self, soils_list):
        limits = set()
        for s in soils_list:
            sc = s.replace('黏', '粘').strip()
            if sc in ('砂土', '極細砂土', '細砂土', '粗砂土', '壤質砂土'): limits.add(3)
            elif sc in ('粘土', '坋質粘土', '砂質粘土'): limits.add(7)
            else: limits.add(5)
        if not limits: return "3~5"
        sl = sorted(limits)
        return str(sl[0]) if len(sl) == 1 else f"{sl[0]}~{sl[-1]}"

    def _get_county_town_str(self):
        pairs = []
        for item in self.lands:
            ct = f"{item.get('county', '').strip()}{item.get('town', '').strip()}"
            if ct and ct not in pairs:
                pairs.append(ct)
        if not pairs:
            return self.county
        # 若同縣市多鄉鎮，合併顯示如「雲林縣麥寮鄉、臺西鄉」
        if len(pairs) == 1:
            return pairs[0]
        first_county = self.lands[0].get('county', '').strip()
        if all(item.get('county', '').strip() == first_county for item in self.lands):
            towns = []
            for item in self.lands:
                t = item.get('town', '').strip()
                if t and t not in towns:
                    towns.append(t)
            return f"{first_county}{'、'.join(towns)}"
        return "、".join(pairs)

    def load_excel_and_calculate(self, excel_path):
        df = pd.read_excel(excel_path)
        owner_col = [c for c in df.columns if '業者提供' in str(c) or '所有權人' in str(c)][0]
        town_col = [c for c in df.columns if '鄉' in str(c)][0]
        area_col = [c for c in df.columns if '面積' in str(c)][0]
        well_col = [c for c in df.columns if '水井' in str(c)][0]
        crop_col = [c for c in df.columns if '作物' in str(c)][0]
        soil_col = [c for c in df.columns if '質地' in str(c)][0]
        coord_col = [c for c in df.columns if '座標' in str(c)][0]

        self.lands, unique_owners, unique_crops_display = [], [], []
        for _, row in df.iterrows():
            if pd.isna(row['編號']) or pd.isna(row[area_col]): continue
            land_id = str(row['編號']).strip()
            if not land_id or any(k in land_id for k in ('小計', '總計', '合計', '編號')): continue
            raw_no = row['地號']
            land_no = str(int(float(raw_no))) if pd.notna(raw_no) and str(raw_no).replace('.0', '').isdigit() else str(raw_no).strip()
            area = float(row[area_col])
            owner_str, crop_str, soil_str = str(row[owner_col]).strip(), str(row[crop_col]).strip(), str(row[soil_col]).strip()

            for o in owner_str.replace('，', '、').replace(',', '、').split('、'):
                if o.strip() and o.strip() not in unique_owners: unique_owners.append(o.strip())

            std_crops_in_land = []
            for c in crop_str.replace('，', '、').replace(',', '、').split('、'):
                cc = c.strip()
                for std_crop, cfg in CROP_DB.items():
                    if cc in cfg['match_keywords']:
                        if std_crop not in unique_crops_display: unique_crops_display.append(std_crop)
                        if std_crop not in std_crops_in_land: std_crops_in_land.append(std_crop)
                        break
                else:
                    if cc and cc not in unique_crops_display: unique_crops_display.append(cc)
                    if cc and cc not in std_crops_in_land: std_crops_in_land.append(cc)

            self.lands.append({
                'id': land_id, 'county': str(row['縣市']).strip(), 'town': str(row[town_col]).strip(),
                'section': str(row['地段']).strip(), 'land_no': land_no, 'area': area,
                'owner': owner_str, 'well': str(row[well_col]).strip(), 'crop_raw': crop_str,
                'std_crops': std_crops_in_land, 'soil': soil_str, 'coord': str(row[coord_col]).strip()
            })

        if not self.lands:
            return False

        # 若未指定單車載重，預設一律以 14 公噸/車次計算
        if not self.web_capacity or not math.isfinite(float(self.web_capacity)) or float(self.web_capacity) <= 0:
            self.web_capacity = 14.0
        else:
            self.web_capacity = float(self.web_capacity)

        curr_t = 1
        self.t_nums['slurry'] = curr_t; curr_t += 1
        self.t_nums['hist'] = curr_t if self.include_hist_table else None
        if self.include_hist_table: curr_t += 1
        self.t_nums['land'] = curr_t; curr_t += 1
        self.t_nums['gw'] = curr_t; curr_t += 1
        self.t_nums['soil'] = curr_t; curr_t += 1

        total_area = sum(item['area'] for item in self.lands)
        self.land_summary = {
            'first_owner': unique_owners[0] if unique_owners else "",
            'owner_count': len(unique_owners),
            'crops_str': "、".join(unique_crops_display),
            'total_area': total_area, 'total_area_str': fmt_area(total_area)
        }

        tn = float(self.pdf_data['TN'])
        self.crop_results, seen_land_sets = [], {}
        for idx, crop_name in enumerate(unique_crops_display):
            if crop_name not in CROP_DB: continue
            cfg = CROP_DB[crop_name]
            table_num = curr_t; curr_t += 1
            letter = chr(ord('A') + idx)
            matched_lands = [item for item in self.lands if crop_name in item['std_crops']]
            rotation_partners = []
            for item in matched_lands:
                if len(item['std_crops']) > 1:
                    for sc in item['std_crops']:
                        if sc != crop_name and sc not in rotation_partners: rotation_partners.append(sc)

            is_rotated = len(rotation_partners) > 0
            total_times, n_req = cfg['base_times'] + cfg['top_times'], cfg['n_req']
            rows_data, soils_seen, rotated_periods_list = [], [], []

            for item in matched_lands:
                if item['soil'] not in soils_seen: soils_seen.append(item['soil'])
                num_c = len(item['std_crops'])
                if num_c > 1:
                    land_periods = max(1, int(r_half_up(cfg['default_periods'] / num_c, 0)))
                    rotated_periods_list.append(land_periods)
                else:
                    land_periods = cfg['default_periods']

                a = item['area']
                if cfg.get('n_req_is_annual', False):
                    exact_annual_vol = (a * n_req) / (tn * 0.001)
                    exact_base_vol = (exact_annual_vol / land_periods) / total_times
                else:
                    exact_annual_vol = (a * n_req * land_periods) / (tn * 0.001)
                    exact_base_vol = (a * n_req * 1) / (tn * 0.001) / total_times

                base_vol = r_half_up(exact_base_vol, 1)
                top_vol = r_half_up(base_vol * cfg['top_times'], 1)
                exact_n_kg = exact_annual_vol * tn * 0.001
                rows_data.append({
                    'id': item['id'], 'county': item['county'], 'town': item['town'], 'section': item['section'],
                    'land_no': item['land_no'], 'area': a, 'area_str': fmt_area(a), 'base_vol': base_vol,
                    'top_vol': top_vol, 'each_vol': base_vol, 'total_times': total_times, 'periods': land_periods,
                    'annual_vol': r_half_up(exact_annual_vol, 1), 'n_kg': r_half_up(exact_n_kg, 1),
                    'bags': r_half_up(exact_n_kg / 6.4, 1), 'exact_annual_vol': exact_annual_vol,
                    'exact_n_kg': exact_n_kg, 'exact_bags': exact_n_kg / 6.4
                })

            rep_rot_periods = rotated_periods_list[0] if rotated_periods_list else cfg['default_periods']
            sum_area = sum(r['area'] for r in rows_data)
            sum_base = r_half_up(sum(r['base_vol'] for r in rows_data), 1)
            sum_top = r_half_up(sum(r['top_vol'] for r in rows_data), 1)
            sum_annual = r_half_up(sum(r['exact_annual_vol'] for r in rows_data), 1)
            sum_n_kg = r_half_up(sum(r['exact_n_kg'] for r in rows_data), 1)
            sum_bags = r_half_up(sum(r['exact_bags'] for r in rows_data), 1)

            land_id_tuple = tuple(sorted(r['id'] for r in rows_data))
            is_rotation_dup = land_id_tuple in seen_land_sets
            rotation_parent_idx = seen_land_sets.get(land_id_tuple, None)
            if not is_rotation_dup: seen_land_sets[land_id_tuple] = len(self.crop_results)

            trips = math.ceil(sum_annual / self.web_capacity)
            min_row = min(rows_data, key=lambda r: r['area'])
            min_area_4dec = r_half_up(min_row['area'], 4)
            mix_total_vol = r_half_up(min_row['each_vol'] * 2, 1)
            depth_cm = r_half_up((mix_total_vol / (min_area_4dec * 10000.0)) * 100.0, 2)

            self.crop_results.append({
                'letter': letter, 'crop_name': crop_name, 'table_num': table_num, 'cfg': cfg,
                'is_rotated': is_rotated, 'rotation_partners': rotation_partners, 'rep_rot_periods': rep_rot_periods,
                'rows': rows_data, 'soils_str': "、".join(soils_seen),
                'soil_depth_limit_str': self._get_soil_depth_str(soils_seen),
                'sum_area': sum_area, 'sum_area_str': fmt_area(sum_area), 'sum_base': sum_base,
                'sum_top': sum_top, 'sum_each': sum_base, 'sum_annual': sum_annual,
                'sum_n_kg': sum_n_kg, 'sum_bags': sum_bags, 'is_rotation_dup': is_rotation_dup,
                'rotation_parent_idx': rotation_parent_idx, 'trips': trips,
                'min_area_4dec_str': f"{min_area_4dec:.4f}", 'min_single_vol_str': fmt_num(min_row['each_vol'], 1),
                'mix_total_vol_str': fmt_num(mix_total_vol, 1), 'depth_cm_str': f"{depth_cm:.2f}"
            })

        self.t_nums['summary'] = curr_t; curr_t += 1
        self.t_nums['depth'] = curr_t; curr_t += 1
        self.t_nums['soil_depth'] = curr_t; curr_t += 1

        t9_total_vol = r_half_up(sum(c['sum_annual'] for c in self.crop_results), 1)
        t9_total_n_kg = r_half_up(tn * t9_total_vol * 0.001, 1)
        t9_total_bags = r_half_up((tn * t9_total_vol * 0.001) / 6.4, 1)
        t9_total_trips = sum(c['trips'] for c in self.crop_results)

        self.table9_summary = {
            'table_num': self.t_nums['summary'],
            'total_area': total_area, 'total_area_str': fmt_area(total_area),
            'total_vol': t9_total_vol, 'total_n_kg': t9_total_n_kg,
            'total_bags': t9_total_bags, 'total_trips': t9_total_trips,
            'avg_vol_per_ha': r_half_up(t9_total_vol / total_area, 1),
            'avg_n_per_ha': r_half_up(t9_total_n_kg / total_area, 1)
        }

        per_week, per_month, per_day = t9_total_trips / 52.0, t9_total_trips / 12.0, t9_total_trips / 365.0
        def fmt_rng(v):
            lo, hi = math.floor(v), math.ceil(v)
            return f"{v:.2f}" if hi == 0 else (f"{lo}-{hi}" if lo != hi and lo > 0 else f"{v:.1f}")

        f_ch = str(self.web_frequency)
        if f_ch == '4':
            self.freq_display_text = f"每年約進行{t9_total_trips}車次載運作業"
        elif f_ch == '2':
            self.freq_display_text = f"平均每月約進行{fmt_rng(per_month)}車次載運作業"
        elif f_ch == '3':
            self.freq_display_text = f"平均每日約進行{per_day:.2f}車次載運作業"
        else:
            self.freq_display_text = f"平均每週約進行{fmt_rng(per_week)}車次載運作業"

        return True

    # ==================== Word 排版與 XML 輔助函式 ====================
    def _format_run(self, run, size_pt=12, bold=False, east_asia_font='標楷體', ascii_font='Times New Roman', superscript=False):
        run.font.name = ascii_font
        run.font.size = Pt(size_pt)
        run.font.bold = bold
        if superscript:
            run.font.superscript = True
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn('w:ascii'), ascii_font)
        rFonts.set(qn('w:hAnsi'), ascii_font)
        rFonts.set(qn('w:cs'), ascii_font)
        rFonts.set(qn('w:eastAsia'), east_asia_font)

    def _add_formatted_runs_with_sup(self, paragraph, text, size_pt=12, bold=False):
        """自動將文字中的「註1」～「註4」設為上標，其餘維持正常字體。"""
        parts = re.split(r'(註[1-4])', str(text))
        for part in parts:
            if not part:
                continue
            is_sup = bool(re.fullmatch(r'註[1-4]', part))
            self._format_run(paragraph.add_run(part), size_pt=size_pt, bold=bold, superscript=is_sup)

    def _set_cell_shading(self, cell, color_hex="D9D9D9"):
        for tc in cell._tc.xpath('.//w:tcPr') or [cell._tc.get_or_add_tcPr()]:
            old_shd = tc.find(qn('w:shd'))
            if old_shd is not None: tc.remove(old_shd)
            tc.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{color_hex}"/>'))

    def _lock_table_grid_and_widths(self, table, grid_dxa_list, tbl_ind_dxa=None, cell_mar_lr_dxa=None, align_center=False):
        total_w_dxa = sum(grid_dxa_list)
        tblPr = table._element.tblPr
        for tag in ('w:tblW', 'w:jc', 'w:tblInd', 'w:tblLayout'):
            old = tblPr.find(qn(tag))
            if old is not None: tblPr.remove(old)
        tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_w_dxa}" w:type="dxa"/>'))
        if align_center: tblPr.append(parse_xml(f'<w:jc {nsdecls("w")} w:val="center"/>'))
        elif tbl_ind_dxa is not None: tblPr.append(parse_xml(f'<w:tblInd {nsdecls("w")} w:w="{tbl_ind_dxa}" w:type="dxa"/>'))
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

        if cell_mar_lr_dxa is not None:
            old_mar = tblPr.find(qn('w:tblCellMar'))
            if old_mar is not None: tblPr.remove(old_mar)
            tblPr.append(parse_xml(f'<w:tblCellMar {nsdecls("w")}><w:left w:w="{cell_mar_lr_dxa}" w:type="dxa"/><w:right w:w="{cell_mar_lr_dxa}" w:type="dxa"/></w:tblCellMar>'))

        old_grid = table._element.find(qn('w:tblGrid'))
        if old_grid is not None: table._element.remove(old_grid)
        tblPr.addnext(parse_xml(f'<w:tblGrid {nsdecls("w")}>' + "".join(f'<w:gridCol w:w="{w}"/>' for w in grid_dxa_list) + '</w:tblGrid>'))

        for tr in table._element.findall(qn('w:tr')):
            col_idx = 0
            for tc in tr.findall(qn('w:tc')):
                tcPr = tc.get_or_add_tcPr()
                gspan = tcPr.find(qn('w:gridSpan'))
                span = int(gspan.get(qn('w:val'))) if gspan is not None else 1
                w_dxa = sum(grid_dxa_list[col_idx : col_idx + span])
                col_idx += span
                old_tcW = tcPr.find(qn('w:tcW'))
                if old_tcW is not None: tcPr.remove(old_tcW)
                tcPr.insert(0, parse_xml(f'<w:tcW {nsdecls("w")} w:w="{w_dxa}" w:type="dxa"/>'))

    def _set_cell(self, cell, text, size_pt=10, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, shade_hex=None, v_align=WD_ALIGN_VERTICAL.CENTER, left_indent_pt=None, first_line_indent_pt=None, auto_sup=False):
        cell.text = ""
        cell.vertical_alignment = v_align
        if shade_hex is not None: self._set_cell_shading(cell, shade_hex)
        p = cell.paragraphs[0]
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if left_indent_pt is not None:
            p.paragraph_format.left_indent = Pt(left_indent_pt)
        if first_line_indent_pt is not None:
            p.paragraph_format.first_line_indent = Pt(first_line_indent_pt)
        if auto_sup:
            self._add_formatted_runs_with_sup(p, str(text), size_pt=size_pt, bold=bold)
        else:
            self._format_run(p.add_run(str(text)), size_pt=size_pt, bold=bold)

    def _setup_header(self, section):
        section.different_first_page_header_footer = True
        section.header_distance = Cm(1.27)
        section.footer_distance = Cm(1.27)
        header = section.header
        header.is_linked_to_previous = False
        p0 = header.paragraphs[0]; p0.text = ""; p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        self._format_run(p0.add_run("申請水污染防治措施及檢測申報管理辦法 "), size_pt=11, east_asia_font='新細明體', ascii_font='新細明體')
        p1 = header.add_paragraph(); p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        self._format_run(p1.add_run("沼液沼渣農地肥分使用計畫"), size_pt=11, east_asia_font='新細明體', ascii_font='新細明體')

    def _start_numbered_application_section(self, doc):
        """從「1. 依水污染防治...」起建立新節，頁尾自動編號：申請書1、申請書2..."""
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        sec.top_margin = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
        sec.left_margin = Cm(1.91)
        sec.right_margin = Cm(1.91)
        sec.header_distance = Cm(1.27)
        sec.footer_distance = Cm(1.27)
        sec.different_first_page_header_footer = False
        sec.header.is_linked_to_previous = True
        sec.footer.is_linked_to_previous = False

        # 重新從第 1 頁起算頁碼
        sectPr = sec._sectPr
        old_pg = sectPr.find(qn('w:pgNumType'))
        if old_pg is not None:
            sectPr.remove(old_pg)
        sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'))

        # 頁尾：申請書 + 動態 PAGE 欄位
        fp = sec.footer.paragraphs[0]
        fp.text = ""
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._format_run(fp.add_run("申請書"), size_pt=12, bold=False)

        r_begin = fp.add_run()
        self._format_run(r_begin, size_pt=12, bold=False)
        r_begin._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))

        r_instr = fp.add_run()
        self._format_run(r_instr, size_pt=12, bold=False)
        r_instr._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))

        r_sep = fp.add_run()
        self._format_run(r_sep, size_pt=12, bold=False)
        r_sep._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))

        r_val = fp.add_run("1")
        self._format_run(r_val, size_pt=12, bold=False)

        r_end = fp.add_run()
        self._format_run(r_end, size_pt=12, bold=False)
        r_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    def _build_fraction_table(self, doc, left_text, num_parts, den_parts, right_parts, grid_dxa, indent_dxa):
        tbl = doc.add_table(rows=2, cols=3); tbl.autofit = False
        tblPr = tbl._element.tblPr
        old_b = tblPr.find(qn('w:tblBorders'))
        if old_b is not None: tblPr.remove(old_b)
        tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders>'
        ))

        def fill_parts(paragraph, parts_list):
            paragraph.paragraph_format.space_before = Pt(0); paragraph.paragraph_format.space_after = Pt(0)
            for text_str, is_sup in parts_list:
                r = paragraph.add_run(text_str); self._format_run(r, size_pt=14, superscript=is_sup)

        c_left = tbl.cell(0, 0).merge(tbl.cell(1, 0)); c_left.text = ""; c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_left = c_left.paragraphs[0]; p_left.alignment = WD_ALIGN_PARAGRAPH.RIGHT; fill_parts(p_left, [(left_text, False)])

        c_num = tbl.cell(0, 1); c_num.text = ""; c_num.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        p_num = c_num.paragraphs[0]; p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER; fill_parts(p_num, num_parts); p_num.paragraph_format.space_after = Pt(1)
        c_num._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:right w:val="none"/></w:tcBorders>'))

        c_den = tbl.cell(1, 1); c_den.text = ""; c_den.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        p_den = c_den.paragraphs[0]; p_den.alignment = WD_ALIGN_PARAGRAPH.CENTER; fill_parts(p_den, den_parts); p_den.paragraph_format.space_before = Pt(1)
        c_den._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/></w:tcBorders>'))

        c_right = tbl.cell(0, 2).merge(tbl.cell(1, 2)); c_right.text = ""; c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_right = c_right.paragraphs[0]; p_right.alignment = WD_ALIGN_PARAGRAPH.LEFT; fill_parts(p_right, right_parts)
        self._lock_table_grid_and_widths(tbl, grid_dxa, tbl_ind_dxa=indent_dxa, cell_mar_lr_dxa=20)

    def _get_level_dots(self):
        d = self.pdf_data
        dots = {i: {col: "" for col in ['pH', 'EC', 'TN', 'TP', 'Cu', 'Zn']} for i in range(4)}
        if d['pH'] < 7.4: dots[0]['pH'] = "●"
        elif d['pH'] <= 7.8: dots[1]['pH'] = "●"
        elif d['pH'] <= 8.1: dots[2]['pH'] = "●"
        else: dots[3]['pH'] = "●"
        if d['EC'] < 3400: dots[0]['EC'] = "●"
        elif d['EC'] <= 4445: dots[1]['EC'] = "●"
        elif d['EC'] <= 5908: dots[2]['EC'] = "●"
        else: dots[3]['EC'] = "●"
        if d['TN'] < 278: dots[0]['TN'] = "●"
        elif d['TN'] <= 419: dots[1]['TN'] = "●"
        elif d['TN'] <= 620: dots[2]['TN'] = "●"
        else: dots[3]['TN'] = "●"
        if d.get('TP_is_nd') or d['TP'] < 13.3: dots[0]['TP'] = "●"
        elif d['TP'] <= 24.1: dots[1]['TP'] = "●"
        elif d['TP'] <= 41.7: dots[2]['TP'] = "●"
        else: dots[3]['TP'] = "●"
        if d.get('Cu_is_nd') or d['Cu'] < 0.04: dots[0]['Cu'] = "●"
        elif d['Cu'] <= 0.11: dots[1]['Cu'] = "●"
        elif d['Cu'] <= 0.30: dots[2]['Cu'] = "●"
        else: dots[3]['Cu'] = "●"
        if d.get('Zn_is_nd') or d['Zn'] < 0.19: dots[0]['Zn'] = "●"
        elif d['Zn'] <= 0.57: dots[1]['Zn'] = "●"
        elif d['Zn'] <= 1.87: dots[2]['Zn'] = "●"
        else: dots[3]['Zn'] = "●"
        return dots

    def _get_crop_paragraphs_text(self, c_data):
        crop_name, t_num, cfg = c_data['crop_name'], c_data['table_num'], c_data['cfg']
        is_rot, partners_str, rep_p_zh = c_data['is_rotated'], "、".join(c_data['rotation_partners']), num_to_zh(c_data['rep_rot_periods'])
        sum_area_str, sum_annual_str, sum_n_str = c_data['sum_area_str'], fmt_num(c_data['sum_annual'], 1, comma=True), fmt_num(c_data['sum_n_kg'], 1, comma=True)
        n_req_str, total_times, st, az = fmt_num(cfg['n_req'], 1), cfg['base_times'] + cfg['top_times'], self.slurry_term, self.animal_zh
        rot_h = f" (本案{crop_name}與{partners_str}輪作，一年種植{rep_p_zh}期)" if is_rot else ""
        rot_f = f"（本案{crop_name}與{partners_str}輪作，一年種植{rep_p_zh}期）" if is_rot else ""
        soil_s = f"(本施灌地為{c_data['soils_str']}，施灌深度建議不超過{c_data['soil_depth_limit_str']}公分，故少量多次施灌，如表{self.t_nums['soil_depth']})。"

        if crop_name == '水稻':
            p1 = f"水稻生長季節可為一期稻二期稻，每期每公頃需氮肥量 100~140公斤，一年共收割2次。(農業部作物施肥手冊){rot_h}。"
            p2 = "第一期稻：在冬末春初插秧(台灣南部較早)，夏季收穫，由插秧至收割所需天數約為110天~140天左右。" if is_rot else \
                 "第一期稻：在冬末春初插秧(台灣南部較早)，夏季收穫，由插秧至收割所需天數約為110天~140天左右。第二期稻:約在第一期稻收割後45天~60天開始，約立秋時期插秧由插秧至收割所需天數約為100天~120天左右。"
            p3 = f"每期於基肥及追肥時期進行{az}經厭氧發酵後之{st}施灌作業，施灌時期分為插秧前之基肥施灌{cfg['base_times']}次及{cfg['top_times']}次追肥(第一次追肥時期為插秧後20~30天，第二次追肥時期為幼穗形成期)共{total_times}次，依每期需要施灌的氮肥量計算，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃，年總施灌量約為{sum_annual_str}公噸，每年約可提供一期稻作{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期稻作生長情形略有增減。{soil_s}"
            return [(66, p1), (66, p2), (66, p3)]
        elif crop_name == '玉米':
            pc = "" if is_rot else f"共種植{cfg['default_periods']}期，"
            return [(66, f"作物以玉米為主，由播種至收成所需天數約為70~110天左右，{pc}每期每公頃需氮量約100~140公斤(農委會作物施肥手冊){rot_h}，施灌階段分為基肥、追肥期共{total_times}次，依每期需要施灌的氮肥量計算，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃，年施灌量為{sum_annual_str}公噸，每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期作物生長情形略有增減或是因馬達每分鐘抽水量而有所調整。{soil_s}")]
        elif crop_name == '原料甘蔗':
            return [(42, f"作物以原料甘蔗為主，原料甘蔗在每年一到三月是甘蔗的春植期，七到八月是甘蔗的秋植期，一到五月是甘蔗的補植期，甘蔗收成的尖峰時期曾經是十二到四月。每期每公頃需氮量約250公斤{rot_h}，施灌時期為基肥、{cfg['top_times']}次追肥，共{total_times}次，依每期需要施灌的氮肥量計算，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃計算，年總施灌量為{sum_annual_str}公噸，因此每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期原料甘蔗生長情形略有增減。{soil_s}")]
        elif crop_name == '食用甘蔗':
            return [(66, f"作物以食用甘蔗為主，食用甘蔗在臺灣可週年栽種，春植約1~3月（生長期約12個月），秋植約7~9月（生長期約18個月）。每期每公頃需氮量約750公斤（參考農業部作物施肥手冊）{rot_f}，施灌階段分為整地時基肥施灌1次（氮肥分配率20%），以及3次追肥（第一次追肥為植後80天，分配率20%；第二次追肥為植後130天，分配率30%；第三次追肥為植後160天，分配率30%），合計施灌{total_times}次，依每期需要施灌的氮肥量計算，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃計算，年總施灌量為{sum_annual_str}公噸，因此每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期食用甘蔗生長情形略有增減。{soil_s}")]
        elif crop_name == '大蒜':
            return [(66, f"作物以大蒜為主，大蒜在3~4月播種，由播種至收成所需天數約為80~100天左右，每公頃每期需氮量約200~240公斤(參考農委會作物施肥手冊){rot_h}，依每期需要施灌的氮肥量計算，施灌階段分為基肥期、追肥期，施灌次數計{total_times}次，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃計算，年總施灌量為{sum_annual_str}公噸，因此每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期大蒜生長情形略有增減。{soil_s}")]
        elif crop_name == '花生':
            return [(66, f"作物以花生為主，落花生一年主要種植兩期，第一期播種時間約在2月上旬~3月上旬，第二期約在7月下旬至8月中旬，由播種至收成所需天數約為120天左右。落花生為豆科一年生草本植物，可與根瘤菌共生具有固氮作用，適宜土壤pH值為6.1~8.0，以排水良好及富含有機質的砂質壤土為佳。每期每公頃需氮量約20~40公斤（參考農業部作物施肥手冊，接種根瘤菌可減為0~20公斤）{rot_f}，因直立生長不宜施用過多氮肥（過量易徒長降低產量），施灌階段分為整地前之基肥施灌1次（三要素推薦量100%當基肥全面撒施，與土壤充分混合後作畦播種），生育期依植株需求酌施追肥（合計施灌{total_times}次），其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃計算，年總施灌量為{sum_annual_str}公噸，每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期落花生生長情形略有增減。{soil_s}")]
        elif crop_name == '甘藷':
            return [(66, f"作物以甘藷為主，甘藷栽培時期分為春作（2~4月間種植）、夏作（5~7月間種植）、秋作（8~9月種植）及裡作或晚秋作（10~11月間種植），適合栽培於溫暖地區或季節（15℃以下即停止生長，怕霜害）{rot_f}。甘藷為旋花科番薯屬匍匐地面生長的一年生或多年生草本植物，適宜土壤pH值為5.5~7.0，一般以富含有機質的砂質壤土為宜。每期每公頃需氮量春夏作約30~40公斤、秋裡作（包含糊仔作）約40~50公斤，生產塊根需加強鉀肥、葉用甘藷需加強氮肥；施灌階段分為整地時全面撒施基肥1次（分配率50%，犁入土中與土壤充分混合後作畦、插植），以及中耕培土前開溝條施或點施追肥1次（分配率50%），合計施灌{total_times}次，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃計算，年總施灌量為{sum_annual_str}公噸，每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期甘藷生長情形略有增減。{soil_s}")]
        elif crop_name == '甘藍':
            pc = "" if is_rot else f"共種植{cfg['default_periods']}期，"
            return [(66, f"作物以甘藍為主，由種植小苗至收成所需天數約為60~80天左右，{pc}每公頃每期需氮量約250~350公斤(農委會作物施肥手冊){rot_h}，施灌階段分為基肥、第一次追肥期、第二次追肥、第三次追肥共{total_times}次，依每期需要施灌的氮肥量計算，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃，年施灌量為{sum_annual_str}公噸，每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期作物生長情形略有增減或是因馬達每分鐘抽水量而有所調整。{soil_s}")]
        elif crop_name == '青蔥':
            return [(66, f"作物以青蔥為主，青蔥為石蒜科蔥屬多年生草本植物，適宜冷涼地區種植，以作畦栽培為主。不耐淹水，宜選土層深厚、排水良好、且富含有機質之壤土為佳，並與水稻輪作，適宜土壤pH值為5.7~7.4。每期每公頃需氮量約230~250公斤（參考農業部作物施肥手冊）{rot_f}，施灌階段分為整地時全面撒施基肥1次（氮肥分配率20%，犁入土中與土壤充分混合後再作畦栽種），以及4次追肥（分別於移植後10天、25天、40天及60天採條施於行株間，每次氮肥分配率皆為20%，追肥後應培土或採植穴栽植及稻草敷蓋），合計施灌{total_times}次，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃計算，年總施灌量為{sum_annual_str}公噸，每年約可提供{sum_n_str}公斤氮肥，平均每公頃每期約{n_req_str}公斤氮肥，另實際施灌量可能因當期青蔥生長情形略有增減。{soil_s}")]
        elif crop_name == '狼尾草':
            avg_vol = fmt_num(c_data['sum_annual'] / c_data['sum_area'], 1, comma=True)
            return [(66, f"作物以狼尾草為主，每公頃每年需氮量約680~920公斤(農業部作物施肥手冊){rot_h}。於狼尾草收割後進行{st}施灌作業，施灌階段分為基肥{cfg['base_times']}次、追肥{cfg['top_times']}次，每期共{total_times}次，其施灌量、期數如下表{t_num}。本案狼尾草施灌地面積總計為{sum_area_str}公頃，年總施灌量為{sum_annual_str}公噸/年，每公頃施灌量為{avg_vol}公噸/年，又本案{st}含氮量為{self.pdf_data['TN_str']}mg/L，故每年約可提供作物{sum_n_str}公斤的氮肥量，另實際施灌量可能因當期狼尾草生長情形略有增減。{soil_s}")]
        return [(66, f"作物以{crop_name}為主，每公頃每期需氮量約{n_req_str}公斤(農業部作物施肥手冊){rot_h}，施灌時期分為基肥{cfg['base_times']}次、追肥{cfg['top_times']}次，共{total_times}次，其施灌量、期數如下表{t_num}，合計施灌地總面積{sum_area_str}公頃，年總施灌量為{sum_annual_str}公噸，每年約可提供{sum_n_str}公斤氮肥。{soil_s}")]

    # ==================== 各頁 Word 精準還原模組 ====================
    def _build_page1_cover(self, doc):
        now = fertilizer_datetime.datetime.now()
        roc_ym = f"中華民國{now.year - 1911}年{now.month}月"
        for _ in range(4): doc.add_paragraph()
        for text, sz, b in [
            ("申請", 24, True), ("水污染防治措施及檢測申報管理辦法", 24, True),
            ("沼液沼渣農地肥分使用計畫", 26, True), (f"-{self.county}  {self.farm_full_name}", 22, True)
        ]:
            p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(12)
            self._format_run(p.add_run(text), size_pt=sz, bold=b)
        for _ in range(10): doc.add_paragraph()
        p_dt = doc.add_paragraph(); p_dt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._format_run(p_dt.add_run(roc_ym), size_pt=18, bold=True)
        doc.add_page_break()

    def _build_page2_3_renewal(self, doc):
        now = fertilizer_datetime.datetime.now()
        roc_year = now.year - 1911

        # 第2頁：不要粗體、欄高增加、帶入民國年展延與總施灌量/TN
        for txt, ind in [
            ("1.本案為先前沼液沼渣農地肥分使用計畫核定通過，因許可期限即將期滿辦理展延申請。", 11.2),
            ("2.檢附核定通過後歷年監測數據，初步顯示目前本沼液沼渣農地肥分使用計畫案在施灌期間對環境應無負面影響。", 14.2)
        ]:
            p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Pt(ind); p.paragraph_format.first_line_indent = Pt(-ind)
            self._format_run(p.add_run(txt), size_pt=14, bold=False)

        p_t = doc.add_paragraph(); p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_t.paragraph_format.space_before = Pt(10)
        self._format_run(p_t.add_run(f"{self.farm_full_name}-沼液沼渣農地肥分使用展延申請書對照表"), size_pt=14, bold=True)

        t = doc.add_table(rows=7, cols=3); t.style = 'Table Grid'; t.autofit = False
        t.rows[0].height = Cm(1.83)
        for c_i, h in enumerate(["項目", "年通過", f"{roc_year}年展延"]):
            self._set_cell(t.cell(0, c_i), h, size_pt=12, bold=False, shade_hex="D9D9D9")

        total_vol_str = fmt_num(self.table9_summary['total_vol'], 1, comma=True)
        tn_str = self.pdf_data['TN_str']
        row_items = [
            ("新增/移除\n施灌地", "", ""),
            ("監測點", "", ""),
            ("施灌\n面積", "", ""),
            ("總施灌量", "", f"{total_vol_str}公噸\n(TN：{tn_str} mg/L)"),
            ("資源化比率", "", ""),
            ("監測頻率", "", ""),
        ]
        for r_i, (col0, col1, col2) in enumerate(row_items, start=1):
            t.rows[r_i].height = Cm(1.31)
            self._set_cell(t.cell(r_i, 0), col0, size_pt=12, bold=False)
            self._set_cell(t.cell(r_i, 1), col1, size_pt=12, bold=False)
            if r_i == 4:
                cell = t.cell(r_i, 2)
                cell.text = ""
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p_v1 = cell.paragraphs[0]; p_v1.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_v1.paragraph_format.space_before = Pt(0); p_v1.paragraph_format.space_after = Pt(0)
                self._format_run(p_v1.add_run(f"{total_vol_str}公噸"), size_pt=12, bold=False)
                p_v2 = cell.add_paragraph(); p_v2.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_v2.paragraph_format.space_before = Pt(0); p_v2.paragraph_format.space_after = Pt(0)
                self._format_run(p_v2.add_run(f"(TN：{tn_str} mg/L)"), size_pt=12, bold=False)
            else:
                self._set_cell(t.cell(r_i, 2), col2, size_pt=12, bold=False)
        self._lock_table_grid_and_widths(t, [1696, 3544, 4536], align_center=True)
        doc.add_page_break()

        # 第3頁：文字與表格皆不要粗體、監測點列（含第1列空白）皆灰底、兩表格間空一行
        p_gw = doc.add_paragraph(); p_gw.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._format_run(p_gw.add_run(f"{self.farm_full_name}－歷年地下水水質監測結果"), size_pt=14, bold=False)
        tgw = doc.add_table(rows=7, cols=5); tgw.style = 'Table Grid'; tgw.autofit = False
        self._set_cell(tgw.cell(0, 0).merge(tgw.cell(1, 0)), "監測點", size_pt=11, bold=False, shade_hex="D9D9D9")
        self._set_cell(tgw.cell(0, 1).merge(tgw.cell(0, 2)), "上游", size_pt=11, bold=False, shade_hex="D9D9D9")
        self._set_cell(tgw.cell(0, 3).merge(tgw.cell(0, 4)), "下游", size_pt=11, bold=False, shade_hex="D9D9D9")
        self._set_cell(tgw.cell(1, 1).merge(tgw.cell(1, 2)), "", size_pt=11, bold=False, shade_hex="D9D9D9")
        self._set_cell(tgw.cell(1, 3).merge(tgw.cell(1, 4)), "", size_pt=11, bold=False, shade_hex="D9D9D9")
        for c_i, h in enumerate(["監測項目", "導電度 μS/cm", "氨氮 mg/L", "導電度 μS/cm", "氨氮 mg/L"]):
            self._set_cell(tgw.cell(2, c_i), h, size_pt=10.5, bold=False, shade_hex="D9D9D9")
        for r_i, lbl in enumerate(["污染監測標準(第二類)", "背景值", "停灌標準", "歷年監測"], start=3):
            self._set_cell(tgw.cell(r_i, 0), lbl, size_pt=10.5, bold=False)
            for c_i in range(1, 5):
                val = "0.25" if (r_i == 3 and c_i in (2, 4)) else ("－" if (r_i == 3 and c_i in (1, 3)) else "")
                self._set_cell(tgw.cell(r_i, c_i), val, size_pt=10.5, bold=False)
        self._lock_table_grid_and_widths(tgw, [2724, 1855, 1855, 1855, 1847], align_center=True)
        p_n1 = doc.add_paragraph(); p_n1.paragraph_format.space_before = Pt(4)
        self._format_run(p_n1.add_run("註：依據前行政院環境保護署108年3月修正公告監測頻率，本場為每2年進行1次地下水水質監測。"), size_pt=11, bold=False)

        # 兩表格間空一行
        doc.add_paragraph()

        p_so = doc.add_paragraph(); p_so.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_so.paragraph_format.space_before = Pt(12)
        self._format_run(p_so.add_run(f"{self.farm_full_name}－歷年土壤品質監測結果"), size_pt=14, bold=False)
        tso = doc.add_table(rows=6, cols=10); tso.style = 'Table Grid'; tso.autofit = False
        self._set_cell(tso.cell(0, 0).merge(tso.cell(1, 0)), "監測點", size_pt=10, bold=False, shade_hex="D9D9D9")
        for i, title in enumerate(["土壤1", "土壤2", "土壤3"]):
            c1, c2 = 1 + i*3, 3 + i*3
            self._set_cell(tso.cell(0, c1).merge(tso.cell(0, c2)), title, size_pt=10, bold=False, shade_hex="D9D9D9")
            self._set_cell(tso.cell(1, c1).merge(tso.cell(1, c2)), "", size_pt=10, bold=False, shade_hex="D9D9D9")
        for c_i, h in enumerate(["監測項目"] + ["導電度\nμS/cm", "銅\nmg/kg", "鋅\nmg/kg"] * 3):
            self._set_cell(tso.cell(2, c_i), h, size_pt=9.5, bold=False, shade_hex="D9D9D9")
        for r_i, lbl in enumerate(["背景值", "土壤污染監測標準\n(停灌標準)", "歷年監測"], start=3):
            self._set_cell(tso.cell(r_i, 0), lbl, size_pt=9.5, bold=False)
            for c_i in range(1, 10):
                val = ("－" if c_i in (1, 4, 7) else ("120" if c_i in (2, 5, 8) else "260")) if r_i == 4 else ""
                self._set_cell(tso.cell(r_i, c_i), val, size_pt=9.5, bold=False)
        self._lock_table_grid_and_widths(tso, [1980, 941, 902, 901, 902, 901, 902, 901, 902, 902], align_center=True)
        p_n2 = doc.add_paragraph(); p_n2.paragraph_format.space_before = Pt(4)
        self._format_run(p_n2.add_run("註：依據前行政院環境保護署108年3月修正公告監測頻率，本場為每2年進行1次土壤品質監測。"), size_pt=11, bold=False)

        # 從下一頁「1. 依水污染防治...」開始加入「申請書1、申請書2...」頁尾
        self._start_numbered_application_section(doc)

    def _build_page4_5_checklist(self, doc):
        # 第4~5頁：不要粗體、註1~4上標、表格字體大小12、註1~4精準縮排凸排
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Pt(14.4); p.paragraph_format.first_line_indent = Pt(-14.4)
        self._add_formatted_runs_with_sup(
            p,
            "1. 依水污染防治措施及檢測申報管理辦法第70-1條第1項規定，沼液沼渣農地肥分使用者註1，應檢具沼液沼渣作為農地肥分使用計畫（以下簡稱沼液沼渣農地肥分使用計畫），向農業主管機關提出申請，經農業主管機關審查同意後，報直轄市、縣（市）環保主管機關備查，並依登記事項運作，其沼液、沼渣作為肥分，應符合下列規定。",
            size_pt=12, bold=False
        )

        o = self.p4_opts
        def box(cond): return "■" if cond else "□"

        rows_content = [
            ("1", "畜牧業種類", f"{box(o['1']=='1')}非草食性動物（例如：豬）\n{box(o['1']=='2')}草食性動物（例如：牛）"),
            ("2", "厭氧發酵天數", f"{box(o['2']=='1')}五天 {box(o['2']=='2')}十天 {box(o['2']=='3')}個別計畫審查結果核定 {o['2_days'] or '     '} 天註2"),
            ("3", "沼液、沼渣", f"{box(o['3']=='1')}經厭氧發酵後\n{box(o['3']=='2')}經厭氧發酵後再經曝氣處理後"),
            ("4", "沼氣收集方式", f"{box(o['4']=='1')}紅泥沼氣收集袋{box(o['4']=='2')}其他：{o['4_other'] or '__________'}"),
            ("5", "施灌農地", f"{box(o['5']=='1')}為申請之沼液沼渣農地肥分使用者所有\n{box(o['5']=='2')}共同執行沼液沼渣農地肥分使用計畫之合約或出具同意書"),
            ("6", "施灌方式", f"{box(o['6']=='1')}溝灌{box(o['6']=='2')}漫灌{box(o['6']=='3')}以灌溉水混合溝灌或漫灌"),
            ("7", "應變緩衝容量（僅適用全量施灌者填寫）",
             f" {o['7_total'] or '     '} 天\n"
             f"{box('1' in o['7_choices'])}厭氧發酵設施 {o['7_days'].get('1', '     ')} 天\n"
             f"{box('2' in o['7_choices'])}其他貯存設施 {o['7_days'].get('2', '     ')} 天\n"
             f"{box('3' in o['7_choices'])}曝氣處理設施 {o['7_days'].get('3', '     ')} 天註3（以採再經曝氣處理者為限）"),
            ("8", "水污染防治許可證（文件）管理（僅限全量施灌之既設業者且已取得水污染防治許可證（文件）填寫）",
             f"(1)全量施灌：{box(o['8_1']=='1')}是{box(o['8_1']=='2')}否\n"
             f"(2)應變措施採行排放廢污水於地面水體：{box(o['8_2']=='1')}是{box(o['8_2']=='2')}否\n"
             f"(3)水污染防治許可證（文件）：\n{box(o['8_3']=='1')}願意保留\n{box(o['8_3']=='2')}無須保留註4")
        ]

        t = doc.add_table(rows=len(rows_content) + 4, cols=3)
        t.style = 'Table Grid'; t.autofit = False
        for i, (num, title, desc) in enumerate(rows_content):
            self._set_cell(t.cell(i, 0), num, size_pt=12, bold=False)
            self._set_cell(t.cell(i, 1), title, size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)
            self._set_cell(t.cell(i, 2), desc, size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, auto_sup=True)

        simple_notes = [
            "註1  沼液沼渣農地肥分使用者：指畜牧業或畜牧糞尿資源化處理中心（或沼氣再利用中心）之經營管理業者。",
            "註2  厭氧發酵天數，其為非草食性動物之畜牧業至少10天以上；其為草食性動物之畜牧業至少達5天以上，並應定期排出沼液、沼渣。但農業主管機關依個別計畫審查結果另為核定厭氧發酵天數者，依其核定之厭氧發酵天數。",
            "註3  應變緩衝容量至少10天，得由厭氧發酵設施、曝氣處理設施（以採再經曝氣處理者為限）或其他貯存設施提供，厭氧發酵設施容量超出規定之容量，得計入應變緩衝容量。",
        ]
        for j, n_txt in enumerate(simple_notes):
            mc = t.cell(len(rows_content) + j, 0).merge(t.cell(len(rows_content) + j, 2))
            self._set_cell(mc, n_txt, size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, left_indent_pt=26.4, first_line_indent_pt=-26.4)

        # 註4：精準對應附檔每一段落之縮排與凸排
        mc4 = t.cell(len(rows_content) + 3, 0).merge(t.cell(len(rows_content) + 3, 2))
        mc4.text = ""
        mc4.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        note4_paras = [
            (26.4, -26.4, "註4  全量肥分使用者，依水污染防治措施計畫及許可申請審查管理辦法第3條第5項第5款規定，免申請水措計畫及許可證（文件）。因全量個案再利用者亦無排放廢（污）水於地面水體，爰比照該規定，免申請水措計畫及許可證（文件）。對於既設全量肥分使用者或個案再利用者，其水污染防治許可證（文件）之保留或廢止，規定如下：\n1.  農業主管機關"),
            (38.4, None, "(１)  審核肥分使用計畫或個案再利用時，應先確認事項如下："),
            (62.4, None, "甲、是否全量施灌。\n乙、是否採行排放廢（污）水於地面水體之行為。\n丙、有否意願保留水污染防治許可證（文件）。"),
            (61.2, -22.8, "(２) 農業主管機關審查完成肥分使用計畫或個案再利用時，應一併將肥分使用計畫或個案再利用核准資料，通知環保主管機關。"),
            (41.0, -14.7, "2. 環保主管機關"),
            (61.2, -22.8, "(１) 接獲農業主管機關通知時，應確認8(1)、(2)、(3)事項，均為「是」，則為願意保留水污染防治許可證（文件），如(3)事項為否，則為不願意保留水污染防治許可證（文件）。"),
            (60.0, -21.6, "(２) 確認既設全量沼液沼渣農地肥分使用者不願意保留水污染防治許可證（文件）時，應依1.農業主管機關確認丙、為無意願保留水污染防治許可證（文件）之申請，辦理廢止程序，廢止日期應與沼液沼渣農地肥分使用計畫核准日期一致。"),
            (60.0, -21.6, "(３)確認既設全量沼液沼渣農地肥分使用者有願意保留水污染防治許可證（文件）時，原水污染防治許可證（文件）不予廢止。應於接獲農業主管機關通知後3日內以書面函文通知既設全量沼液沼渣農地肥分使用者下列事項："),
            (84.0, -21.6, "甲、農業主管機關○年○月○日○號函同意○○○自○年○月○日至○年○月○日沼液沼渣肥分使用計畫，每年○公噸沼液、沼渣，採全量施灌沼液、沼渣。"),
            (84.0, -21.6, "乙、水污染防治許可證（文件）有效期間，應依農業主管機關核准之沼液沼渣肥分使用計畫核准排放廢（污）水於地面水體之應變措施者，始得於應變期間排放廢（污）水於地面水體，並免辦理定期檢測申報。"),
            (84.0, -21.6, "丙、水污染防治許可證（文件）有效期限屆期（有效日期○年○月○日止），未依規定辦理展延者，其水污染防治許可證（文件）失效。"),
            (84.0, -21.6, "丁、全量沼液沼渣農地肥分使用者改為部分沼液沼渣農地肥分使用者，應先檢具沼液沼渣肥分使用計畫經農業主管機關同意，並向環保主管機關申請水污染防治許可證（文件）之變更。"),
            (84.0, -21.6, "戊、後續全量沼液沼渣農地肥分使用者如展延水污染防治許可證（文件），或因全量施灌改為部分施灌，變更水污染防治許可證（文件），應依水污染防治法進行資訊公開等相關事宜。"),
            (60.0, -21.6, "(４) 應於水污染源管制資料管理系統「管制現況」之「沼液沼渣農地肥分使用計畫」欄位，登錄下列相關事項，系統將自動轉載至水污法相關資訊公開平台，註明「部分沼液沼渣農地肥分使用者」、「全量沼液沼渣農地肥分使用者」。"),
            (84.0, -21.6, "甲、部分或全量沼液沼渣農地肥分使用者，應登錄農業主管機關名稱、核准日期、核准字號、有效期限、沼液沼渣農地肥分使用及每年沼液、沼渣施灌量。"),
            (84.0, -21.6, "乙、全量沼液沼渣農地肥分使用者，有意願保留原水污染防治許可證（文件），應登錄環保主管機關名稱、通知日期、通知字號及許可證（文件）有效期限。"),
            (84.0, -21.6, "丙、全量沼液沼渣農地肥分使用者，無意願保留原水污染防治許可證（文件），應登錄環保主管機關名稱、廢止日期、廢止字號。"),
        ]
        for idx, (li, fi, txt) in enumerate(note4_paras):
            np_p = mc4.paragraphs[0] if idx == 0 else mc4.add_paragraph()
            np_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            np_p.paragraph_format.space_before = Pt(0)
            np_p.paragraph_format.space_after = Pt(0)
            if li is not None: np_p.paragraph_format.left_indent = Pt(li)
            if fi is not None: np_p.paragraph_format.first_line_indent = Pt(fi)
            self._format_run(np_p.add_run(txt), size_pt=12, bold=False)

        self._lock_table_grid_and_widths(t, [621, 2126, 6628], align_center=True)
        doc.add_page_break()

    def _build_page6_8_basic(self, doc):
        st = self.slurry_term
        # 第6~7頁：表格文字大小改12，第貳部分□後文字皆有凸排
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Pt(14.4); p.paragraph_format.first_line_indent = Pt(-14.4)
        self._format_run(p.add_run("2. 申請沼液沼渣農地肥分使用時，應由沼液沼渣農地肥分使用者及農地使用人共同檢具沼液沼渣農地肥分使用計畫之內容及文件(如下表所示)，送農業主管機關審查。"), size_pt=12, bold=False)

        outer = doc.add_table(rows=1, cols=1); outer.style = 'Table Grid'; outer.autofit = False
        oc = outer.cell(0, 0); oc.text = ""
        p_ot = oc.paragraphs[0]; p_ot.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_ot.paragraph_format.space_before = Pt(4); p_ot.paragraph_format.space_after = Pt(4)
        self._format_run(p_ot.add_run("沼液沼渣農地肥分使用計畫"), size_pt=14, bold=False)

        nt = oc.add_table(rows=28, cols=10); nt.style = 'Table Grid'; nt.autofit = False
        nt_grid = [1331, 785, 1025, 959, 608, 134, 1417, 149, 1374, 2186]

        self._set_cell(nt.cell(0, 0), "申請日期：", size_pt=12, bold=False)
        self._set_cell(nt.cell(0, 1).merge(nt.cell(0, 2)), " 年 月 日", size_pt=12, bold=False)
        self._set_cell(nt.cell(0, 3).merge(nt.cell(0, 4)), "收件日期：", size_pt=12, bold=False)
        self._set_cell(nt.cell(0, 5).merge(nt.cell(0, 7)), " 年 月 日", size_pt=12, bold=False)
        self._set_cell(nt.cell(0, 8), "申請編號：", size_pt=12, bold=False)
        self._set_cell(nt.cell(0, 9), "", size_pt=12, bold=False)

        self._set_cell(nt.cell(1, 0).merge(nt.cell(1, 9)), "申請種類： □初次申請   □展延申請（審查文號：             ）", size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)
        self._set_cell(nt.cell(2, 0).merge(nt.cell(2, 9)), "壹、沼液沼渣農地肥分使用者、農地所有權人、管理人或使用人及沼液沼渣農地肥分使用沼液沼渣基本資料", size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)

        basic_rows = [
            (3, ["一、沼液沼渣農地肥分使用者名稱", "沼液沼渣農地肥分使用者登記證書編號", "負責人", "通訊地址"]),
            (4, [self.farm_full_name, "", "", ""]),
            (5, ["聯絡人", "聯絡電話", "傳真", "E-mail"]),
            (6, ["", "", "", ""]),
            (7, ["二、農地所有權人、管理人或使用人名稱", "登記證編號", "負責人", "通訊地址"]),
            (8, ["", "", "", ""]),
            (9, ["聯絡人", "聯絡電話", "傳真", "E-mail"]),
            (10, ["", "", "", ""]),
        ]
        for r_i, vals in basic_rows:
            self._set_cell(nt.cell(r_i, 0).merge(nt.cell(r_i, 1)), vals[0], size_pt=12, bold=False)
            self._set_cell(nt.cell(r_i, 2).merge(nt.cell(r_i, 5)), vals[1], size_pt=12, bold=False)
            self._set_cell(nt.cell(r_i, 6), vals[2], size_pt=12, bold=False)
            self._set_cell(nt.cell(r_i, 7).merge(nt.cell(r_i, 9)), vals[3], size_pt=12, bold=False)

        self._set_cell(nt.cell(11, 0).merge(nt.cell(11, 9)), "貳、沼液沼渣農地肥分使用計畫書項目內容", size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT)
        self._set_cell(nt.cell(12, 0), "項目", size_pt=12, bold=False)
        self._set_cell(nt.cell(12, 1).merge(nt.cell(12, 3)), "建議內容（請勾選）", size_pt=12, bold=False)
        self._set_cell(nt.cell(12, 4).merge(nt.cell(12, 5)), "頁碼", size_pt=12, bold=False)

        m_stamp1 = nt.cell(12, 6).merge(nt.cell(20, 9))
        self._set_cell(m_stamp1, "沼液沼渣農地肥分使用者及負責人蓋章處：\n\n\n\n\n\n\n\n中華民國    年    月    日", size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, v_align=WD_ALIGN_VERTICAL.TOP)
        m_stamp2 = nt.cell(21, 6).merge(nt.cell(27, 9))
        self._set_cell(m_stamp2, "農地所有權人、管理人或使用人及負責人蓋章處：\n(如為農民)   (如為法人，請蓋法人\n        印信及負責人章)\n\n\n\n中華民國    年    月    日", size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, v_align=WD_ALIGN_VERTICAL.TOP)

        self._set_cell(nt.cell(13, 0).merge(nt.cell(16, 0)), "一、沼液沼渣農地肥分使用者基本資料", size_pt=12, bold=False)
        self._set_cell(nt.cell(17, 0).merge(nt.cell(20, 0)), "二、申請施灌農地資料", size_pt=12, bold=False)
        self._set_cell(nt.cell(21, 0), "三、輸(運)送", size_pt=12, bold=False)
        self._set_cell(nt.cell(22, 0).merge(nt.cell(24, 0)), "四、施灌作業", size_pt=12, bold=False)
        self._set_cell(nt.cell(25, 0).merge(nt.cell(26, 0)), "五、監測事項", size_pt=12, bold=False)
        self._set_cell(nt.cell(27, 0), "附件", size_pt=12, bold=False)

        sug_items = [
            (13, "□畜牧場登記證書影本"),
            (14, "□畜禽飼養登記證影本"),
            (15, "□畜牧糞尿資源化處理中心（或沼氣再利用中心）之經營業者，其目的事業主管機關核發之相關許可、登記、執照或其他證明文件影本"),
            (16, f"□{st}檢測報告"),
            (17, "□共同執行沼液沼渣農地肥分使用計畫之合約或同意書影本"),
            (18, "□地號、地籍謄本影本、面積及作物別"),
            (19, "□施灌農地區域地下水水質背景值檢測報告"),
            (20, "□施灌農地土壤品質背景值檢測報告"),
            (21, f"□{st}輸(運)送方式及路線"),
            (22, f"□{st}施灌數量、方式、頻度、用途"),
            (23, f"□{st}施灌紀錄表格式"),
            (24, f"□暫停{st}作為農地肥分期間之因應措施"),
            (25, "□地下水水質監測項目及頻率"),
            (26, "□土壤品質監測項目及頻率"),
            (27, ""),
        ]
        for r_i, s_txt in sug_items:
            li_pt = 12.0 if s_txt.startswith("□") else None
            fi_pt = -12.0 if s_txt.startswith("□") else None
            self._set_cell(
                nt.cell(r_i, 1).merge(nt.cell(r_i, 3)), s_txt,
                size_pt=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
                left_indent_pt=li_pt, first_line_indent_pt=fi_pt
            )
            self._set_cell(nt.cell(r_i, 4).merge(nt.cell(r_i, 5)), "", size_pt=12, bold=False)

        self._lock_table_grid_and_widths(nt, nt_grid, align_center=True)
        self._lock_table_grid_and_widths(outer, [10207], align_center=True)
        doc.add_page_break()

        # 第8頁：一、沼液沼渣農地肥分使用者基本資料 & 1-1
        p_h1 = doc.add_paragraph(); p_h1.paragraph_format.left_indent = Pt(-14.2)
        self._format_run(p_h1.add_run("一、沼液沼渣農地肥分使用者基本資料"), size_pt=14, bold=True)
        p_11 = doc.add_paragraph(); p_11.paragraph_format.left_indent = Pt(-8.4); p_11.paragraph_format.space_before = Pt(6)
        self._format_run(p_11.add_run("1-1 畜牧場登記證書影本"), size_pt=14, bold=True)
        p_11b = doc.add_paragraph(); p_11b.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_11b.paragraph_format.left_indent = Pt(25.2); p_11b.paragraph_format.first_line_indent = Pt(27.4); p_11b.paragraph_format.space_before = Pt(6)
        self._format_run(p_11b.add_run(f"{self.farm_full_name}位於______，畜牧場登記證號為______，登記飼養{self.animal_zh}隻______頭，畜牧場登記證書影本如下:"), size_pt=14)
        doc.add_page_break()

    def _build_page10_11_consent(self, doc):
        # 第10頁：表格在同一頁 (h=18.65cm + cantSplit)、字體 20pt、依畜牧場與土地資料帶入、對應粗體
        ls = self.land_summary
        p_h2 = doc.add_paragraph()
        self._format_run(p_h2.add_run("二、申請施灌農地資料"), size_pt=14, bold=True)

        t7 = doc.add_table(rows=2, cols=1); t7.style = 'Table Grid'; t7.autofit = False
        t7.rows[0].height = Cm(1.30)
        t7.rows[1].height = Cm(18.65)
        for row in t7.rows:
            row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

        self._set_cell(t7.cell(0, 0), "2-1 共同執行沼液沼渣農地肥分使用計畫之合約或同意書影本", size_pt=14, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)

        c_body = t7.cell(1, 0); c_body.text = ""; c_body.vertical_alignment = WD_ALIGN_VERTICAL.TOP

        # P0: 首行縮排 40pt，全行 20pt 粗體
        p0 = c_body.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p0.paragraph_format.first_line_indent = Pt(40.0)
        p0.paragraph_format.space_before = Pt(4); p0.paragraph_format.space_after = Pt(2)
        self._format_run(p0.add_run(f"{ls['first_owner']}等{ls['owner_count']}人同意與{self.farm_full_name}共同提出沼液沼渣農地肥分使用計畫申請。"), size_pt=20, bold=True)

        # P1~P3: 空行
        for _ in range(3):
            pe = c_body.add_paragraph()
            pe.paragraph_format.space_before = Pt(4); pe.paragraph_format.space_after = Pt(2)

        # P4~P6: 事業、負責人、地址（標籤粗體，冒號與內容不粗體，皆 20pt）
        for lbl, val in [
            ("事       業", f"：{self.farm_full_name}"),
            ("負  責 人", "："),
            ("地       址", "："),
        ]:
            pl = c_body.add_paragraph()
            pl.paragraph_format.space_before = Pt(4); pl.paragraph_format.space_after = Pt(2)
            self._format_run(pl.add_run(lbl), size_pt=20, bold=True)
            self._format_run(pl.add_run(val), size_pt=20, bold=False)

        # P7~P8: 空行
        for _ in range(2):
            pe = c_body.add_paragraph()
            pe.paragraph_format.space_before = Pt(4); pe.paragraph_format.space_after = Pt(2)

        # P9~P10: 農地所有權人、地址
        for lbl, val in [
            ("農地所有權人、管理人或使用人", "："),
            ("地    址", "："),
        ]:
            pl = c_body.add_paragraph()
            pl.paragraph_format.space_before = Pt(4); pl.paragraph_format.space_after = Pt(2)
            self._format_run(pl.add_run(lbl), size_pt=20, bold=True)
            self._format_run(pl.add_run(val), size_pt=20, bold=False)

        # P11: (如為農民) (如為團體或法人)
        p11 = c_body.add_paragraph()
        p11.paragraph_format.space_before = Pt(4); p11.paragraph_format.space_after = Pt(2)
        self._format_run(p11.add_run("(如為農民)                         (如為團體或法人)"), size_pt=20, bold=False)

        # P12~P13: 空行 + 中華民國日期置中
        for _ in range(2):
            pe = c_body.add_paragraph()
            pe.paragraph_format.space_before = Pt(4); pe.paragraph_format.space_after = Pt(2)
        p_dt = c_body.add_paragraph()
        p_dt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_dt.paragraph_format.space_before = Pt(4); p_dt.paragraph_format.space_after = Pt(2)
        self._format_run(p_dt.add_run("中華民國      年      月      日"), size_pt=20, bold=False)

        self._lock_table_grid_and_widths(t7, [10541], align_center=True)
        doc.add_page_break()

    def _build_page13_14_gw_soil_bg(self, doc):
        t_gw_num, t_so_num = self.t_nums['gw'], self.t_nums['soil']
        county_town_str = self._get_county_town_str()

        # 第12頁（2-3 地下水）：上方文字帶入縣市+鄉鎮及擇定上下游監測井、表格無粗體、表格後文字 10.5pt 單行間距
        p23 = doc.add_paragraph(); self._format_run(p23.add_run("2-3 施灌農地上、下游地下水水質背景值檢測"), size_pt=14, bold=True)
        p231 = doc.add_paragraph(); p231.paragraph_format.left_indent = Pt(14.2)
        self._format_run(p231.add_run("2-3-1施灌農地範圍地下水流向及背景值"), size_pt=14, bold=True)
        p23b = doc.add_paragraph(); p23b.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p23b.paragraph_format.left_indent = Pt(14.2); p23b.paragraph_format.first_line_indent = Pt(28.3)
        self._format_run(
            p23b.add_run(
                f"經彙整{county_town_str}周遭地區之地下水流向，施灌農地之地下水氨氮達地下水污染監測標準時需監測地下水上、下游，"
                f"故擇定--------作為地下水之上游監測井，-----------為地下水之下游監測井(如圖1)；有關地下水水質監測項目及背景值之檢測資料，詳如表{t_gw_num}。"
            ),
            size_pt=14, bold=False
        )

        pt4 = doc.add_paragraph(); pt4.alignment = WD_ALIGN_PARAGRAPH.CENTER; pt4.paragraph_format.space_before = Pt(6)
        self._format_run(pt4.add_run(f"表{t_gw_num}  沼液沼渣農地肥分使用農地地下水水質背景值"), size_pt=14, bold=True)
        t4 = doc.add_table(rows=6, cols=5); t4.style = 'Table Grid'; t4.autofit = False
        for c_i, h in enumerate(["項目", "地下水\n水位", "EC\n導電度", "□NH4+-N銨態氮或\n■NH3-N氨氮", "地下水井座標"]):
            self._set_cell(t4.cell(0, c_i), h, size_pt=10.5, bold=False)
        for c_i, u in enumerate(["單位", "M", "μS/cm", "mg/L", "經緯度"]):
            self._set_cell(t4.cell(1, c_i), u, size_pt=10.5, bold=False)
        for r_i, lbl in enumerate(["上游：", "下游：", "污染監測標準(第二類)", "污染管制標準(第二類)"], start=2):
            self._set_cell(t4.cell(r_i, 0), lbl, size_pt=10.5, bold=False)
            for c_i in range(1, 5):
                val = "0.25" if (r_i == 4 and c_i == 3) else ("―" if r_i >= 4 else "")
                self._set_cell(t4.cell(r_i, c_i), val, size_pt=10.5, bold=False)
        self._lock_table_grid_and_widths(t4, [3261, 850, 993, 1984, 2889], align_center=True)

        gw_notes = [
            "註1：N.D.表示低於方法偵測極限。",
            "註2：地下水井得以施灌農地區域位址之民井或地下水水質監測井為之。",
            "註3：施灌農地之地下水氨氮達地下水污染監測標準時，應監測施灌農地範圍上下游之地下水背景值。",
            "註4：施灌農地之地下水水流方向不明確或施灌農地區域位址之民井地下水位太低，代表性不足者，得以附近環保主管機關、水利主管機關、地方農田水利會或專家學者所屬監測井之監測資料為佐證。",
            "註5：同一沼液沼渣農地肥分使用者，施灌於二以上之鄰近農地，其地下水水質得以一施灌農地之監測值為之。",
            f"採樣單位及採樣時間：______會同{self.county}環境保護局，中華民國     年     月     日。",
            "檢測單位：__________________，為環境部國環院許可之檢測公司。",
            "資料來源：經濟部水利署水文資訊網整合服務系統https://gweb.wra.gov.tw/Hydroinfo/?id=Index。"
        ]
        for nt_txt in gw_notes:
            pn = doc.add_paragraph()
            pn.paragraph_format.left_indent = Pt(28.1)
            pn.paragraph_format.first_line_indent = Pt(-28.1)
            pn.paragraph_format.line_spacing = 1.0
            pn.paragraph_format.space_before = Pt(2)
            pn.paragraph_format.space_after = Pt(0)
            self._format_run(pn.add_run(nt_txt), size_pt=10.5, bold=False)
        p_fig1 = doc.add_paragraph(); p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_fig1.paragraph_format.space_before = Pt(12)
        self._format_run(p_fig1.add_run("圖1  地下水流向及監測點示意圖"), size_pt=12, bold=True)
        doc.add_page_break()

        # 第13頁（2-4 土壤）：表格無粗體、表格後文字 10.5pt 單行間距
        p24 = doc.add_paragraph(); p24.paragraph_format.left_indent = Pt(7.1)
        self._format_run(p24.add_run("2-4 施灌農地土壤品質監測"), size_pt=14, bold=True)
        p241 = doc.add_paragraph(); p241.paragraph_format.left_indent = Pt(14.2)
        self._format_run(p241.add_run("2-4-1土壤特性背景值"), size_pt=14, bold=True)
        p24b = doc.add_paragraph(); p24b.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p24b.paragraph_format.left_indent = Pt(28.3); p24b.paragraph_format.first_line_indent = Pt(24.8)
        self._format_run(p24b.add_run(f"土壤採樣點，如圖2所示；有關土壤品質監測項目及背景值之檢測資料，詳如表{t_so_num}。"), size_pt=14, bold=False)

        pt5 = doc.add_paragraph(); pt5.alignment = WD_ALIGN_PARAGRAPH.CENTER; pt5.paragraph_format.space_before = Pt(6)
        self._format_run(pt5.add_run(f"表{t_so_num}  沼液沼渣農地肥分使用農地土壤特性及背景值"), size_pt=14, bold=True)
        t5 = doc.add_table(rows=6, cols=6); t5.style = 'Table Grid'; t5.autofit = False
        for c_i, h in enumerate(["項目", "採樣深度", "土壤質地", "EC導電度", "Cu\n銅", "Zn\n鋅"]):
            self._set_cell(t5.cell(0, c_i), h, size_pt=10.5, bold=False)
        for c_i, u in enumerate(["單位", "cm", "－", "μS/cm", "mg/kg", "mg/kg"]):
            self._set_cell(t5.cell(1, c_i), u, size_pt=10.5, bold=False)
        for r_i, lbl in enumerate(["混合樣本", "混合樣本", "混合樣本", "土壤污染監測標準"], start=2):
            self._set_cell(t5.cell(r_i, 0), lbl, size_pt=10.5, bold=False)
            for c_i in range(1, 6):
                val = ("120" if c_i == 4 else ("260" if c_i == 5 else "－")) if r_i == 5 else ""
                self._set_cell(t5.cell(r_i, c_i), val, size_pt=10.5, bold=False)
        self._lock_table_grid_and_widths(t5, [3199, 1197, 1197, 1325, 996, 996], align_center=True)

        soil_notes = [
            "註1：導電度測定之土壤樣品係以土水比1：5之比例加入去離子水。",
            "註2：土壤品質得採個別施灌區域內之土壤個別樣品混合物代表此區域之土壤平均濃度值。",
            f"採樣單位(含會同單位)及採樣時間：______會同{self.county}環境保護局，中華民國     年     月     日。",
            "檢測單位：__________________，為環境部國環院許可之檢測公司。"
        ]
        for nt_txt in soil_notes:
            pn = doc.add_paragraph()
            pn.paragraph_format.left_indent = Pt(28.1)
            pn.paragraph_format.first_line_indent = Pt(-28.1)
            pn.paragraph_format.line_spacing = 1.0
            pn.paragraph_format.space_before = Pt(2)
            pn.paragraph_format.space_after = Pt(0)
            self._format_run(pn.add_run(nt_txt), size_pt=10.5, bold=False)
        p_fig2 = doc.add_paragraph(); p_fig2.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_fig2.paragraph_format.space_before = Pt(12)
        self._format_run(p_fig2.add_run("圖2  施灌地之土壤採樣點示意圖"), size_pt=12, bold=True)
        doc.add_page_break()

    def _build_page15_transport(self, doc):
        st, tv = self.slurry_term, self.transport_vals
        def box(k): return "■" if self.transport_opt == k else "□"

        p_h3 = doc.add_paragraph(); p_h3.paragraph_format.left_indent = Pt(-14.2)
        self._format_run(p_h3.add_run(f"三、{st}輸(運)送方式及路線"), size_pt=14, bold=True)

        t11_box = doc.add_table(rows=1, cols=1); t11_box.style = 'Table Grid'; t11_box.autofit = False
        t11_box.rows[0].height = Cm(3.80)
        cb = t11_box.cell(0, 0); cb.text = ""; cb.vertical_alignment = WD_ALIGN_VERTICAL.TOP

        p_31 = cb.paragraphs[0]; p_31.paragraph_format.space_before = Pt(2); p_31.paragraph_format.space_after = Pt(4)
        self._format_run(p_31.add_run("3-1 輸(運)送方式"), size_pt=14, bold=True)

        lines = [
            f"{box('1')}管線(以 {tv['p_inch'] or '  '} 英吋管徑，沉水馬達以 {tv['p_hp'] or '   '} HP計，其施灌量為 {tv['p_vol'] or '  '} 公噸/分鐘)",
            f"{box('2')}密閉式槽車（ {tv['t_cnt'] or '   '} 輛，車輛最大載運 {tv['t_max'] or '    '} 公噸，槽體最大裝載量 {tv['t_tank'] or '     '} 公噸)",
            f"{box('3')}施灌車附載貯水桶（ {tv['s_cnt'] or '  '} 輛，車輛最大載運量 {tv['s_max'] or '   '} 公噸，貯水桶最大裝載量 {tv['s_tank'] or '   '} 公噸)"
        ]
        for ln in lines:
            pl = cb.add_paragraph(); pl.paragraph_format.left_indent = Pt(14); pl.paragraph_format.space_before = Pt(4)
            self._format_run(pl.add_run(ln), size_pt=13)
        self._lock_table_grid_and_widths(t11_box, [10636], align_center=True)

        p_32 = doc.add_paragraph(); p_32.paragraph_format.left_indent = Pt(9.8); p_32.paragraph_format.space_before = Pt(10)
        self._format_run(p_32.add_run("3-2 輸(運)送路線"), size_pt=14, bold=True)
        doc.add_page_break()

    def _build_page21_22_stop_and_monitor(self, doc):
        st = self.slurry_term
        doc.add_page_break()

        p42 = doc.add_paragraph(); p42.paragraph_format.left_indent = Pt(49.6); p42.paragraph_format.first_line_indent = Pt(-42.5)
        self._format_run(p42.add_run("4-2 施灌紀錄"), size_pt=14, bold=True)
        p42b = doc.add_paragraph(); p42b.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; p42b.paragraph_format.left_indent = Pt(42.0)
        self._format_run(p42b.add_run("每次施灌均記錄沼液沼渣農地肥分使用地點、日期、氣象狀況、沼液沼渣農地肥分使用操作方式及量，紀錄表格式如附件4。"), size_pt=14)

        p43 = doc.add_paragraph(); p43.paragraph_format.left_indent = Pt(49.6); p43.paragraph_format.first_line_indent = Pt(-42.5); p43.paragraph_format.space_before = Pt(8)
        self._format_run(p43.add_run("4-3 暫停沼液沼渣作為農地肥分期間之因應措施"), size_pt=14, bold=True)
        measures = [
            "◎自中央氣象署發布大雨、豪雨特報日起，至解除日後三日之期間，暫停施用；風雨停息後，應等到人員車輛可於田間作業時，再恢復施灌。",
            "◎沼液沼渣農地肥分使用期間如果遇到抗爭，立即停止施灌，並向農業部提出報告，待狀況排除經該會同意後，再恢復施灌。",
            f"◎若遇雨季或不適合施灌時，經厭氧發酵後之{st}需貯存於厭氧發酵設施或其他貯存設施，或處理至符合放流水標準後排放於許可之排放管道。",
            f"◎施灌車裝填{st}，施灌車清洗皆需在牧場內完成，清洗貯水槽或貯水桶所產生之廢水，皆併入牧場的厭氧發酵設施或其他貯存、處理設施處理。",
            "◎施灌車載運之貯水槽為密閉式，以確保於運送過程中不滲漏。",
            f"◎沼液沼渣農地肥分使用期間，每 1 年向農業部及直轄市、縣（市）環保局提送沼液沼渣農地肥分使用紀錄。若發生{st}作為農地肥分使用期間，地下水水質監測結果各項污染物指標有明顯上升趨勢或土壤品質檢測結果達土壤污染監測標準之限值，立即停止施灌。(提醒!倘背景值已超出標準，建議提出停灌的上限值或倍數)。"
        ]
        for m in measures:
            pm = doc.add_paragraph(); pm.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pm.paragraph_format.left_indent = Pt(51.9); pm.paragraph_format.first_line_indent = Pt(-16.5); pm.paragraph_format.space_before = Pt(3)
            self._format_run(pm.add_run(m), size_pt=12)

        def calc_stop(bg):
            if bg is None: return ""
            val = 0.25 if bg < 0.25 else r_half_up(bg * 2.0, 2)
            return f"{val}\n(mg/L)"

        t_stop = doc.add_table(rows=5, cols=4); t_stop.style = 'Table Grid'; t_stop.autofit = False
        for c_i, h in enumerate(["監測點", "測項", "停灌標準", "備註"]):
            self._set_cell(t_stop.cell(0, c_i), h, size_pt=11, bold=True)
        self._set_cell(t_stop.cell(1, 0), "上游", size_pt=11); self._set_cell(t_stop.cell(2, 0), "下游", size_pt=11)
        self._set_cell(t_stop.cell(1, 1).merge(t_stop.cell(2, 1)), "氨氮", size_pt=11)
        self._set_cell(t_stop.cell(1, 2), calc_stop(self.gw_bg_up), size_pt=11)
        self._set_cell(t_stop.cell(2, 2), calc_stop(self.gw_bg_down), size_pt=11)
        self._set_cell(t_stop.cell(1, 3).merge(t_stop.cell(2, 3)), "背景值小於0.25 mg/L，以0.25mg/L為限\n背景值大於0.25 mg/L，以背景值之2倍為限", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
        self._set_cell(t_stop.cell(3, 0).merge(t_stop.cell(4, 0)), "土壤", size_pt=11)
        self._set_cell(t_stop.cell(3, 1), "銅", size_pt=11); self._set_cell(t_stop.cell(3, 2), "120\n(mg/kg)", size_pt=11)
        self._set_cell(t_stop.cell(3, 3), "土壤污染監測標準:120 mg/kg", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
        self._set_cell(t_stop.cell(4, 1), "鋅", size_pt=11); self._set_cell(t_stop.cell(4, 2), "260\n(mg/kg)", size_pt=11)
        self._set_cell(t_stop.cell(4, 3), "土壤污染監測標準:260 mg/kg", size_pt=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
        self._lock_table_grid_and_widths(t_stop, [1479, 1036, 1428, 5408], align_center=True)

        # 第21頁（五、監測事項）：表格下半部註的縮排凸排 (L=46.0pt, FI=-22.0pt)
        doc.add_page_break()
        vol = self.table9_summary['total_vol']
        if self.animal_type == 'cow':
            if vol <= 2000: rng_txt, gw_f, gw_desc, so_f, so_desc = "≦2,000公噸", "1次/2年", "2年採樣檢測1次", "1次/2年", "每2年"
            elif vol < 6000: rng_txt, gw_f, gw_desc, so_f, so_desc = "2,000~6,000公噸", "1次/年", "每年採樣檢測1次", "1次/年", "每年"
            else: rng_txt, gw_f, gw_desc, so_f, so_desc = "≧6,000公噸", "1次/半年", "每半年採樣檢測1次", "1次/年", "每年"
        else:
            if vol <= 6000: rng_txt, gw_f, gw_desc, so_f, so_desc = "≦6,000公噸", "1次/2年", "2年採樣檢測1次", "1次/2年", "每2年"
            elif vol < 18000: rng_txt, gw_f, gw_desc, so_f, so_desc = "6,000~18,000公噸", "1次/年", "每年採樣檢測1次", "1次/年", "每年"
            else: rng_txt, gw_f, gw_desc, so_f, so_desc = "≧18,000公噸", "1次/半年", "每半年採樣檢測1次", "1次/年", "每年"

        p5 = doc.add_paragraph(); p5.paragraph_format.left_indent = Pt(-14.2)
        self._format_run(p5.add_run("五、監測事項"), size_pt=14, bold=True)

        t19 = doc.add_table(rows=3, cols=1); t19.style = 'Table Grid'; t19.autofit = False
        c0 = t19.cell(0, 0); c0.text = ""
        p51 = c0.paragraphs[0]; self._format_run(p51.add_run("5-1地下水水質監測項目及頻率"), size_pt=13, bold=True)
        p51b = c0.add_paragraph(); p51b.paragraph_format.first_line_indent = Pt(26)
        self._format_run(p51b.add_run(f"地下水水質監測項目同表{self.t_nums['gw']}背景值之檢測項目，如導電度(EC)、銨態氮(NH4+-N)或氨氮(NH3-N)；此外，監測採樣頻率為{gw_desc}(依水污染防治措施及檢測申報管理辦法附表四規定，施灌{st}每年{rng_txt}，地下水監測頻率{gw_f})。"), size_pt=12)

        c1 = t19.cell(1, 0); c1.text = ""
        p52 = c1.paragraphs[0]; self._format_run(p52.add_run("5-2土壤品質監測項目及頻率"), size_pt=13, bold=True)
        p52b = c1.add_paragraph(); p52b.paragraph_format.first_line_indent = Pt(26)
        self._format_run(p52b.add_run(f"土壤品質監測項目同表{self.t_nums['soil']}背景值之檢測項目，如土壤導電度(EC)、銅(Cu)、鋅(Zn)；{so_desc}於施灌地之表土(0~20公分)採樣檢測1次(依水污染防治措施及檢測申報管理辦法附表四規定，施灌{st}每年{rng_txt}，土壤監測頻率{so_f})。"), size_pt=12)

        c2 = t19.cell(2, 0); c2.text = ""
        mon_notes = [
            (None, None, "註：地下水水質及土壤品質之監測，有下列情形之一者，依其規定："),
            (46.0, -22.0, "一、施灌農地之地下水氨氮達地下水污染監測標準時，應監測施灌農地範圍上下游之地下水背景值。"),
            (46.0, -22.0, "二、施灌農地之地下水水流方向不明確或施灌農地區域位址之民井地下水位太低，代表性不足者，得以附近環保主管機關、水利主管機關、地方農田水利會或專家學者所屬監測井之監測資料為佐證。"),
            (46.0, -22.0, "三、同一沼液沼渣農地肥分使用者，施灌於二以上之鄰近農地，其地下水水質得以一施灌農地之監測值為之；土壤品質得採個別施灌區域內之土壤個別樣品混合物代表此區域之土壤平均濃度值。"),
            (46.0, -22.0, "四、依據前行政院環境保護署108年3月份修正公告監測頻率，如下表所示：")
        ]
        for idx, (li, fi, mn) in enumerate(mon_notes):
            pmn = c2.paragraphs[0] if idx == 0 else c2.add_paragraph()
            pmn.paragraph_format.space_before = Pt(2)
            pmn.paragraph_format.space_after = Pt(0)
            if li is not None: pmn.paragraph_format.left_indent = Pt(li)
            if fi is not None: pmn.paragraph_format.first_line_indent = Pt(fi)
            self._format_run(pmn.add_run(mn), size_pt=11, bold=False)

        tm = c2.add_table(rows=7, cols=4); tm.style = 'Table Grid'; tm.autofit = False
        for c_i, h in enumerate(["農地肥分使用情形", "核准施灌量\n（公噸/年）", "地下水\n監測頻率", "土壤\n監測頻率"]):
            self._set_cell(tm.cell(0, c_i), h, size_pt=10.5, bold=True)
        self._set_cell(tm.cell(1, 0).merge(tm.cell(3, 0)), "使用沼渣或沼液沼渣混合施灌", size_pt=10.5)
        self._set_cell(tm.cell(4, 0).merge(tm.cell(6, 0)), "僅使用沼液施灌", size_pt=10.5)
        for r_i, (v1, v2, v3) in enumerate([
            ("≦2,000", "1 次/2 年", "1 次/2 年"), ("2,000~6,000", "1 次/年", "1 次/年"), ("≧6,000", "1 次/半年", "1 次/年"),
            ("≦6,000", "1 次/2 年", "1 次/2 年"), ("6,000~18,000", "1 次/年", "1 次/年"), ("≧18,000", "1 次/半年", "1 次/年"),
        ], start=1):
            self._set_cell(tm.cell(r_i, 1), v1, size_pt=10.5)
            self._set_cell(tm.cell(r_i, 2), v2, size_pt=10.5)
            self._set_cell(tm.cell(r_i, 3), v3, size_pt=10.5)
        self._lock_table_grid_and_widths(tm, [2311, 2225, 2410, 2126], align_center=True)
        self._lock_table_grid_and_widths(t19, [10720], align_center=True)

    def _add_crop_description_and_table(self, doc, c_data):
        letter, crop_name, t_num, cfg = c_data['letter'], c_data['crop_name'], c_data['table_num'], c_data['cfg']
        p_let = doc.add_paragraph()
        p_let.paragraph_format.left_indent = Pt(70); p_let.paragraph_format.first_line_indent = Pt(-28); p_let.paragraph_format.space_before = Pt(6)
        self._format_run(p_let.add_run(f"{letter}："), size_pt=14)

        for left_pt, para_text in self._get_crop_paragraphs_text(c_data):
            p_desc = doc.add_paragraph()
            p_desc.paragraph_format.left_indent = Pt(left_pt); p_desc.paragraph_format.first_line_indent = Pt(28); p_desc.paragraph_format.space_before = Pt(6)
            self._format_run(p_desc.add_run(para_text), size_pt=14)

        p_t_title = doc.add_paragraph(); p_t_title.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_t_title.paragraph_format.space_before = Pt(6)
        self._format_run(p_t_title.add_run(f"表{t_num}  {crop_name}施灌方式總表"), size_pt=14, bold=True)

        rows_list = c_data['rows']
        num_rows = 2 + len(rows_list) + 1
        tbl = doc.add_table(rows=num_rows, cols=13); tbl.style = 'Table Grid'; tbl.autofit = False
        tbl.rows[0].height = Cm(1.31)
        for r_i in (0, 1):
            for c_i in range(13): self._set_cell_shading(tbl.cell(r_i, c_i), "D9D9D9")

        headers_top = ["編號", "縣市", "鄉鎮", "地段", "施灌地\n面積\n(公頃)", "每期施灌量\n(公噸)", "", "每次\n施灌量\n(公噸)", "次數\n/期", "期數\n/年", "每年總\n施灌量\n(公噸)", "每年可獲\n得氮肥量\n(公斤)", "減少肥料使用量\n(包)"]
        for c_i in [0, 1, 2, 3, 4, 7, 8, 9, 10, 11, 12]:
            self._set_cell(tbl.cell(0, c_i).merge(tbl.cell(1, c_i)), headers_top[c_i], size_pt=10, shade_hex="D9D9D9")
        self._set_cell(tbl.cell(0, 5).merge(tbl.cell(0, 6)), "每期施灌量\n(公噸)", size_pt=10, shade_hex="D9D9D9")
        self._set_cell(tbl.cell(1, 5), f"基肥\n{cfg['base_times']}次", size_pt=10, shade_hex="D9D9D9")
        self._set_cell(tbl.cell(1, 6), f"追肥\n{cfg['top_times']}次", size_pt=10, shade_hex="D9D9D9")

        for r_idx, r_data in enumerate(rows_list, start=2):
            for c_i, v in enumerate([r_data['id'], r_data['town'], r_data['section'], r_data['land_no'], r_data['area_str'],
                                     fmt_num(r_data['base_vol'], 1), fmt_num(r_data['top_vol'], 1), fmt_num(r_data['each_vol'], 1),
                                     str(r_data['total_times']), str(r_data['periods']), fmt_num(r_data['annual_vol'], 1),
                                     fmt_num(r_data['n_kg'], 1), fmt_num(r_data['bags'], 1)]):
                self._set_cell(tbl.cell(r_idx, c_i), v, size_pt=10)

        last_r = num_rows - 1
        self._set_cell(tbl.cell(last_r, 0).merge(tbl.cell(last_r, 3)), "總計", size_pt=10)
        for off, v in enumerate([c_data['sum_area_str'], fmt_num(c_data['sum_base'], 1), fmt_num(c_data['sum_top'], 1, comma=True),
                                 fmt_num(c_data['sum_each'], 1), "─", "─", fmt_num(c_data['sum_annual'], 1),
                                 fmt_num(c_data['sum_n_kg'], 1), fmt_num(c_data['sum_bags'], 1)]):
            self._set_cell(tbl.cell(last_r, 4 + off), v, size_pt=10)

        self._lock_table_grid_and_widths(tbl, cfg['grid_dxa'], tbl_ind_dxa=80, cell_mar_lr_dxa=85)
        doc.add_paragraph().paragraph_format.space_before = Pt(6)

    def generate_word(self, output_docx):
        doc = Document()
        for section in doc.sections:
            section.top_margin = Cm(2.54); section.bottom_margin = Cm(2.54)
            section.left_margin = Cm(1.91); section.right_margin = Cm(1.91)
            self._setup_header(section)

        style = doc.styles['Normal']; style.font.name = 'Times New Roman'; style.font.size = Pt(12)
        style._element.rPr.rFonts.set(qn('w:ascii'), 'Times New Roman')
        style._element.rPr.rFonts.set(qn('w:hAnsi'), 'Times New Roman')
        style._element.rPr.rFonts.set(qn('w:eastAsia'), '標楷體')

        st, az = self.slurry_term, self.animal_zh
        self._build_page1_cover(doc)
        self._build_page2_3_renewal(doc)
        self._build_page4_5_checklist(doc)
        self._build_page6_8_basic(doc)

        # 第 9 頁：1-2 沼液沼渣檢測報告
        p0 = doc.add_paragraph(); self._format_run(p0.add_run("1-2 沼液沼渣檢測報告"), size_pt=14, bold=True)
        p1 = doc.add_paragraph(); p1.paragraph_format.first_line_indent = Pt(28)
        hc = f"；參考過去申請案件之{st}檢測數據，本案{st}測值級距如表{self.t_nums['hist']}所示" if self.include_hist_table else ""
        self._format_run(p1.add_run(f"本案沼液沼渣農地肥分使用係經厭氧發酵後（{az}）之{st}，特性及分析資料如表{self.t_nums['slurry']}{hc}。"), size_pt=14)

        p2 = doc.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.CENTER; p2.paragraph_format.space_before = Pt(6)
        self._format_run(p2.add_run(f"表{self.t_nums['slurry']}  {st}特性及成分分析表"), size_pt=14, bold=True)
        t1 = doc.add_table(rows=5, cols=7); t1.style = 'Table Grid'; t1.autofit = False
        self._set_cell(t1.cell(0, 0).merge(t1.cell(1, 0)), st, size_pt=12)
        self._set_cell(t1.cell(0, 1).merge(t1.cell(0, 6)), "■經厭氧發酵後", size_pt=12)
        self._set_cell(t1.cell(1, 1).merge(t1.cell(1, 6)), "□經厭氧發酵後再經曝氣處理後", size_pt=12)
        t1.rows[2].height = Cm(1.69); t1.rows[3].height = Cm(1.00); t1.rows[4].height = Cm(1.00)
        for i, h in enumerate(["項目", "pH\n氫離子濃度指數", "EC\n導電度", "TN\n總氮", "TP\n總磷", "Cu\n銅", "Zn\n鋅"]): self._set_cell(t1.cell(2, i), h, size_pt=12, bold=True)
        for i, u in enumerate(["單位", "─", "µS/cm", "mg/L", "mg/L", "mg/L", "mg/L"]): self._set_cell(t1.cell(3, i), u, size_pt=12, bold=(i == 0))
        d = self.pdf_data
        for i, v in enumerate(["檢測值", f"{d['pH_str']}({d['temp']}℃)", d['EC_str'], d['TN_str'], d['TP_str'], d['Cu_str'], d['Zn_str']]): self._set_cell(t1.cell(4, i), v, size_pt=12, bold=(i == 0))
        self._lock_table_grid_and_widths(t1, [1370, 1462, 1388, 1389, 1388, 1388, 1389], align_center=True)

        p3 = doc.add_paragraph(); p3.paragraph_format.space_before = Pt(4)
        self._format_run(p3.add_run(f"採樣單位(含會同單位)及採樣時間：{self.applicant_name}會同{self.county}環境保護局，中華民國{d['sample_date']}。\n檢測單位：{d['agency']}，為環境部國環院許可之檢測公司。"), size_pt=12)

        if self.include_hist_table:
            p4 = doc.add_paragraph(); p4.alignment = WD_ALIGN_PARAGRAPH.CENTER; p4.paragraph_format.space_before = Pt(12)
            self._format_run(p4.add_run(f"表{self.t_nums['hist']}  {self.county}沼液沼渣農地肥分使用計畫{st}歷年數值級距"), size_pt=14, bold=True)
            t2 = doc.add_table(rows=9, cols=7); t2.style = 'Table Grid'; t2.autofit = False
            for i, h in enumerate(["", "pH\n氫離子濃度指數", "導電度\n(µS/cm)", "總氮\n(mg/L)", "總磷\n(mg/L)", "銅(mg/L)", "鋅(mg/L)"]): self._set_cell(t2.cell(0, i), h, size_pt=10.5, bold=True)
            dots = self._get_level_dots()
            for l_i, lv in enumerate([
                ("0-25%(低)", "<7.4", "<3,400", "<278", "<13.3", "<0.04", "<0.19"),
                ("26-50%\n(中偏低)", "7.4-7.8", "3,400-4,445", "278-419", "13.3-24.1", "0.04-0.11", "0.19-0.57"),
                ("51-75%\n(中偏高)", "7.8-8.1", "4,445-5,908", "419-620", "24.1-41.7", "0.11-0.30", "0.57-1.87"),
                ("76-100%\n(高)", ">8.1", ">5,908", ">620", ">41.7", ">0.30", ">1.87")
            ]):
                rr, dr = 1 + l_i * 2, 2 + l_i * 2
                t2.rows[rr].height = Cm(1.00); t2.rows[dr].height = Cm(1.00)
                for c_i, txt in enumerate(lv): self._set_cell(t2.cell(rr, c_i), txt, size_pt=10.5, bold=(c_i == 0))
                self._set_cell(t2.cell(dr, 0), "本案", size_pt=10.5, bold=True)
                for c_i, key in enumerate(['pH', 'EC', 'TN', 'TP', 'Cu', 'Zn'], start=1): self._set_cell(t2.cell(dr, c_i), dots[l_i][key], size_pt=12)
            self._lock_table_grid_and_widths(t2, [1376, 1754, 1234, 1234, 1234, 1234, 1646], align_center=True)
            p5 = doc.add_paragraph(); p5.paragraph_format.space_before = Pt(6)
            self._format_run(p5.add_run("註：數據採本計畫執行時間自105年至114年，計517件。"), size_pt=12)

        doc.add_page_break()
        self._build_page10_11_consent(doc)

        # 第 11 頁：2-2 施灌農地資料
        ls, t_land_num = self.land_summary, self.t_nums['land']
        p_22 = doc.add_paragraph(); self._format_run(p_22.add_run("2-2 施灌農地資料"), size_pt=14, bold=True)
        p_22i = doc.add_paragraph(); p_22i.paragraph_format.first_line_indent = Pt(28); p_22i.paragraph_format.space_before = Pt(6)
        self._format_run(p_22i.add_run(f"{ls['first_owner']}等{ls['owner_count']}人擬使用{self.farm_full_name}{st}施灌{ls['crops_str']}農地，施灌農地地號、面積及作物別詳如表{t_land_num}，地籍謄本影本如附件。"), size_pt=14)
        pt3 = doc.add_paragraph(); pt3.alignment = WD_ALIGN_PARAGRAPH.CENTER; pt3.paragraph_format.space_before = Pt(6)
        self._format_run(pt3.add_run(f"表{t_land_num}  施灌農地所有人、地號及明細"), size_pt=14, bold=True)
        t3_rows = 1 + len(self.lands) + 1
        t3 = doc.add_table(rows=t3_rows, cols=11); t3.style = 'Table Grid'; t3.autofit = False
        for c_i, h in enumerate(["編號", "縣市", "鄉\n(鎮市區)", "地段", "地號", "面積\n(公頃)", "土地所有權人、管理人或使用人", "有無地下水井", "種植\n作物", "土壤\n質地", "座標與監測點"]):
            self._set_cell(t3.cell(0, c_i), h, size_pt=10, shade_hex="D9D9D9")
        for r_idx, item in enumerate(self.lands, start=1):
            for c_i, v in enumerate([item['id'], item['county'], item['town'], item['section'], item['land_no'], fmt_area(item['area']), item['owner'], item['well'], item['crop_raw'], item['soil'], item['coord']]):
                self._set_cell(t3.cell(r_idx, c_i), v, size_pt=10)
        self._set_cell(t3.cell(t3_rows - 1, 0).merge(t3.cell(t3_rows - 1, 4)), "施灌面積合計", size_pt=10)
        self._set_cell(t3.cell(t3_rows - 1, 5).merge(t3.cell(t3_rows - 1, 10)), f"{ls['total_area_str']} 公頃", size_pt=10)
        self._lock_table_grid_and_widths(t3, [539, 851, 850, 850, 539, 1026, 992, 539, 850, 596, 2410], tbl_ind_dxa=80, cell_mar_lr_dxa=57)
        p_s1 = doc.add_paragraph(); p_s1.paragraph_format.space_before = Pt(6)
        self._format_run(p_s1.add_run("資料來源：1.內政部國土測繪中心-國土測繪圖資網路地圖服務系統，http://maps.nlsc.gov.tw/(面積及座標)。 "), size_pt=10)
        p_s2 = doc.add_paragraph(); p_s2.paragraph_format.left_indent = Pt(49.55); p_s2.paragraph_format.space_before = Pt(4)
        self._format_run(p_s2.add_run("2.農業部農地資訊查詢系統，https://talis.moa.gov.tw/alies/index.aspx(土壤質地)。"), size_pt=10)

        doc.add_page_break()
        self._build_page13_14_gw_soil_bg(doc)
        self._build_page15_transport(doc)

        # 四、施灌作業
        t9s = self.table9_summary
        cap_label = int(self.web_capacity) if float(self.web_capacity).is_integer() else self.web_capacity

        p_s4 = doc.add_paragraph(); self._format_run(p_s4.add_run("四、施灌作業"), size_pt=14, bold=True)
        p_s41 = doc.add_paragraph(); p_s41.paragraph_format.left_indent = Pt(18); p_s41.paragraph_format.space_before = Pt(6)
        self._format_run(p_s41.add_run(f"4-1 {st}施灌數量、方式、頻度、用途 "), size_pt=14, bold=True)
        p_s411 = doc.add_paragraph(); p_s411.paragraph_format.left_indent = Pt(30); p_s411.paragraph_format.space_before = Pt(6)
        self._format_run(p_s411.add_run(f"4-1-1 {st}施灌申請量： "), size_pt=14)
        p_of = doc.add_paragraph(); p_of.paragraph_format.left_indent = Pt(54); p_of.paragraph_format.space_before = Pt(6)
        self._format_run(p_of.add_run("□全量施灌(需有貯留設施)         公噸／年 "), size_pt=14)
        p_op = doc.add_paragraph(); p_op.paragraph_format.left_indent = Pt(54); p_op.paragraph_format.space_before = Pt(6)
        self._format_run(p_op.add_run(f"■部分施灌，施灌量{fmt_num(t9s['total_vol'], 1, comma=True)}公噸／年，其餘畜牧糞尿經廢水處理設施處理符合水污染防治法及放流水標準規定後放流。"), size_pt=14)

        p_ct = doc.add_paragraph(); p_ct.paragraph_format.left_indent = Pt(36); p_ct.paragraph_format.space_before = Pt(6)
        self._format_run(p_ct.add_run("(1) 施灌量計算"), size_pt=14)
        p_cb = doc.add_paragraph(); p_cb.paragraph_format.left_indent = Pt(54); p_cb.paragraph_format.first_line_indent = Pt(28); p_cb.paragraph_format.space_before = Pt(6)
        self._format_run(p_cb.add_run(
            f"本案以種植{ls['crops_str']}為主，施灌地面積總計為{ls['total_area_str']}公頃，"
            f"沼液沼渣農地肥分使用申請量為{fmt_num(t9s['total_vol'], 1, comma=True)}公噸/年，"
            f"平均每公頃施灌量為{fmt_num(t9s['avg_vol_per_ha'], 1, comma=True)}公噸/年，"
            f"又本案{st}含氮量為{d['TN_str']} mg/L，故每年可提供作物約{fmt_num(t9s['total_n_kg'], 1, comma=True)}公斤的氮肥量，"
            f"平均每公頃可提供{fmt_num(t9s['avg_n_per_ha'], 1, comma=True)}公斤氮肥量，"
            f"每年可減少約{fmt_num(t9s['total_bags'], 1, comma=True)}包台肥黑旺特5號(40公斤裝)使用。"
        ), size_pt=14)
        p_fi = doc.add_paragraph(); p_fi.paragraph_format.left_indent = Pt(54); p_fi.paragraph_format.space_before = Pt(6)
        self._format_run(p_fi.add_run("各種植作物施灌計算如下："), size_pt=14)
        self._build_fraction_table(doc, "施灌量(公噸) = ", [("面積(公頃) × 作物需氮量(kg/公頃) × 期數", False)], [(f"{st}含氮量(mg/L) × 10", False), ("-6", True)], [(" × 10", False), ("-3", True)], [1950, 5200, 1000], 1080)

        for c_data in self.crop_results: self._add_crop_description_and_table(doc, c_data)

        # 表9：無論前方是否有填輸送方式，皆計算並填寫槽車載運施灌量與總載運車次（預設 14 噸/車次）
        pt9 = doc.add_paragraph(); pt9.alignment = WD_ALIGN_PARAGRAPH.CENTER; pt9.paragraph_format.space_before = Pt(6)
        self._format_run(pt9.add_run(f"表{t9s['table_num']}  各類作物施灌方式總表"), size_pt=14, bold=True)
        t9_rows = 1 + len(self.crop_results) + 1
        t9 = doc.add_table(rows=t9_rows, cols=8); t9.style = 'Table Grid'; t9.autofit = False
        for c_i, h in enumerate(["編號", "施灌作物別", "總施灌面積(公頃)", "總施灌量(公噸)", "總獲得氮肥量(公斤)", "減少肥料使用量(包)", "槽車載運施灌量(公噸)", f"總載運車次({cap_label}噸/車次)"]):
            self._set_cell(t9.cell(0, c_i), h, size_pt=10, shade_hex="D9D9D9")
        for idx, c_data in enumerate(self.crop_results, start=1):
            for c_i, v in enumerate([
                str(idx), c_data['crop_name'], "" if c_data['is_rotation_dup'] else c_data['sum_area_str'],
                fmt_num(c_data['sum_annual'], 1, comma=True), fmt_num(c_data['sum_n_kg'], 1, comma=True),
                fmt_num(c_data['sum_bags'], 1, comma=True), fmt_num(c_data['sum_annual'], 1, comma=True), str(c_data['trips'])
            ]):
                self._set_cell(t9.cell(idx, c_i), v, size_pt=10)
            if c_data['is_rotation_dup'] and c_data['rotation_parent_idx'] is not None and (c_data['rotation_parent_idx'] + 1 == idx - 1):
                self._set_cell(t9.cell(c_data['rotation_parent_idx'] + 1, 2).merge(t9.cell(idx, 2)), self.crop_results[c_data['rotation_parent_idx']]['sum_area_str'], size_pt=10)
        self._set_cell(t9.cell(t9_rows - 1, 0).merge(t9.cell(t9_rows - 1, 1)), "總計", size_pt=10)
        for off, v in enumerate([t9s['total_area_str'], fmt_num(t9s['total_vol'], 1, comma=True), fmt_num(t9s['total_n_kg'], 1), fmt_num(t9s['total_bags'], 1), fmt_num(t9s['total_vol'], 1, comma=True), str(t9s['total_trips'])]):
            self._set_cell(t9.cell(t9_rows - 1, 2 + off), v, size_pt=10)
        self._lock_table_grid_and_widths(t9, [1277, 1277, 1277, 1277, 1277, 1277, 1277, 1154], tbl_ind_dxa=80)

        p_dt = doc.add_paragraph(); p_dt.paragraph_format.left_indent = Pt(36); p_dt.paragraph_format.space_before = Pt(10)
        self._format_run(p_dt.add_run("(2) 施灌深度計算"), size_pt=14)
        self._build_fraction_table(doc, "施灌深度(cm) = ", [(f"{st}(m", False), ("3", True), (") + 灌溉水(m", False), ("3", True), (")", False)], [("面積(公頃) × 10", False), ("4", True)], [(" × 10", False), ("2", True)], [2050, 3100, 900], 720)

        pt10 = doc.add_paragraph(); pt10.alignment = WD_ALIGN_PARAGRAPH.CENTER; pt10.paragraph_format.space_before = Pt(6)
        self._format_run(pt10.add_run(f"表{self.t_nums['depth']}  施灌深度計算總表"), size_pt=14, bold=True)
        t10 = doc.add_table(rows=1 + len(self.crop_results), cols=6); t10.style = 'Table Grid'; t10.autofit = False
        for c_i, h in enumerate(["作物", "最小面積(公頃)", "單次施灌(公噸)", "灌溉水混合比", f"{st}+灌溉水(公斤)", "施灌深度(公分)"]):
            self._set_cell(t10.cell(0, c_i), h, size_pt=10, shade_hex="D9D9D9")
        for idx, c_data in enumerate(self.crop_results, start=1):
            for c_i, v in enumerate([c_data['crop_name'], c_data['min_area_4dec_str'], c_data['min_single_vol_str'], "1：1", c_data['mix_total_vol_str'], c_data['depth_cm_str']]):
                self._set_cell(t10.cell(idx, c_i), v, size_pt=10)
        self._lock_table_grid_and_widths(t10, [1021, 1814, 1814, 1616, 2013, 1815], tbl_ind_dxa=80)

        pt11 = doc.add_paragraph(); pt11.alignment = WD_ALIGN_PARAGRAPH.CENTER; pt11.paragraph_format.space_before = Pt(10)
        self._format_run(pt11.add_run(f"表{self.t_nums['soil_depth']}  施灌深度計算總表"), size_pt=14, bold=True)
        t11 = doc.add_table(rows=13, cols=3); t11.style = 'Table Grid'; t11.autofit = False
        for c_i, h in enumerate(["土壤質地", "本案施灌地", "施灌深度"]): self._set_cell(t11.cell(0, c_i), h, size_pt=14)
        present_soils = set()
        for item in self.lands:
            sr = item['soil'].replace('黏', '粘').strip(); present_soils.add(sr)
            if sr in ('極細砂土', '細砂土', '粗砂土'): present_soils.add('砂土')
        for idx, s_name in enumerate(["砂土", "壤質砂土", "壤土", "砂質壤土", "坋質壤土", "粘質壤土", "砂質粘壤土", "坋質粘壤土", "坋土", "粘土", "坋質粘土", "砂質粘土"], start=1):
            self._set_cell(t11.cell(idx, 0), s_name, size_pt=14)
            self._set_cell(t11.cell(idx, 1), "●" if s_name in present_soils else "", size_pt=14)
        self._set_cell(t11.cell(1, 2).merge(t11.cell(2, 2)), "不超過3公分", size_pt=14)
        self._set_cell(t11.cell(3, 2).merge(t11.cell(9, 2)), "不超過5公分", size_pt=14)
        self._set_cell(t11.cell(10, 2).merge(t11.cell(12, 2)), "不超過7公分", size_pt=14)
        self._lock_table_grid_and_widths(t11, [3378, 3379, 3379], tbl_ind_dxa=80)
        p_n11 = doc.add_paragraph(); p_n11.paragraph_format.space_before = Pt(4)
        self._format_run(p_n11.add_run("備註: 依據前行政院農委會107年沼液沼渣農地肥分使用計畫審查作業參考指引"), size_pt=12)

        # (3) 施灌方式：一律以單車載重（預設 14 公噸）計算並完整書寫
        p_mt = doc.add_paragraph(); p_mt.paragraph_format.left_indent = Pt(36); p_mt.paragraph_format.space_before = Pt(8)
        self._format_run(p_mt.add_run("(3) 施灌方式"), size_pt=14)
        p_mb = doc.add_paragraph(); p_mb.paragraph_format.left_indent = Pt(54); p_mb.paragraph_format.first_line_indent = Pt(28); p_mb.paragraph_format.space_before = Pt(6)
        self._format_run(
            p_mb.add_run(
                f"本牧場施灌方式主要為槽車運載，考量牧場飼養作業、農地施灌時間，則以每日白天時段進行{st}施灌，"
                f"計算每年需用槽車運送至各農地車次估計約{t9s['total_trips']}車次，{self.freq_display_text}，"
                f"冬、夏兩季作物生情況略有差異，則依實際生長情形調整施灌頻率。"
            ),
            size_pt=14
        )

        self._build_page21_22_stop_and_monitor(doc)
        doc.save(output_docx)

    # ==================== 生成含動態計算公式之 Excel 檔案 ====================
    def generate_excel_calculator(self, output_xlsx):
        wb = openpyxl.Workbook()
        f_title = Font(name="微軟正黑體", size=13, bold=True, color="1F4E78")
        f_hdr   = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
        f_data  = Font(name="微軟正黑體", size=11)
        f_bold  = Font(name="微軟正黑體", size=11, bold=True)
        f_input = Font(name="微軟正黑體", size=11, bold=True, color="0000FF")

        fill_hdr   = PatternFill("solid", fgColor="2F5597")
        fill_sub   = PatternFill("solid", fgColor="D9E1F2")
        fill_input = PatternFill("solid", fgColor="FFF2CC")
        fill_total = PatternFill("solid", fgColor="EDEDED")

        thin = Side(border_style="thin", color="BFBFBF")
        bdr_all = Border(left=thin, right=thin, top=thin, bottom=thin)
        al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

        def style_cell(cell, font=f_data, fill=None, align=al_c, num_fmt=None):
            cell.font = font; cell.border = bdr_all; cell.alignment = align
            if fill: cell.fill = fill
            if num_fmt: cell.number_format = num_fmt

        cap_label = int(self.web_capacity) if float(self.web_capacity).is_integer() else self.web_capacity

        ws1 = wb.active; ws1.title = "檢測數據與參數"
        ws1["A1"] = f"{self.farm_full_name} - 檢測數據與計算參數 (黃底藍字可直接修改，後方分頁將自動重算)"
        ws1["A1"].font = f_title

        d = self.pdf_data
        t1_headers = ["項目", "pH", "水溫(℃)", "EC(µS/cm)", "TN總氮(mg/L)", "TP總磷(mg/L)", "Cu銅(mg/L)", "Zn鋅(mg/L)"]
        t1_vals    = [
            "檢測值", d['pH'], d['temp'], d['EC'], d['TN'],
            d['TP_str'] if d.get('TP_is_nd') else d['TP'],
            d['Cu_str'] if d.get('Cu_is_nd') else d['Cu'],
            d['Zn_str'] if d.get('Zn_is_nd') else d['Zn']
        ]
        for c_i, (h, v) in enumerate(zip(t1_headers, t1_vals), start=1):
            style_cell(ws1.cell(3, c_i, h), font=f_hdr, fill=fill_hdr)
            style_cell(ws1.cell(4, c_i, v), font=f_input if c_i > 1 else f_bold, fill=fill_input if c_i > 1 else fill_sub)

        ws1["A6"] = "槽車單趟載運量(公噸)"; style_cell(ws1["A6"], font=f_bold, fill=fill_sub)
        ws1["B6"] = self.web_capacity; style_cell(ws1["B6"], font=f_input, fill=fill_input)
        ws1["A7"] = "台肥黑旺特5號含氮係數(kg/包)"; style_cell(ws1["A7"], font=f_bold, fill=fill_sub)
        ws1["B7"] = 6.4; style_cell(ws1["B7"], font=f_input, fill=fill_input)
        ws1["A8"] = "每單位沼液混水量（1代表1:1）"; style_cell(ws1["A8"], font=f_bold, fill=fill_sub)
        ws1["B8"] = 1; style_cell(ws1["B8"], font=f_input, fill=fill_input)

        ws1["A9"] = "本案作物施灌參數設定 (修改需氮量或次數將連動所有表格)"
        ws1["A9"].font = f_title
        for c_i, h in enumerate(["作物別", "計算用需氮量(kg/公頃)", "年需氮制(1=年/0=期)", "基肥次數", "追肥次數", "每期總次數"], start=1):
            style_cell(ws1.cell(10, c_i, h), font=f_hdr, fill=fill_hdr)

        crop_param_row_map = {}
        for idx, c_data in enumerate(self.crop_results, start=11):
            cfg = c_data['cfg']
            crop_param_row_map[c_data['crop_name']] = idx
            style_cell(ws1.cell(idx, 1, c_data['crop_name']), font=f_bold)
            style_cell(ws1.cell(idx, 2, cfg['n_req']), font=f_input, fill=fill_input)
            style_cell(ws1.cell(idx, 3, 1 if cfg.get('n_req_is_annual') else 0), font=f_input, fill=fill_input)
            style_cell(ws1.cell(idx, 4, cfg['base_times']), font=f_input, fill=fill_input)
            style_cell(ws1.cell(idx, 5, cfg['top_times']), font=f_input, fill=fill_input)
            style_cell(ws1.cell(idx, 6, f"=D{idx}+E{idx}"), font=f_bold)

        ws2 = wb.create_sheet("施灌農地明細")
        ws2["A1"] = f"表{self.t_nums['land']}  施灌農地所有人、地號及明細"
        ws2["A1"].font = f_title
        for c_i, h in enumerate(["編號", "縣市", "鄉(鎮市區)", "地段", "地號", "面積(公頃)", "土地所有權人", "有無地下水井", "種植作物", "土壤質地", "座標與監測點"], start=1):
            style_cell(ws2.cell(3, c_i, h), font=f_hdr, fill=fill_hdr)

        land_row_map = {}
        for idx, item in enumerate(self.lands, start=4):
            land_row_map[item['id']] = idx
            for c_i, v in enumerate([item['id'], item['county'], item['town'], item['section'], item['land_no'],
                                     item['area'], item['owner'], item['well'], item['crop_raw'], item['soil'], item['coord']], start=1):
                style_cell(ws2.cell(idx, c_i, v), font=f_input if c_i == 6 else f_data, fill=fill_input if c_i == 6 else None, num_fmt="0.000000" if c_i == 6 else None)

        land_tot_row = 4 + len(self.lands)
        ws2.cell(land_tot_row, 1, "施灌面積合計")
        ws2.merge_cells(start_row=land_tot_row, start_column=1, end_row=land_tot_row, end_column=5)
        for c_i in range(1, 6): style_cell(ws2.cell(land_tot_row, c_i), font=f_bold, fill=fill_total)
        style_cell(ws2.cell(land_tot_row, 6, f"=SUM(F4:F{land_tot_row-1})"), font=f_bold, fill=fill_total, num_fmt="0.000000")
        for c_i in range(7, 12): style_cell(ws2.cell(land_tot_row, c_i, ""), fill=fill_total)

        ws3 = wb.create_sheet("各作物施灌計算")
        curr_r, crop_summary_refs = 1, {}
        c_hdrs = ["編號", "縣市", "鄉鎮", "地段(地號)", "施灌地面積(公頃)", "基肥(公噸)", "追肥(公噸)", "每次施灌量(公噸)", "次數/期", "期數/年", "每年總施灌量(公噸)", "每年可獲得氮肥量(公斤)", "減少肥料使用量(包)"]
        for c_data in self.crop_results:
            cname = c_data['crop_name']
            p_row = crop_param_row_map[cname]
            ws3.cell(curr_r, 1, f"表{c_data['table_num']}  {cname}施灌方式總表").font = f_title
            curr_r += 1
            for c_i, h in enumerate(c_hdrs, start=1): style_cell(ws3.cell(curr_r, c_i, h), font=f_hdr, fill=fill_hdr)
            curr_r += 1
            start_r = curr_r

            for r_data in c_data['rows']:
                l_row = land_row_map[r_data['id']]
                style_cell(ws3.cell(curr_r, 1, r_data['id']))
                style_cell(ws3.cell(curr_r, 2, f"='施灌農地明細'!B{l_row}"))
                style_cell(ws3.cell(curr_r, 3, f"='施灌農地明細'!C{l_row}"))
                style_cell(ws3.cell(curr_r, 4, f"='施灌農地明細'!D{l_row}&\"(\"&'施灌農地明細'!E{l_row}&\")\""))
                style_cell(ws3.cell(curr_r, 5, f"='施灌農地明細'!F{l_row}"), num_fmt="0.000000")
                style_cell(ws3.cell(curr_r, 9, f"='檢測數據與參數'!$F${p_row}"))
                style_cell(ws3.cell(curr_r, 10, r_data['periods']), font=f_input, fill=fill_input)
                f_base = f"=IF('檢測數據與參數'!$C${p_row}=1, ROUND((E{curr_r}*'檢測數據與參數'!$B${p_row}/J{curr_r})/('檢測數據與參數'!$E$4*0.001)/I{curr_r}, 1), ROUND((E{curr_r}*'檢測數據與參數'!$B${p_row})/('檢測數據與參數'!$E$4*0.001)/I{curr_r}, 1))"
                style_cell(ws3.cell(curr_r, 6, f"=ROUND(H{curr_r}*'檢測數據與參數'!$D${p_row},1)"), num_fmt="0.0")
                style_cell(ws3.cell(curr_r, 7, f"=ROUND(H{curr_r}*'檢測數據與參數'!$E${p_row}, 1)"), num_fmt="0.0")
                style_cell(ws3.cell(curr_r, 8, f_base), num_fmt="0.0")
                f_ann = f"=IF('檢測數據與參數'!$C${p_row}=1, ROUND((E{curr_r}*'檢測數據與參數'!$B${p_row})/('檢測數據與參數'!$E$4*0.001), 1), ROUND((E{curr_r}*'檢測數據與參數'!$B${p_row}*J{curr_r})/('檢測數據與參數'!$E$4*0.001), 1))"
                style_cell(ws3.cell(curr_r, 11, f_ann), num_fmt="0.0")
                style_cell(ws3.cell(curr_r, 12, f"=ROUND(K{curr_r}*'檢測數據與參數'!$E$4*0.001, 1)"), num_fmt="0.0")
                style_cell(ws3.cell(curr_r, 13, f"=ROUND(L{curr_r}/'檢測數據與參數'!$B$7, 1)"), num_fmt="0.0")
                curr_r += 1

            end_r = curr_r - 1
            ws3.cell(curr_r, 1, "總計")
            ws3.merge_cells(start_row=curr_r, start_column=1, end_row=curr_r, end_column=4)
            for c_i in range(1, 5): style_cell(ws3.cell(curr_r, c_i), font=f_bold, fill=fill_total)
            style_cell(ws3.cell(curr_r, 5, f"=SUM(E{start_r}:E{end_r})"), font=f_bold, fill=fill_total, num_fmt="0.000000")
            for c_i in (6, 7, 8, 11, 12, 13):
                col_let = get_column_letter(c_i)
                style_cell(ws3.cell(curr_r, c_i, f"=SUM({col_let}{start_r}:{col_let}{end_r})"), font=f_bold, fill=fill_total, num_fmt="0.0")
            style_cell(ws3.cell(curr_r, 9, "─"), font=f_bold, fill=fill_total)
            style_cell(ws3.cell(curr_r, 10, "─"), font=f_bold, fill=fill_total)
            crop_summary_refs[cname] = (start_r, end_r, curr_r)
            curr_r += 3

        ws4 = wb.create_sheet("總表與施灌深度")
        ws4["A1"] = f"表{self.t_nums['summary']}  各類作物施灌方式總表"
        ws4["A1"].font = f_title
        for c_i, h in enumerate(["編號", "施灌作物別", "總施灌面積(公頃)", "總施灌量(公噸)", "總獲得氮肥量(公斤)", "減少肥料使用量(包)", "槽車載運施灌量(公噸)", f"總載運車次({cap_label}噸/車次)"], start=1):
            style_cell(ws4.cell(3, c_i, h), font=f_hdr, fill=fill_hdr)

        r9_start = 4
        for idx, c_data in enumerate(self.crop_results):
            r = r9_start + idx
            _, _, tot_r = crop_summary_refs[c_data['crop_name']]
            style_cell(ws4.cell(r, 1, idx + 1))
            style_cell(ws4.cell(r, 2, c_data['crop_name']), font=f_bold)
            style_cell(ws4.cell(r, 3, "" if c_data['is_rotation_dup'] else f"='各作物施灌計算'!E{tot_r}"), num_fmt="0.000000")
            style_cell(ws4.cell(r, 4, f"='各作物施灌計算'!K{tot_r}"), num_fmt="#,##0.0")
            style_cell(ws4.cell(r, 5, f"='各作物施灌計算'!L{tot_r}"), num_fmt="#,##0.0")
            style_cell(ws4.cell(r, 6, f"='各作物施灌計算'!M{tot_r}"), num_fmt="#,##0.0")
            style_cell(ws4.cell(r, 7, f"=D{r}"), num_fmt="#,##0.0")
            style_cell(ws4.cell(r, 8, f"=ROUNDUP(G{r}/'檢測數據與參數'!$B$6, 0)"), num_fmt="0")

        r9_tot = r9_start + len(self.crop_results)
        ws4.cell(r9_tot, 1, "總計")
        ws4.merge_cells(start_row=r9_tot, start_column=1, end_row=r9_tot, end_column=2)
        style_cell(ws4.cell(r9_tot, 1), font=f_bold, fill=fill_total); style_cell(ws4.cell(r9_tot, 2), font=f_bold, fill=fill_total)
        style_cell(ws4.cell(r9_tot, 3, f"='施灌農地明細'!F{land_tot_row}"), font=f_bold, fill=fill_total, num_fmt="0.000000")
        for c_i, nf in [(4, "#,##0.0"), (5, "#,##0.0"), (6, "#,##0.0"), (7, "#,##0.0"), (8, "0")]:
            col_let = get_column_letter(c_i)
            style_cell(ws4.cell(r9_tot, c_i, f"=SUM({col_let}{r9_start}:{col_let}{r9_tot-1})"), font=f_bold, fill=fill_total, num_fmt=nf)

        k_r = r9_tot + 2
        ws4.cell(k_r, 1, "內文統計摘要 (自動連動公式)").font = f_title
        for off, (lbl, fml, nf) in enumerate([
            ("平均每公頃施灌量 (公噸/年)", f"=ROUND(D{r9_tot}/C{r9_tot}, 1)", "#,##0.0"),
            ("平均每公頃可提供氮肥量 (公斤)", f"=ROUND(E{r9_tot}/C{r9_tot}, 1)", "#,##0.0"),
            ("平均每週載運車次 (÷52週)", f"=ROUND(H{r9_tot}/52, 2)", "0.00"),
            ("平均每月載運車次 (÷12月)", f"=ROUND(H{r9_tot}/12, 2)", "0.00"),
            ("平均每日載運車次 (÷365天)", f"=ROUND(H{r9_tot}/365, 2)", "0.00"),
        ], start=1):
            style_cell(ws4.cell(k_r + off, 1, lbl), font=f_bold, fill=fill_sub)
            ws4.merge_cells(start_row=k_r + off, start_column=1, end_row=k_r + off, end_column=2)
            style_cell(ws4.cell(k_r + off, 2), font=f_bold, fill=fill_sub)
            style_cell(ws4.cell(k_r + off, 3, fml), font=f_bold, num_fmt=nf)

        d10_r = k_r + 7
        ws4.cell(d10_r, 1, f"表{self.t_nums['depth']}  施灌深度計算總表").font = f_title
        for c_i, h in enumerate(["作物", "最小面積(公頃)", "單次施灌(公噸)", "灌溉水混合比", f"{self.slurry_term}+灌溉水(公噸)", "施灌深度(公分)"], start=1):
            style_cell(ws4.cell(d10_r + 1, c_i, h), font=f_hdr, fill=fill_hdr)
        for idx, c_data in enumerate(self.crop_results):
            r = d10_r + 2 + idx
            sr, er, _ = crop_summary_refs[c_data['crop_name']]
            style_cell(ws4.cell(r, 1, c_data['crop_name']), font=f_bold)
            style_cell(ws4.cell(r, 2, f"=ROUND(MIN('各作物施灌計算'!E{sr}:E{er}), 4)"), num_fmt="0.0000")
            style_cell(ws4.cell(r, 3, f"=INDEX('各作物施灌計算'!H{sr}:H{er}, MATCH(MIN('各作物施灌計算'!E{sr}:E{er}), '各作物施灌計算'!E{sr}:E{er}, 0))"), num_fmt="0.0")
            style_cell(ws4.cell(r, 4, f"='檢測數據與參數'!$B$8"), num_fmt='"1："0.##')
            style_cell(ws4.cell(r, 5, f"=ROUND(C{r}*(1+D{r}), 1)"), num_fmt="0.0")
            style_cell(ws4.cell(r, 6, f"=ROUND((E{r}/(B{r}*10000))*100, 2)"), font=f_bold, num_fmt="0.00")

        for ws in wb.worksheets:
            for col in ws.columns:
                max_len = 0
                col_let = get_column_letter(col[0].column)
                for cell in col:
                    val = str(cell.value or "")
                    if val.startswith("="): max_len = max(max_len, 14)
                    else: max_len = max(max_len, sum(2 if ord(ch) > 127 else 1 for ch in val.split('\n')[0]))
                ws.column_dimensions[col_let].width = min(max(max_len + 4, 12), 32)

        from openpyxl.workbook.properties import CalcProperties
        wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
        cache = {w.title: {} for w in wb.worksheets}
        def put(w, r, c, v): cache[w.title][w.cell(r,c).coordinate] = v
        def val(w, r, c): return cache[w.title].get(w.cell(r,c).coordinate, w.cell(r,c).value)
        def rnd(v, n=1): return r_half_up(v, n)
        for pr in crop_param_row_map.values():
            put(ws1, pr, 6, val(ws1, pr, 4) + val(ws1, pr, 5))
        put(ws2, land_tot_row, 6, sum(float(val(ws2, r, 6)) for r in range(4, land_tot_row)))
        tn = float(d['TN']) * 0.001
        for cd in self.crop_results:
            name = cd['crop_name']; pr = crop_param_row_map[name]; sr, er, tr = crop_summary_refs[name]
            for r, rd in zip(range(sr, er+1), cd['rows']):
                lr = land_row_map[rd['id']]; a = float(val(ws2, lr, 6)); j = float(val(ws3, r, 10)); i = val(ws1, pr, 6)
                need = a * val(ws1, pr, 2); annual = val(ws1, pr, 3) == 1
                h = rnd(need / (j if annual else 1) / tn / i); k = rnd(need * (1 if annual else j) / tn); l = rnd(k * tn)
                for c, v in {2: val(ws2, lr, 2), 3: val(ws2, lr, 3), 4: str(val(ws2, lr, 4))+'('+str(val(ws2, lr, 5))+')', 5: a, 6: rnd(h*val(ws1, pr, 4)), 7: rnd(h*val(ws1, pr, 5)), 8: h, 9: i, 11: k, 12: l, 13: rnd(l/val(ws1, 7, 2))}.items():
                    put(ws3, r, c, v)
            for c in (5, 6, 7, 8, 11, 12, 13):
                put(ws3, tr, c, sum(val(ws3, r, c) for r in range(sr, er+1)))
        for idx, cd in enumerate(self.crop_results):
            r = r9_start + idx; sr, er, tr = crop_summary_refs[cd['crop_name']]
            if not cd['is_rotation_dup']: put(ws4, r, 3, val(ws3, tr, 5))
            for c, sc in ((4, 11), (5, 12), (6, 13), (7, 11)):
                put(ws4, r, c, val(ws3, tr, sc))
            put(ws4, r, 8, math.ceil(val(ws4, r, 7) / val(ws1, 6, 2)))
            rr = d10_r + 2 + idx; mr = min(range(sr, er+1), key=lambda x: val(ws3, x, 5))
            a = rnd(val(ws3, mr, 5), 4); h = val(ws3, mr, 8); mix = val(ws1, 8, 2); mixed = rnd(h * (1 + mix))
            for c, v in {2: a, 3: h, 4: mix, 5: mixed, 6: rnd(mixed/(a*10000)*100, 2)}.items():
                put(ws4, rr, c, v)
        put(ws4, r9_tot, 3, val(ws2, land_tot_row, 6))
        for c in range(4, 9):
            put(ws4, r9_tot, c, sum(val(ws4, r, c) for r in range(r9_start, r9_tot)))
        for off, v in enumerate([
            rnd(val(ws4, r9_tot, 4) / val(ws4, r9_tot, 3)),
            rnd(val(ws4, r9_tot, 5) / val(ws4, r9_tot, 3)),
            rnd(val(ws4, r9_tot, 8) / 52, 2),
            rnd(val(ws4, r9_tot, 8) / 12, 2),
            rnd(val(ws4, r9_tot, 8) / 365, 2),
        ], 1):
            put(ws4, k_r + off, 3, v)

        import zipfile as _zf, io as _io, xml.etree.ElementTree as ET
        raw = _io.BytesIO(); wb.save(raw); raw.seek(0)
        ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with _zf.ZipFile(raw) as zin, _zf.ZipFile(output_xlsx, 'w', _zf.ZIP_DEFLATED) as zout:
            for entry in zin.infolist():
                data = zin.read(entry.filename)
                for idx, w in enumerate(wb.worksheets, 1):
                    if entry.filename == f'xl/worksheets/sheet{idx}.xml':
                        root = ET.fromstring(data)
                        for cell in root.iter(ns+'c'):
                            if cell.find(ns+'f') is None: continue
                            v = cache[w.title][cell.attrib['r']]
                            node = cell.find(ns+'v')
                            if node is None: node = ET.SubElement(cell, ns+'v')
                            if isinstance(v, str): cell.set('t', 'str'); node.text = v
                            else: cell.set('t', 'n'); node.text = str(v)
                        data = ET.tostring(root, encoding='utf-8', xml_declaration=True)
                        break
                zout.writestr(entry, data)


def preview_transport_frequency(land_file, tn_val, calc_capacity, freq_ui, p4_1='非草食性動物（養豬／沼液）'):
    """即時試算總施灌量、總車次與每年/月/週/日頻率說明文字，供使用者即時預覽選擇。"""
    if not land_file:
        return "ℹ️ 上傳「農地資料 Excel」並輸入「總氮 TN」後，此處將即時試算載運車次與四種頻率說明。"
    try:
        tn = float(str(tn_val).replace(',', ''))
        if not math.isfinite(tn) or tn <= 0:
            return "ℹ️ 請輸入大於 0 的總氮 TN（mg/L），即可即時試算載運車次。"
    except Exception:
        return "ℹ️ 請輸入有效的總氮 TN（mg/L），即可即時試算載運車次。"

    try:
        cap = float(calc_capacity) if (calc_capacity is not None and str(calc_capacity).strip() != '') else 14.0
        if not math.isfinite(cap) or cap <= 0:
            cap = 14.0
    except Exception:
        cap = 14.0

    try:
        g = FertilizerPlanGenerator()
        g.web_capacity = cap
        g.animal_type = 'cow' if p4_1 == '草食性動物（養牛／沼液沼渣）' else 'pig'
        freq_map = {'每週（÷52週）': '1', '每月（÷12月）': '2', '每日（÷365天）': '3', '每年（總車次）': '4'}
        g.web_frequency = freq_map.get(freq_ui, '1')
        g.pdf_data = {'TN': tn, 'TN_str': str(tn)}
        if not g.load_excel_and_calculate(land_file):
            return "⚠️ 無法解析農地資料，請確認 Excel 欄位格式。"

        t9 = g.table9_summary
        trips = t9['total_trips']
        vol = fmt_num(t9['total_vol'], 1, comma=True)
        per_week, per_month, per_day = trips / 52.0, trips / 12.0, trips / 365.0
        def fmt_rng(v):
            lo, hi = math.floor(v), math.ceil(v)
            return f"{v:.2f}" if hi == 0 else (f"{lo}-{hi}" if lo != hi and lo > 0 else f"{v:.1f}")
        cap_lbl = int(cap) if float(cap).is_integer() else cap
        preview_sentence = (
            f"本牧場施灌方式主要為槽車運載，考量牧場飼養作業、農地施灌時間，則以每日白天時段進行{g.slurry_term}施灌，"
            f"計算每年需用槽車運送至各農地車次估計約{trips}車次，{g.freq_display_text}，"
            f"冬、夏兩季作物生情況略有差異，則依實際生長情形調整施灌頻率。"
        )
        return (
            f"📊 **即時試算結果**（以每車 **{cap_lbl} 公噸** 計算｜年總施灌量 **{vol} 公噸**｜年總車次 **{trips} 車次**）\n"
            f"- **每年**：每年約進行 {trips} 車次\n"
            f"- **每月**：平均每月約進行 {fmt_rng(per_month)} 車次（精算 {per_month:.2f} 車次/月）\n"
            f"- **每週**：平均每週約進行 {fmt_rng(per_week)} 車次（精算 {per_week:.2f} 車次/週）\n"
            f"- **每日**：平均每日約進行 {per_day:.2f} 車次\n\n"
            f"📝 **目前選擇將寫入 Word「(3) 施灌方式」之文字預覽：**\n> {preview_sentence}"
        )
    except Exception as exc:
        return f"⚠️ 試算失敗：{exc}"


def make_plan(land_file, test_file, settings, values):
    if not land_file: raise gr.Error('請上傳農地 Excel')
    g=FertilizerPlanGenerator()
    s={str(k):str(v).strip() if pd.notna(v) else '' for k,v in settings.values}
    for k in ['申請人','縣市','畜牧場','畜種','處理方式','檢測單位','採樣日期']:
        if not s.get(k): raise gr.Error('請填寫 '+k)
    g.applicant_name=s['申請人']; g.county=s['縣市']; g.farm_name_clean=s['畜牧場'].replace('畜牧場','').replace('牧場','').strip(); g.farm_full_name=g.farm_name_clean+'畜牧場'
    g.animal_type={'豬':'pig','牛':'cow'}[s['畜種']]; g.p4_opts['1']='1' if g.animal_type=='pig' else '2'
    g.p4_opts['3']={'厭氧發酵':'1','厭氧發酵後曝氣':'2'}[s['處理方式']]
    for k in ['2','2_days','4','4_other','5','6','7_total','8_1','8_2','8_3']:
        g.p4_opts[k]=s.get(k,'')
    g.p4_opts['7_choices']=[x.strip() for x in s.get('7_choices','').split(',') if x.strip() in ['1','2','3']]
    g.p4_opts['7_days']={k:s.get('7_days_'+k,'') for k in g.p4_opts['7_choices']}
    g.include_hist_table=s.get('歷史級距','否')=='是'
    g.transport_opt=s.get('輸送方式','3')
    for k in g.transport_vals: g.transport_vals[k]=s.get(k,'')
    cap_raw = s.get('計算載重(t)', '').strip()
    g.web_capacity = float(cap_raw) if cap_raw else 14.0
    g.web_frequency = s.get('載運頻率', '1')
    if not math.isfinite(g.web_capacity) or g.web_capacity <= 0: raise gr.Error('載重須大於零')
    def _parse_gw_bg(raw_gw):
        if raw_gw is None or str(raw_gw).strip() == '': return None
        num_v, is_nd, _ = parse_nd_value(raw_gw)
        if num_v is None: raise gr.Error('無法辨識地下水氨氮背景值：' + str(raw_gw))
        return 0.0 if is_nd else num_v
    g.gw_bg_up=_parse_gw_bg(s.get('上游氨氮'))
    g.gw_bg_down=_parse_gw_bg(s.get('下游氨氮'))
    v={str(k):x for k,x in values.values}
    if test_file:
        df=pd.read_excel(test_file,sheet_name=3)
        match=df[df.iloc[:,1].astype(str).str.contains(g.farm_name_clean,regex=False)]
        if len(match)!=1: raise gr.Error('檢測總表須有唯一場名配對；請改手動輸入或整理檔案')
        r=match.iloc[0]; ph=str(r.iloc[13]).split('/')
        v=dict(zip(['pH','temp','EC','TN','TP','Cu','Zn'],[ph[0],ph[1] if len(ph)>1 else None,r.iloc[14],r.iloc[18],r.iloc[19],r.iloc[20],r.iloc[21]]))
    nd_flags, str_map = {}, {}
    for k in ['pH','temp','EC','TN']:
        try: v[k]=float(str(v[k]).replace(',',''))
        except: raise gr.Error('缺少或無法辨識檢測值：'+k)
        if not math.isfinite(v[k]) or (k!='temp' and v[k]<0): raise gr.Error('無效檢測值：'+k)
    for k in ['TP','Cu','Zn']:
        num_v, is_nd, raw_s = parse_nd_value(v.get(k))
        if num_v is None or num_v < 0: raise gr.Error('缺少或無法辨識檢測值：'+k)
        v[k] = 0.0 if is_nd else num_v
        nd_flags[k+'_is_nd'] = is_nd
        str_map[k+'_str'] = raw_s if is_nd else str(v[k])
    if not 0<=v['pH']<=14 or v['TN']<=0: raise gr.Error('pH 或 TN 不合理')
    g.pdf_data={**v,**nd_flags,**{k+'_str':str(v[k]) for k in ['pH','EC','TN']},**str_map,'sample_date':g._parse_date_input(s['採樣日期']),'agency':s['檢測單位']}
    if not g.load_excel_and_calculate(land_file): raise gr.Error('農地資料計算失敗')
    folder=tempfile.mkdtemp(dir=OUTPUT_DIR); word=os.path.join(folder,'肥分計畫書.docx'); excel=os.path.join(folder,'肥分計算表.xlsx')
    g.generate_word(word); g.generate_excel_calculator(excel)
    return '生成完成，請核對原始計畫書假設及級距',word,excel,word


def make_plan_web(
    land_file, test_file,
    applicant, county, farm, sample_date, agency, include_hist,
    p4_1, p4_2, p4_2_days, p4_3, p4_4, p4_4_other, p4_5, p4_6,
    p4_7_total, p4_7_choices, p4_7_d1, p4_7_d2, p4_7_d3,
    p4_8_1, p4_8_2, p4_8_3,
    ph_in, temp_in, ec_in, tn_in, tp_in, cu_in, zn_in,
    transport_mode_ui, p_inch, p_hp, p_vol, t_cnt, t_max, t_tank, s_cnt, s_max, s_tank,
    calc_capacity, freq_ui, gw_up, gw_down
):
    if not land_file:
        raise gr.Error('請先上傳「農地資料 Excel (.xlsx)」')
    for lbl, val in [('申請人/採樣人', applicant), ('所在縣市', county), ('畜牧場名稱', farm), ('檢測單位', agency), ('採樣日期', sample_date)]:
        if not str(val or '').strip():
            raise gr.Error(f'請填寫必填欄位：{lbl}')

    g = FertilizerPlanGenerator()
    g.applicant_name = str(applicant).strip()
    g.county = str(county).strip()
    raw_farm = str(farm).strip()
    g.farm_name_clean = raw_farm.replace('畜牧場', '').replace('牧場', '').strip()
    g.farm_full_name = raw_farm if ('牧場' in raw_farm) else f"{g.farm_name_clean}畜牧場"

    map_1 = {'非草食性動物（養豬／沼液）': '1', '草食性動物（養牛／沼液沼渣）': '2'}
    map_2 = {'五天': '1', '十天': '2', '個別計畫審查結果核定': '3'}
    map_3 = {'經厭氧發酵後': '1', '經厭氧發酵後再經曝氣處理後': '2'}
    map_4 = {'紅泥沼氣收集袋': '1', '其他': '2'}
    map_5 = {'為申請之使用者所有': '1', '共同執行合約或出具同意書': '2'}
    map_6 = {'溝灌': '1', '漫灌': '2', '以灌溉水混合溝灌或漫灌': '3'}
    map_7 = {'厭氧發酵設施': '1', '其他貯存設施': '2', '曝氣處理設施': '3'}
    map_yn = {'是': '1', '否': '2'}
    map_83 = {'願意保留': '1', '無須保留': '2'}

    g.p4_opts['1'] = map_1.get(p4_1, '')
    g.animal_type = 'cow' if g.p4_opts['1'] == '2' else 'pig'
    g.p4_opts['2'] = map_2.get(p4_2, '')
    g.p4_opts['2_days'] = str(p4_2_days or '').strip()
    g.p4_opts['3'] = map_3.get(p4_3, '')
    g.p4_opts['4'] = map_4.get(p4_4, '')
    g.p4_opts['4_other'] = str(p4_4_other or '').strip()
    g.p4_opts['5'] = map_5.get(p4_5, '')
    g.p4_opts['6'] = map_6.get(p4_6, '')
    g.p4_opts['7_choices'] = [map_7[x] for x in (p4_7_choices or []) if x in map_7 and '不勾選' not in (p4_7_choices or [])]
    g.p4_opts['7_total'] = str(p4_7_total or '').strip() if g.p4_opts['7_choices'] else ''
    g.p4_opts['7_days'] = {k: str(v or '').strip() for k,v in zip(('1','2','3'),(p4_7_d1,p4_7_d2,p4_7_d3)) if k in g.p4_opts['7_choices']}
    g.p4_opts['8_1'] = map_yn.get(p4_8_1, '')
    g.p4_opts['8_2'] = map_yn.get(p4_8_2, '')
    g.p4_opts['8_3'] = map_83.get(p4_8_3, '')
    g.include_hist_table = bool(include_hist)

    t_map = {'管線': '1', '密閉式槽車': '2', '施灌車附載貯水桶': '3'}
    g.transport_opt = t_map.get(transport_mode_ui, '')
    g.transport_vals = {
        'p_inch': str(p_inch or '').strip(), 'p_hp': str(p_hp or '').strip(), 'p_vol': str(p_vol or '').strip(),
        't_cnt': str(t_cnt or '').strip(), 't_max': str(t_max or '').strip(), 't_tank': str(t_tank or '').strip(),
        's_cnt': str(s_cnt or '').strip(), 's_max': str(s_max or '').strip(), 's_tank': str(s_tank or '').strip(),
    }
    for prefix, mode in [('p_', '1'), ('t_', '2'), ('s_', '3')]:
        if g.transport_opt != mode:
            for key in g.transport_vals:
                if key.startswith(prefix): g.transport_vals[key] = ''

    # 若未填寫計算用單車載重，預設一律使用 14 公噸/車次
    if calc_capacity is not None and str(calc_capacity).strip() != '':
        g.web_capacity = float(calc_capacity)
        if not math.isfinite(g.web_capacity) or g.web_capacity <= 0:
            raise gr.Error('計算用單車載重須大於 0')
    else:
        g.web_capacity = 14.0

    freq_map = {'每週（÷52週）': '1', '每月（÷12月）': '2', '每日（÷365天）': '3', '每年（總車次）': '4'}
    g.web_frequency = freq_map.get(freq_ui, '1')
    def _parse_gw_val(raw_gw, label):
        if raw_gw is None or str(raw_gw).strip() == '':
            return None
        num_v, is_nd, _ = parse_nd_value(raw_gw)
        if num_v is None or num_v < 0:
            raise gr.Error(f'無法辨識{label}：{raw_gw}（請填數字或如 ND<0.024）')
        return 0.0 if is_nd else num_v

    g.gw_bg_up = _parse_gw_val(gw_up, '上游氨氮背景值')
    g.gw_bg_down = _parse_gw_val(gw_down, '下游氨氮背景值')

    v = {'pH': ph_in, 'temp': temp_in, 'EC': ec_in, 'TN': tn_in, 'TP': tp_in, 'Cu': cu_in, 'Zn': zn_in}
    raw_strs = {}
    if test_file:
        xls = pd.ExcelFile(test_file)
        if len(xls.sheet_names) < 4:
            raise gr.Error('檢測總表 Excel 分頁數不足 4 頁，無法讀取第 4 分頁')
        df_t = pd.read_excel(test_file, sheet_name=3, dtype=object)
        match = df_t[df_t.iloc[:, 1].astype(str).str.contains(g.farm_name_clean, regex=False, na=False)]
        if len(match) != 1:
            raise gr.Error(f'檢測總表第 4 分頁找不到唯一的「{g.farm_name_clean}」資料（找到 {len(match)} 筆），請改用手動輸入或檢查場名')
        r = match.iloc[0]
        ph_parts = str(r.iloc[13]).split('/')
        v = {
            'pH': parse_first_float(ph_parts[0], None),
            'temp': parse_first_float(ph_parts[1], None) if len(ph_parts) > 1 else None,
            'EC': r.iloc[14],
            'TN': r.iloc[18],
            'TP': r.iloc[19],
            'Cu': r.iloc[20],
            'Zn': r.iloc[21],
        }
        if g.gw_bg_up is None and len(r) > 23 and pd.notna(r.iloc[23]):
            num_u, is_nd_u, _ = parse_nd_value(r.iloc[23])
            if num_u is not None:
                g.gw_bg_up = 0.0 if is_nd_u else num_u
        if g.gw_bg_down is None and len(r) > 26 and pd.notna(r.iloc[26]):
            num_d, is_nd_d, _ = parse_nd_value(r.iloc[26])
            if num_d is not None:
                g.gw_bg_down = 0.0 if is_nd_d else num_d

    # pH、水溫、EC、TN 必須為有效數值
    for k in ['pH', 'temp', 'EC', 'TN']:
        if v[k] is None or str(v[k]).strip() == '' or (isinstance(v[k], float) and math.isnan(v[k])):
            raise gr.Error(f'缺少檢測數值：{k}（請手動填寫或上傳檢測總表）')
        try:
            v[k] = float(str(v[k]).replace(',', '').strip())
        except Exception:
            raise gr.Error(f'無法辨識檢測數值：{k}（目前值：{v[k]}；若該場有多筆斜線資料請擇一填寫）')
        if not math.isfinite(v[k]) or (k != 'temp' and v[k] < 0):
            raise gr.Error(f'無效的檢測數值：{k}')
    if not (0 <= v['pH'] <= 14) or v['TN'] <= 0:
        raise gr.Error('pH 須介於 0～14 且總氮 TN 須大於 0')

    # TP、Cu、Zn 支援純數字或 ND / <檢出限 原文（如 ND<0.023、<0.05、N.D.）
    nd_flags = {}
    for k in ['TP', 'Cu', 'Zn']:
        raw_val = v[k]
        if raw_val is None or str(raw_val).strip() == '' or (isinstance(raw_val, float) and math.isnan(raw_val)):
            raise gr.Error(f'缺少檢測數值：{k}（請手動填寫或上傳檢測總表；未檢出可填如 ND<0.023）')
        num_v, is_nd, raw_s = parse_nd_value(raw_val)
        if num_v is None or num_v < 0:
            raise gr.Error(f'無法辨識檢測數值：{k}（目前值：{raw_val}；請填數字或未檢出格式如 ND<0.023、<0.05）')
        if is_nd:
            v[k] = 0.0
            nd_flags[f'{k}_is_nd'] = True
            raw_strs[f'{k}_str'] = raw_s
        else:
            v[k] = num_v
            nd_flags[f'{k}_is_nd'] = False
            raw_strs[f'{k}_str'] = str(int(num_v)) if (k == 'TP' and float(num_v).is_integer() and '.' not in raw_s) else raw_s

    g.pdf_data = {
        **v,
        **nd_flags,
        'pH_str': f"{v['pH']:.2f}",
        'EC_str': f"{int(v['EC']):,}" if float(v['EC']).is_integer() else f"{v['EC']:,.1f}",
        'TN_str': f"{int(v['TN']):,}" if float(v['TN']).is_integer() else f"{v['TN']:,.1f}",
        'TP_str': raw_strs['TP_str'],
        'Cu_str': raw_strs['Cu_str'],
        'Zn_str': raw_strs['Zn_str'],
        'sample_date': g._parse_date_input(sample_date),
        'agency': str(agency).strip(),
    }

    if not g.load_excel_and_calculate(land_file):
        raise gr.Error('農地 Excel 讀取或計算失敗，請確認欄位格式是否正確')

    folder = tempfile.mkdtemp(dir=OUTPUT_DIR)
    word_path = os.path.join(folder, f"{g.farm_full_name}_施灌計畫書_完整版.docx")
    excel_path = os.path.join(folder, f"{g.farm_full_name}_施灌數據計算表.xlsx")
    g.generate_word(word_path)
    g.generate_excel_calculator(excel_path)

    t9 = g.table9_summary
    summary_msg = (
        f"✅ 生成完成！【{g.farm_full_name}】共 {len(g.lands)} 筆農地、{len(g.crop_results)} 種作物，"
        f"總面積 {t9['total_area_str']} 公頃，年總施灌量 {fmt_num(t9['total_vol'], 1, comma=True)} 公噸，"
        f"年總載運 {t9['total_trips']} 車次（{g.freq_display_text}）。"
    )
    return summary_msg, word_path, excel_path, word_path


ENV_CODES=['def identify_farm(doc):\n    import re\n    for p in doc.paragraphs:\n        m = re.fullmatch(r\'\\s*事\\s*業\\s*[：:]\\s*(.+?(?:畜牧場|牧場))\\s*\', p.text)\n        if m: return m.group(1).strip()\n    for p in doc.paragraphs:\n        m = re.fullmatch(r\'\\s*[-－]\\s*(.+?(?:畜牧場|牧場))\\s*\', p.text)\n        if m:\n            name = re.sub(r\'^(?:高雄|台南|臺南|雲林|屏東|嘉義|彰化|台中|臺中|桃園|新竹|苗栗|南投|宜蘭|花蓮|台東|臺東|台北|臺北|新北|基隆|澎湖|金門|連江)(?:縣|市)?\\s+\', \'\', m.group(1)).strip()\n            return name\n    raise ValueError(\'無法辨識畜牧場名稱\')\n\ntables = [\n    [[c.text.strip() for c in r.cells]\n     for r in t.rows]\n    for t in doc.tables\n]\n\ndef number(text):\n    s = str(text).strip().replace(",", "")\n    try:\n        return float(s)\n    except ValueError:\n        s_norm = s.replace("＜", "<").replace("≦", "<=").replace(" ", "")\n        if re.fullmatch(r"(?:N\.?D\.?|未檢出)(?:\(?<=?\d+(?:\.\d+)?\)?)?|<=?\d+(?:\.\d+)?", s_norm, re.I):\n            return 0.0\n        raise\n\n# 2. 辨識畜牧場名稱\nfarm = identify_farm(doc)\n\n# 3. 擷取沼液成分\nchem = next(\n    (t for t in tables\n     if any(r[0] == "檢測值" and len(r) == 7\n            for r in t)),\n    None\n)\n\nif chem is None:\n    raise ValueError("找不到沼液成分分析表")\n\nrow = next(r for r in chem if r[0] == "檢測值")\nunits = next(r for r in chem if r[0] == "單位")\n\nif units[3:] != ["mg/L"] * 4:\n    raise ValueError("濃度單位不符")\n\npH = float(re.match(r"\\d+(?:\\.\\d+)?", row[1]).group())\nEC = number(row[2])\nTN = number(row[3])\nTP = number(row[4])\nCu = number(row[5])\nZn = number(row[6])\n\n# 4. 擷取施灌面積及施灌量\ntotal_table = next(\n    (t for t in tables if "施灌作物別" in t[0]),\n    None\n)\n\nif total_table is None:\n    raise ValueError("找不到施灌方式總表")\n\ntotal = next(r for r in total_table if r[0] == "總計")\n\narea = number(total[2])\nannual_tons = number(total[3])\nreported_N = number(total[4])\n\nif area <= 0 or annual_tons <= 0:\n    raise ValueError("面積或施灌量不合理")\n\n# 假設沼液密度為1公噸/m³\ndensity = 1.0\nvolume = annual_tons / density\n\n# 5. 基本資料\nprint("\\n===== 畜牧場基本資料 =====")\nprint("畜牧場：", farm)\nprint("施灌面積：", area, "ha")\nprint("年度施灌量：", annual_tons, "公噸")\nprint("pH：", pH)\nprint("EC：", EC, "μS/cm")\n\n# 6. 肥分及污染物負荷\nconcentrations = {\n    "TN": TN,\n    "TP": TP,\n    "Cu": Cu,\n    "Zn": Zn\n}\n\nresults = []\n\nfor name, concentration in concentrations.items():\n    annual_load = concentration * volume / 1000\n\n    results.append({\n        "污染指標": name,\n        "濃度(mg/L)": concentration,\n        "年度輸入量(kg/year)": annual_load,\n        "單位面積負荷(kg/ha/year)": annual_load / area\n    })\n\nloads = pd.DataFrame(results)\n\nprint("\\n===== 肥分與污染負荷分析 =====")\ndisplay(loads.round(4))\n\n# 7. 計畫書氮肥量驗算\ncalculated_N = TN * volume / 1000\n\nprint("\\n===== 氮肥量驗算 =====")\nprint("原計畫書氮肥量：", reported_N)\nprint("重新計算氮肥量：", round(calculated_N, 4))\nprint("差異：", round(calculated_N-reported_N, 4))\n\nprint("\\nWord讀取及分析完成")\n', '\n\nimport pandas as pd\nimport numpy as np\nimport matplotlib.pyplot as plt\nfrom docx import Document\n\n\n# ==========================================\n# 環境工程進階分析\n# 直接沿用前面從Word取得的資料\n# 不需要再次上傳檔案\n# ==========================================\n\nprint("===== 環境工程進階分析 =====")\nprint("分析對象：", farm)\n\n# ==========================================\n# 1. 肥分質量負荷分析\n# ==========================================\n\nN_load = TN * volume / 1000\nP_load = TP * volume / 1000\nCu_load = Cu * volume / 1000\nZn_load = Zn * volume / 1000\n\nP2O5_load = P_load * 2.291\n\nprint("\\n【肥分質量負荷】")\nprint(f"年度氮輸入量：{N_load:.3f} kg/year")\nprint(f"年度磷輸入量：{P_load:.3f} kg/year")\nprint(f"年度磷肥當量：{P2O5_load:.3f} kg/year")\nprint(f"每公頃氮負荷：{N_load/area:.3f} kg/ha/year")\nprint(f"每公頃磷負荷：{P_load/area:.3f} kg/ha/year")\n\nprint("尚無獨立作物吸收量及其他肥料資料，")\nprint("因此不直接判定肥分過剩或不足。")\n\n# ==========================================\n# 2. 農地水力負荷分析\n# ==========================================\n\narea_m2 = area * 10000\n\nhydraulic_loading = volume / area_m2 * 1000\n\nprint("\\n【農地水力負荷分析】")\nprint(f"年度施灌體積：{volume:.2f} m³/year")\nprint(f"平均年度施灌水深：{hydraulic_loading:.2f} mm/year")\n\nprint("此數值為全場平均年度施灌水深，")\nprint("不包含降雨及其他灌溉用水。")\nprint("單次積水風險仍需土壤入滲率及施灌頻率。")\n\n# ==========================================\n# 3. 土壤重金屬長期累積模擬\n# ==========================================\n\n# 以下為情境假設，並非實測數據\nsoil_depth = 0.15       # 土壤混合深度 m\nsoil_density = 1300    # 土壤總體密度 kg/m³\nretention = 1.0        # 假設重金屬100%留存\n\nsoil_mass = area_m2 * soil_depth * soil_density\n\nyears = [0, 1, 5, 10, 15, 20]\n\nsimulation = []\n\nfor year in years:\n\n    Cu_increase = (\n        Cu_load * year * retention * 1e6\n        / soil_mass\n    )\n\n    Zn_increase = (\n        Zn_load * year * retention * 1e6\n        / soil_mass\n    )\n\n    simulation.append({\n        "施灌年數": year,\n        "累積銅輸入量(kg)": Cu_load * year,\n        "累積鋅輸入量(kg)": Zn_load * year,\n        "土壤銅增加量(mg/kg)": Cu_increase,\n        "土壤鋅增加量(mg/kg)": Zn_increase\n    })\n\nsimulation_df = pd.DataFrame(simulation)\n\nprint("\\n【土壤重金屬長期累積模擬】")\nprint("假設混合深度：15 cm")\nprint("假設土壤總體密度：1300 kg/m³")\nprint("假設重金屬留存率：100%")\nprint("假設每年施灌量及濃度固定")\n\ndisplay(simulation_df.round(4))\n\nplt.figure(figsize=(9, 5))\n\nplt.plot(\n    simulation_df["施灌年數"],\n    simulation_df["土壤銅增加量(mg/kg)"],\n    marker="o",\n    label="Cu"\n)\n\nplt.plot(\n    simulation_df["施灌年數"],\n    simulation_df["土壤鋅增加量(mg/kg)"],\n    marker="s",\n    label="Zn"\n)\n\nplt.xlabel("Years")\nplt.ylabel("Concentration increase (mg/kg)")\nplt.title("Soil Heavy Metal Accumulation Scenario")\nplt.legend()\nplt.grid(alpha=0.3)\nplt.tight_layout()\nplt.close()\n\n# ==========================================\n# 4. 土壤鹽化風險初步判讀\n# ==========================================\n\nEC_ds = EC / 1000\n\nprint("\\n【鹽化風險初步判讀】")\nprint(f"沼液導電度：{EC_ds:.3f} dS/m")\n\nif EC > 5908:\n    ec_level = "歷史級距高"\nelif EC > 4445:\n    ec_level = "歷史級距中偏高"\nelif EC >= 3400:\n    ec_level = "歷史級距中偏低"\nelse:\n    ec_level = "歷史級距低"\n\nprint("沼液導電度判讀：", ec_level)\n\nprint("建議追蹤土壤導電度及排水狀況。")\nprint("沼液EC不能直接視為土壤EC。")\nprint("歷史級距並非法規或鹽化風險標準。")\n\n# ==========================================\n# 5. 計畫書資料合理性檢查\n# ==========================================\n\nchecks = []\n\nif 0 <= pH <= 14:\n    checks.append(["pH", "數值範圍合理"])\nelse:\n    checks.append(["pH", "數值異常"])\n\nfor name, value in {\n    "EC": EC,\n    "TN": TN,\n    "TP": TP,\n    "Cu": Cu,\n    "Zn": Zn\n}.items():\n\n    if np.isfinite(value) and value >= 0:\n        checks.append([name, "基本數值檢查通過"])\n    else:\n        checks.append([name, "數值異常"])\n\nN_difference = N_load - reported_N\n\nif reported_N > 0:\n\n    N_error = abs(N_difference) / reported_N * 100\n\n    checks.append([\n        "氮肥量驗算",\n        f"相對差異 {N_error:.4f}%"\n    ])\n\nelse:\n    checks.append([\n        "氮肥量驗算",\n        "缺少有效比較基準"\n    ])\n\ncheck_df = pd.DataFrame(\n    checks,\n    columns=["檢查項目", "判讀結果"]\n)\n\nprint("\\n【資料合理性檢查】")\ndisplay(check_df)\n\n# ==========================================\n# 6. 地下水環境風險判讀\n# ==========================================\n\nprint("\\n【地下水環境風險】")\nprint("氮肥施灌後可能經硝化及淋洗進入地下水。")\nprint("目前未取得有效地下水監測濃度，")\nprint("因此無法判定實際污染程度或是否超標。")\n\n# ==========================================\n# 7. 綜合環境工程改善建議\n# ==========================================\n\nrecommendations = [\n    "依作物實際肥分需求調整施灌量。",\n    "將其他肥料投入量納入氮磷質量平衡。",\n    "定期追蹤農地土壤銅、鋅及導電度。",\n    "依土壤入滲及排水條件評估單次施灌量。",\n    "追蹤地下水氨氮及硝酸鹽氮濃度。",\n    "核對農地監測資料與適用停灌標準。"\n]\n\nprint("\\n【綜合改善建議】")\n\nfor i, item in enumerate(recommendations, 1):\n    print(f"{i}. {item}")\n\n# ==========================================\n', '\nimport os\nimport io\nfrom datetime import datetime\nimport pandas as pd\nimport numpy as np\nimport matplotlib.pyplot as plt\nfrom docx import Document\nfrom docx.shared import Inches, Pt, RGBColor\nfrom docx.enum.text import WD_ALIGN_PARAGRAPH\nfrom docx.oxml.ns import qn\n\n\n# ==========================================\n# 環境資料監測報告書自動生成系統\n# 沿用前面所有分析結果\n# 不需要重新上傳任何檔案\n# ==========================================\n\nrequired = [\n    "farm", "area", "annual_tons", "volume",\n    "pH", "EC", "TN", "TP", "Cu", "Zn",\n    "reported_N", "simulation_df", "check_df",\n    "soil_depth", "soil_density", "retention"\n]\n\nmissing = [v for v in required if v not in globals()]\n\nif missing:\n    raise RuntimeError(\n        "請先完成前面的分析區塊，缺少：" + ", ".join(missing)\n    )\n\nreport = Document()\n\n# ==========================================\n# 1. 報告書格式設定\n# ==========================================\n\nsection = report.sections[0]\n\nsection.top_margin = Inches(0.85)\nsection.bottom_margin = Inches(0.85)\nsection.left_margin = Inches(0.85)\nsection.right_margin = Inches(0.85)\n\nfor style_name in ["Normal", "Title", "Heading 1", "Heading 2"]:\n    style = report.styles[style_name]\n    style.font.name = "Microsoft JhengHei"\n    style.element.get_or_add_rPr().rFonts.set(\n        qn("w:eastAsia"), "Microsoft JhengHei"\n    )\n\nreport.styles["Normal"].font.size = Pt(11)\nreport.styles["Normal"].paragraph_format.space_after = Pt(8)\n\nreport.styles["Heading 1"].font.color.rgb = RGBColor.from_string("215C49")\nreport.styles["Heading 2"].font.color.rgb = RGBColor.from_string("215C49")\n\nheader = section.header.paragraphs[0]\nheader.text = f"{farm}｜環境資料監測報告書"\nheader.alignment = WD_ALIGN_PARAGRAPH.RIGHT\n\nfooter = section.footer.paragraphs[0]\nfooter.text = "沼液沼渣農地肥分利用暨環境工程分析系統"\nfooter.alignment = WD_ALIGN_PARAGRAPH.CENTER\n\n# ==========================================\n# 2. 共用表格與圖表函數\n# ==========================================\n\ndef add_table(headers, rows):\n\n    table = report.add_table(rows=1, cols=len(headers))\n    table.style = "Table Grid"\n\n    for i, h in enumerate(headers):\n        table.rows[0].cells[i].text = str(h)\n        for run in table.rows[0].cells[i].paragraphs[0].runs:\n            run.bold = True\n\n    for row in rows:\n        cells = table.add_row().cells\n        for i, value in enumerate(row):\n            cells[i].text = str(value)\n\n    report.add_paragraph("")\n    return table\n\n\ndef add_figure(fig, caption, explanation):\n\n    buffer = io.BytesIO()\n\n    fig.savefig(\n        buffer,\n        format="png",\n        dpi=220,\n        bbox_inches="tight"\n    )\n\n    buffer.seek(0)\n\n    report.add_picture(buffer, width=Inches(5.9))\n\n    report.paragraphs[-1].alignment = (\n        WD_ALIGN_PARAGRAPH.CENTER\n    )\n\n    p = report.add_paragraph(caption)\n    p.alignment = WD_ALIGN_PARAGRAPH.CENTER\n\n    for run in p.runs:\n        run.bold = True\n\n    report.add_paragraph("圖表說明：" + explanation)\n\n    plt.close(fig)\n    buffer.close()\n\n\n# ==========================================\n# 3. 基本數據計算\n# ==========================================\n\nN_load = TN * volume / 1000\nP_load = TP * volume / 1000\nCu_load = Cu * volume / 1000\nZn_load = Zn * volume / 1000\n\nP2O5_load = P_load * 2.291\n\nEC_ds = EC / 1000\n\nNP_ratio = TN / TP if TP > 0 else None\n\nhydraulic_loading = volume / (area * 10000) * 1000\n\nif EC > 5908:\n    ec_level = "高"\nelif EC > 4445:\n    ec_level = "中偏高"\nelif EC >= 3400:\n    ec_level = "中偏低"\nelse:\n    ec_level = "低"\n\nN_difference = N_load - reported_N\n\n# ==========================================\n# 4. 封面\n# ==========================================\n\nreport.add_paragraph("\\n\\n\\n")\n\ntitle = report.add_heading("環境資料監測報告書", 0)\ntitle.alignment = WD_ALIGN_PARAGRAPH.CENTER\n\nsubtitle = report.add_paragraph(\n    "沼液沼渣農地肥分利用暨環境工程分析"\n)\nsubtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER\n\nreport.add_paragraph("\\n")\n\nfor text in [\n    f"分析對象：{farm}",\n    "分析來源：畜牧場肥分使用計畫書",\n    f"報告生成日期：{datetime.now().strftime(\'%Y/%m/%d\')}",\n    "報告性質：計畫書資料分析及環境影響情境評估"\n]:\n    p = report.add_paragraph(text)\n    p.alignment = WD_ALIGN_PARAGRAPH.CENTER\n\nreport.add_page_break()\n\n# ==========================================\n# 第一章 環境分析摘要\n# ==========================================\n\nreport.add_heading("第一章\u3000環境分析摘要", level=1)\n\nreport.add_paragraph(\n    f"本報告以{farm}之肥分使用計畫書為分析基礎，"\n    "透過環境工程質量平衡、水質化學、污染負荷分析"\n    "及土壤重金屬累積模型，"\n    "評估沼液施灌可能造成之環境影響。"\n)\n\nadd_table(\n    ["分析項目", "分析結果"],\n    [\n        ["施灌面積", f"{area:.6f} ha"],\n        ["年度施灌量", f"{annual_tons:.2f} 公噸"],\n        ["年度總氮負荷", f"{N_load:.3f} kg/年"],\n        ["年度總磷負荷", f"{P_load:.3f} kg/年"],\n        ["年度銅負荷", f"{Cu_load:.4f} kg/年"],\n        ["年度鋅負荷", f"{Zn_load:.4f} kg/年"],\n        ["沼液導電度", f"{EC_ds:.3f} dS/m"],\n        ["平均年度施灌水深",\n         f"{hydraulic_loading:.2f} mm/年"]\n    ]\n)\n\nreport.add_paragraph(\n    "本報告所列污染負荷為計畫施灌條件下之估算值，"\n    "不等同實際環境監測濃度，"\n    "亦不直接代表污染超標。"\n)\n\n# ==========================================\n# 第二章 基本資料\n# ==========================================\n\nreport.add_heading("第二章\u3000畜牧場及農地基本資料", level=1)\n\nadd_table(\n    ["項目", "資料"],\n    [\n        ["畜牧場名稱", farm],\n        ["農地總面積", f"{area:.6f} ha"],\n        ["年度施灌重量", f"{annual_tons:.2f} 公噸"],\n        ["年度施灌體積", f"{volume:.2f} m³"],\n        ["體積換算密度", "1 公噸/m³（假設值）"]\n    ]\n)\n\n# ==========================================\n# 第三章 沼液成分\n# ==========================================\n\nreport.add_heading("第三章\u3000沼液成分及環境特性分析", level=1)\n\nadd_table(\n    ["檢測項目", "數值", "單位"],\n    [\n        ["pH", pH, "無因次"],\n        ["導電度 EC", EC, "μS/cm"],\n        ["總氮 TN", TN, "mg/L"],\n        ["總磷 TP", TP, "mg/L"],\n        ["銅 Cu", Cu, "mg/L"],\n        ["鋅 Zn", Zn, "mg/L"]\n    ]\n)\n\nif pH > 7:\n    ph_text = "鹼性"\nelif pH < 7:\n    ph_text = "酸性"\nelse:\n    ph_text = "中性"\n\nreport.add_heading("3.1 酸鹼特性", level=2)\n\nreport.add_paragraph(\n    f"本案沼液pH為{pH}，呈{ph_text}。"\n    "酸鹼值會影響氮的化學型態、"\n    "重金屬溶解度及土壤微生物反應。"\n    "僅依pH無法定量判斷氨揮發量。"\n)\n\nreport.add_heading("3.2 導電度分析", level=2)\n\nfig, ax = plt.subplots(figsize=(8, 3))\n\nax.axvspan(0, 3400, color="#A8D5BA", alpha=0.6)\nax.axvspan(3400, 4445, color="#D5E5A3", alpha=0.6)\nax.axvspan(4445, 5908, color="#F4CF83", alpha=0.6)\n\nupper = max(8000, EC * 1.15)\n\nax.axvspan(5908, upper, color="#E9A095", alpha=0.6)\n\nax.axvline(\n    EC,\n    color="#263238",\n    linewidth=3,\n    label=f"Sample EC = {EC:.0f}"\n)\n\nax.set_xlim(0, upper)\nax.set_yticks([])\nax.set_xlabel("Electrical conductivity (uS/cm)")\nax.set_title("Digestate EC Historical Range")\nax.legend()\n\nadd_figure(\n    fig,\n    "圖3-1\u3000沼液導電度歷史級距比較",\n    f"本案導電度為{EC:.0f} μS/cm，"\n    f"相當於{EC_ds:.3f} dS/m，"\n    f"位於歷史資料的{ec_level}級距。"\n    "級距沿用前述計畫書分析設定，"\n    "並非法規標準或土壤鹽化風險分級。"\n)\n\n# ==========================================\n# 第四章 肥分負荷\n# ==========================================\n\nreport.add_heading("第四章\u3000氮磷肥分負荷分析", level=1)\n\nreport.add_paragraph(\n    "計算原理：污染物質量負荷＝濃度×施灌體積÷1000。"\n    "濃度單位為mg/L，體積單位為m³，"\n    "計算結果為kg。"\n)\n\nadd_table(\n    ["項目", "年度負荷(kg/年)", "面積負荷(kg/ha/年)"],\n    [\n        ["總氮", f"{N_load:.3f}", f"{N_load/area:.3f}"],\n        ["總磷", f"{P_load:.3f}", f"{P_load/area:.3f}"],\n        ["磷肥當量P2O5",\n         f"{P2O5_load:.3f}", f"{P2O5_load/area:.3f}"]\n    ]\n)\n\nfig, ax = plt.subplots(figsize=(7, 4))\n\nbars = ax.bar(\n    ["TN", "TP"],\n    [N_load, P_load],\n    color=["#438B76", "#E8AD55"]\n)\n\nax.bar_label(bars, fmt="%.2f", padding=3)\nax.set_ylabel("Annual loading (kg/year)")\nax.set_title("Annual Nutrient Loading")\nax.set_ylim(0, max(N_load, P_load, 1) * 1.2)\n\nadd_figure(\n    fig,\n    "圖4-1\u3000年度氮磷肥分負荷",\n    f"年度總氮及總磷輸入量分別為"\n    f"{N_load:.2f}及{P_load:.2f} kg。"\n    "氮與磷均為植物生長所需營養元素，"\n    "但超過作物需求的部分可能經淋洗或地表逕流"\n    "進入周圍水體。"\n)\n\nfig, ax = plt.subplots(figsize=(7, 4))\n\nbars = ax.bar(\n    ["TN", "TP"],\n    [N_load/area, P_load/area],\n    color=["#438B76", "#E8AD55"]\n)\n\nax.bar_label(bars, fmt="%.2f", padding=3)\nax.set_ylabel("Loading (kg/ha/year)")\nax.set_title("Nutrient Loading per Hectare")\nax.set_ylim(0, max(N_load/area, P_load/area, 1) * 1.2)\n\nadd_figure(\n    fig,\n    "圖4-2\u3000單位面積氮磷肥分負荷",\n    "將年度肥分輸入量除以施灌面積，"\n    "可供後續與各作物肥分需求進行比較。"\n    "目前尚缺完整作物吸收量及其他肥料投入資料，"\n    "因此不能直接判定肥分過剩或不足。"\n)\n\nif NP_ratio is not None:\n    report.add_paragraph(\n        f"沼液氮磷質量比為{NP_ratio:.2f}。"\n        "此比值反映氮磷組成比例，"\n        "仍需搭配作物需求判斷肥分適用性。"\n    )\n\n# ==========================================\n# 第五章 重金屬污染負荷\n# ==========================================\n\nreport.add_heading("第五章\u3000重金屬污染負荷分析", level=1)\n\nadd_table(\n    ["項目", "年度負荷(kg/年)", "面積負荷(kg/ha/年)"],\n    [\n        ["銅", f"{Cu_load:.4f}", f"{Cu_load/area:.4f}"],\n        ["鋅", f"{Zn_load:.4f}", f"{Zn_load/area:.4f}"]\n    ]\n)\n\nfig, ax = plt.subplots(figsize=(7, 4))\n\nbars = ax.bar(\n    ["Cu", "Zn"],\n    [Cu_load, Zn_load],\n    color=["#B87333", "#8294A5"]\n)\n\nax.bar_label(bars, fmt="%.4f", padding=3)\nax.set_ylabel("Annual loading (kg/year)")\nax.set_title("Annual Heavy Metal Loading")\nax.set_ylim(0, max(Cu_load, Zn_load, 0.01) * 1.25)\n\nadd_figure(\n    fig,\n    "圖5-1\u3000年度重金屬污染負荷",\n    f"年度銅輸入量為{Cu_load:.4f} kg，"\n    f"鋅輸入量為{Zn_load:.4f} kg。"\n    "銅、鋅可能透過土壤吸附及沉澱作用留存在農地。"\n    "年度輸入量不等於實際土壤累積量。"\n)\n\n# ==========================================\n# 第六章 水力負荷\n# ==========================================\n\nreport.add_heading("第六章\u3000農地水力負荷分析", level=1)\n\nreport.add_paragraph(\n    "計算原理：平均年度施灌水深(mm)＝"\n    "年度施灌體積(m³)÷農地面積(m²)×1000。"\n)\n\nadd_table(\n    ["項目", "計算結果"],\n    [\n        ["年度施灌體積", f"{volume:.2f} m³"],\n        ["農地面積", f"{area*10000:.2f} m²"],\n        ["平均年度施灌水深",\n         f"{hydraulic_loading:.2f} mm"]\n    ]\n)\n\nreport.add_paragraph(\n    f"本案平均年度施灌水深為"\n    f"{hydraulic_loading:.2f} mm。"\n    "此數值僅反映沼液施灌量，"\n    "未納入降雨及其他灌溉用水。"\n    "積水、逕流及地下水補注風險仍需搭配"\n    "土壤入滲率、排水條件及單次施灌量評估。"\n)\n\n# ==========================================\n# 第七章 重金屬長期累積模擬\n# ==========================================\n\nreport.add_heading(\n    "第七章\u3000土壤重金屬長期累積模擬", level=1\n)\n\nreport.add_paragraph(\n    "本章採用污染物質量平衡模型，"\n    "估算固定施灌條件下的土壤重金屬濃度增加量。"\n)\n\nadd_table(\n    ["模型參數", "設定值"],\n    [\n        ["土壤混合深度", f"{soil_depth*100:.1f} cm"],\n        ["土壤總體密度", f"{soil_density} kg/m³"],\n        ["重金屬留存率", f"{retention*100:.1f}%"],\n        ["年度施灌量", "固定"],\n        ["沼液重金屬濃度", "固定"]\n    ]\n)\n\nreport.add_paragraph(\n    "計算公式：土壤濃度增加量(mg/kg)＝"\n    "年度重金屬負荷(kg)×施灌年數×留存率"\n    "×1,000,000÷土壤質量(kg)。"\n)\n\nadd_table(\n    ["年數", "銅增加量(mg/kg)", "鋅增加量(mg/kg)"],\n    [\n        [\n            int(row["施灌年數"]),\n            f\'{row["土壤銅增加量(mg/kg)"]:.4f}\',\n            f\'{row["土壤鋅增加量(mg/kg)"]:.4f}\'\n        ]\n        for _, row in simulation_df.iterrows()\n    ]\n)\n\nfig, ax = plt.subplots(figsize=(8, 5))\n\nax.plot(\n    simulation_df["施灌年數"],\n    simulation_df["土壤銅增加量(mg/kg)"],\n    marker="o",\n    color="#B87333",\n    label="Cu"\n)\n\nax.plot(\n    simulation_df["施灌年數"],\n    simulation_df["土壤鋅增加量(mg/kg)"],\n    marker="s",\n    color="#4685BC",\n    label="Zn"\n)\n\nax.set_xlabel("Years")\nax.set_ylabel("Concentration increase (mg/kg)")\nax.set_title("Soil Heavy Metal Accumulation Scenario")\nax.legend()\nax.grid(alpha=0.25)\n\nlast = simulation_df.iloc[-1]\n\nadd_figure(\n    fig,\n    "圖7-1\u3000土壤重金屬長期累積情境模擬",\n    f\'在設定條件下，施灌{int(last["施灌年數"])}年後，\'\n    f\'銅濃度增加量約為\'\n    f\'{last["土壤銅增加量(mg/kg)"]:.4f} mg/kg，\'\n    f\'鋅濃度增加量約為\'\n    f\'{last["土壤鋅增加量(mg/kg)"]:.4f} mg/kg。\'\n    "此結果假設均勻混合，且土壤參數並非實測值。"\n    "不代表實際土壤濃度或污染預測。"\n)\n\n# ==========================================\n# 第八章 環境風險\n# ==========================================\n\nreport.add_heading("第八章\u3000環境風險判讀", level=1)\n\nreport.add_heading("8.1 土壤鹽化風險", level=2)\n\nreport.add_paragraph(\n    f"沼液導電度為{EC_ds:.3f} dS/m，"\n    f"歷史資料級距為{ec_level}。"\n    "長期施灌可能造成可溶性鹽類輸入。"\n    "實際土壤鹽化程度仍取決於土壤背景值、"\n    "降雨、排水、蒸發及作物耐鹽性。"\n)\n\nreport.add_heading("8.2 地下水污染風險", level=2)\n\nreport.add_paragraph(\n    "沼液中的含氮物質可能經礦化及硝化作用，"\n    "形成具有移動性的硝酸鹽氮，"\n    "並透過土壤淋洗進入地下水。"\n    "目前分析未取得有效地下水監測數據，"\n    "因此無法判定實際污染程度。"\n)\n\nadd_table(\n    ["環境項目", "目前判讀", "後續所需資料"],\n    [\n        ["土壤重金屬", "已估算輸入量及累積增量",\n         "土壤背景濃度及實測參數"],\n        ["土壤鹽化", "已完成沼液EC初步判讀",\n         "土壤EC、排水及作物耐鹽性"],\n\n\n    ]\n)\n\n# ==========================================\n# 第九章 資料合理性\n# ==========================================\n\nreport.add_heading("第九章\u3000資料合理性及數據驗算", level=1)\n\nadd_table(\n    list(check_df.columns),\n    check_df.astype(str).values.tolist()\n)\n\nadd_table(\n    ["氮肥量驗算項目", "結果"],\n    [\n        ["原計畫書氮肥量", f"{reported_N:.4f} kg"],\n        ["重新計算氮肥量", f"{N_load:.4f} kg"],\n        ["兩者差異", f"{N_difference:.4f} kg"]\n    ]\n)\n\nfig, ax = plt.subplots(figsize=(7, 4))\n\nbars = ax.bar(\n    ["Reported", "Calculated"],\n    [reported_N, N_load],\n    color=["#8294A5", "#438B76"]\n)\n\nax.bar_label(bars, fmt="%.3f", padding=3)\nax.set_ylabel("Nitrogen loading (kg/year)")\nax.set_title("Nitrogen Loading Verification")\nax.set_ylim(0, max(reported_N, N_load, 1) * 1.2)\n\nadd_figure(\n    fig,\n    "圖9-1\u3000計畫書氮肥量交叉驗算",\n    f"計畫書所列氮肥量與重新計算結果"\n    f"相差{N_difference:.4f} kg。"\n    "差異可能來自數值四捨五入、"\n    "密度假設或計算基準不同，"\n    "需確認兩者使用相同定義後才能判定正確性。"\n)\n\n# ==========================================\n# 第十章 改善建議\n# ==========================================\n\nreport.add_heading(\n    "第十章\u3000綜合環境工程改善建議", level=1\n)\n\nrecommendations = [\n    "依不同作物肥分需求檢討氮磷投入量。",\n    "將其他有機肥及化學肥料納入肥分質量平衡。",\n    "定期監測農地土壤銅、鋅及導電度。",\n    "追蹤地下水氨氮與硝酸鹽氮濃度。",\n    "依土壤入滲能力及排水條件調整單次施灌量。",\n    "建立長期環境監測資料庫。",\n    "定期檢視施灌量與沼液成分變化。",\n    "依主管機關適用規定核對監測及停灌標準。"\n]\n\nfor item in recommendations:\n    report.add_paragraph(item, style="List Bullet")\n\n# ==========================================\n# 第十一章 分析方法及限制\n# ==========================================\n\nreport.add_heading("第十一章\u3000分析方法、假設及限制", level=1)\n\nlimitations = [\n    "資料來源為使用者上傳之肥分使用計畫書。",\n    "沼液密度暫定為1公噸/m³。",\n    "土壤深度、總體密度及留存率為模擬假設。",\n    "重金屬模型未完整考慮移除、淋洗及空間差異。",\n    "歷史導電度級距並非法定污染標準。",\n    "尚未取得有效土壤及地下水實測監測數據。",\n    "本報告不能取代正式環境監測或法規符合性證明。",\n    "尚未建立完整作物肥分盈餘及最佳施灌量模型。"\n]\n\nfor item in limitations:\n    report.add_paragraph(item, style="List Bullet")\n\n# ==========================================\n# 生成及下載完整報告書\n# ==========================================\n\noutput_name = os.path.join(report_dir, "環境資料監測報告書.docx")\n\nreport.save(output_name)\n\nprint("=" * 50)\nprint("環境資料監測報告書生成完成！")\nprint("檔案名稱：", output_name)\nprint("報告包含11個章節、6張圖表及相關數據表格")\nprint("=" * 50)\n\n# files.download(output_name)\n']
def environment_report(file_path):
    if not file_path: raise gr.Error('請上傳或沿用計畫書')
    ns={'doc':Document(file_path),'report_dir':tempfile.mkdtemp(dir=OUTPUT_DIR),'display':lambda *a:None,'pd':pd,'np':np,'re':re,'io':io,'plt':plt,'Document':Document}
    for code in ENV_CODES: exec(code,ns)
    return '分析完成',ns['loads'],ns['output_name']

def environment_full_data(file_path):
    ns={'doc':Document(file_path),'display':lambda *a:None,'pd':pd,'np':np,'re':re,'io':io,'plt':plt,'Document':Document}
    for code in ENV_CODES[:2]: exec(code,ns)
    return ns

D=dict(globals())
exec("def identify_farm(doc):\n    import re\n    for p in doc.paragraphs:\n        m = re.fullmatch(r'\\s*事\\s*業\\s*[：:]\\s*(.+?(?:畜牧場|牧場))\\s*', p.text)\n        if m: return m.group(1).strip()\n    for p in doc.paragraphs:\n        m = re.fullmatch(r'\\s*[-－]\\s*(.+?(?:畜牧場|牧場))\\s*', p.text)\n        if m:\n            name = re.sub(r'^(?:高雄|台南|臺南|雲林|屏東|嘉義|彰化|台中|臺中|桃園|新竹|苗栗|南投|宜蘭|花蓮|台東|臺東|台北|臺北|新北|基隆|澎湖|金門|連江)(?:縣|市)?\\s+', '', m.group(1)).strip()\n            return name\n    raise ValueError('無法辨識畜牧場名稱')\n\n# ==========================================\n# 第二部分：上傳及解析肥分計畫書\n# ==========================================\n\nimport re\nimport math\nimport io\nimport pandas as pd\nimport matplotlib.pyplot as plt\n\n\ndisplay = lambda *a, **kw: None; clear_output = lambda *a, **kw: None\nfrom docx import Document\n\n\n\n\n\n# ==========================================\n# 1. 數值轉換函數\n# ==========================================\n\ndef num(s):\n    s = str(s).replace(',', '').strip()\n\n    if not re.fullmatch(r'\\d+(?:\\.\\d+)?', s):\n        raise ValueError('無法辨識數值：' + s)\n\n    return float(s)\n\n\n# ==========================================\n# 2. Word 計畫書解析函數\n# ==========================================\n\ndef parse(doc):\n\n    tables = [\n        [[c.text.strip() for c in r.cells]\n         for r in t.rows]\n        for t in doc.tables\n    ]\n\n    text = '\\n'.join(p.text for p in doc.paragraphs)\n\n    farm = identify_farm(doc)\n\n    chem = {}\n    lands = {}\n    crops = []\n    detail = []\n    ranges = []\n    limits = {}\n\n    for t in tables:\n\n        # 擷取沼液檢測數值\n        for i, r in enumerate(t):\n\n            if (\n                r[0] == '檢測值'\n                and i >= 2\n                and 'TN' in ' '.join(t[i-2])\n            ):\n\n                for key, val in zip(\n                    ['pH', 'EC', 'TN', 'TP', 'Cu', 'Zn'],\n                    r[1:]\n                ):\n\n                    try:\n                        chem[key] = num(val.split('(')[0])\n\n                    except ValueError:\n                        chem[key] = None\n\n        h = ' '.join(t[0])\n\n        # 擷取各筆農地資料\n        if '地號' in h and '質地' in h:\n\n            for r in t[1:]:\n\n                if r[0].startswith('施灌面積'):\n                    continue\n\n                lands[r[0]] = {\n                    '地號': r[4],\n                    '面積': num(r[5]),\n                    '作物': r[8],\n                    '土壤': r[9],\n                    '縣市': r[1]\n                }\n\n        # 擷取各類作物施灌總量\n        if '施灌作物別' in h and '總施灌量' in h:\n\n            for r in t[1:]:\n\n                if r[0] == '總計':\n                    continue\n\n                crops.append((\n                    r[1],\n                    num(r[2]),\n                    num(r[3])\n                ))\n\n        # 擷取各作物施灌明細\n        if '每年總' in h and '次數' in h:\n            detail.append(t[2:-1])\n\n        # 擷取表二歷史數值級距\n        if (\n            '氫離子' in h\n            and any('0-25%' in r[0] for r in t)\n        ):\n            ranges = t\n\n        # 擷取土壤質地及參考施灌深度\n        if t[0] == ['土壤質地', '本案施灌地', '施灌深度']:\n\n            for r in t[1:]:\n\n                m = re.search(\n                    r'(\\d+(?:\\.\\d+)?)公分',\n                    r[2]\n                )\n\n                if m:\n                    limits[r[0]] = float(m.group(1)) * 10\n\n\n    # ==========================================\n    # 3. 資料完整性檢查\n    # ==========================================\n\n    if not lands or not crops or len(crops) != len(detail):\n\n        raise ValueError(\n            '農地表、作物總表或施灌明細表格式不符，'\n            '請核對原始 Word 計畫書。'\n        )\n\n\n    # ==========================================\n    # 4. 整合各筆農地與作物資料\n    # ==========================================\n\n    rows = []\n\n    for (crop, a, v), rs in zip(crops, detail):\n\n        for r in rs:\n\n            if r[0] not in lands:\n\n                raise ValueError(\n                    '農地編號無法配對：' + r[0]\n                )\n\n            l = lands[r[0]]\n\n            if (\n                abs(num(r[4]) - l['面積']) > 0.00001\n                or crop not in l['作物']\n            ):\n\n                print(\n                    '警告：作物或面積配對不一致',\n                    r[0], crop, r[4], l\n                )\n\n            rows.append({\n                'ID': r[0],\n                'crop': crop,\n                'area': l['面積'],\n                'soil': l['土壤'],\n                'land': l['地號'],\n                'tons': num(r[10]),\n                'period': int(num(r[9])),\n                'events': int(num(r[8]))\n            })\n\n    df = pd.DataFrame(rows)\n\n    # 驗算施灌明細與總表\n    if abs(df.tons.sum() - sum(c[2] for c in crops)) > 1:\n\n        raise ValueError(\n            '明細與總表施灌量不一致'\n        )\n\n    return farm, chem, lands, df, ranges, limits, crops\n\n\n# ==========================================\n# 5. 使用者上傳肥分計畫書\n# ==========================================\n\nprint('請上傳第一部分生成的肥分計畫書（.docx）')\n\n# ==========================================\n# 網頁版肥分計畫書讀取函數\n# ==========================================\n\ndef load_plan(file_path):\n\n    global farm, chem, lands\n    global base, ranges, limits, crops\n    global source, original_chem, chem_records\n\n    if file_path is None:\n        raise ValueError('請先上傳肥分計畫書')\n\n    source = os.path.basename(file_path)\n\n    doc = Document(file_path)\n\n    (\n        farm,\n        chem,\n        lands,\n        base,\n        ranges,\n        limits,\n        crops\n    ) = parse(doc)\n\n    original_chem = chem.copy()\n\n    chem_records = pd.DataFrame([\n        {\n            '檢測紀錄': '原始肥分計畫書',\n            **original_chem\n        }\n    ])\n\n    return farm, chem, lands, base\n\n\nprint('肥分計畫書讀取模組已載入')",D)
exec("# ==========================================\n# 第三部分：網頁參數設定\n# ==========================================\n\nweb_scenario = None\nweb_config = None\n\nCHEM_KEYS = ['pH', 'EC', 'TN', 'TP', 'Cu', 'Zn']\n\n# ==========================================\n# 1. 建立初始農地設定表\n# ==========================================\n\ndef prepare_web_land():\n\n    df = base.copy().reset_index(drop=True)\n\n    df['row_id'] = np.arange(1, len(df) + 1)\n\n    df['base_events'] = 0\n    df['top_events'] = df['events']\n    df['mix'] = 1.0\n\n    df['depth_limit'] = (\n        df['soil'].map(limits).fillna(0)\n    )\n\n    return df[[\n        'row_id',\n        'ID',\n        'crop',\n        'area',\n        'land',\n        'soil',\n        'tons',\n        'period',\n        'events',\n        'base_events',\n        'top_events',\n        'mix',\n        'depth_limit'\n    ]]\n\n\n# ==========================================\n# 2. 建立土壤監測設定表\n# ==========================================\n\ndef prepare_web_soil():\n\n    records = []\n\n    for land_id in lands:\n\n        records.append({\n            'ID': land_id,\n            'point': '',\n            'date': '',\n            'limit_source': '',\n            'Cu': np.nan,\n            'Zn': np.nan,\n            'EC': np.nan,\n            'Cu_limit': np.nan,\n            'Zn_limit': np.nan,\n            'EC_limit': np.nan\n        })\n\n    return pd.DataFrame(records)\n\n\n# ==========================================\n# 3. 處理選填數值\n# ==========================================\n\ndef optional_value(value):\n\n    if value is None:\n        return None\n\n    if str(value).strip() == '':\n        return None\n\n    if pd.isna(value):\n        return None\n\n    value = float(value)\n\n    if not np.isfinite(value) or value < 0:\n        raise ValueError('數值必須為有限非負數')\n\n    return value\n\n\n# ==========================================\n# 4. 儲存網頁參數\n# ==========================================\n\ndef save_web_settings(\n    land_df,\n    soil_df,\n    county,\n    animal,\n    treatment,\n    density,\n    ph,\n    ec,\n    tn,\n    tp,\n    cu,\n    zn,\n    supply_mode,\n    daily_wastewater,\n    annual_wastewater,\n    operation_days,\n    available_ratio,\n    storage_capacity,\n    initial_storage,\n    truck_capacity,\n    truck_count,\n    work_days,\n    transport_period,\n    transport_mode,\n    show_ranges\n):\n\n    global web_scenario, web_config\n\n    df = pd.DataFrame(land_df).copy()\n\n    numeric_columns = [\n        'area',\n        'tons',\n        'period',\n        'events',\n        'base_events',\n        'mix',\n        'depth_limit'\n    ]\n\n    for col in numeric_columns:\n\n        df[col] = pd.to_numeric(\n            df[col],\n            errors='raise'\n        )\n\n        if not np.isfinite(df[col]).all():\n            raise ValueError(f'{col} 存在無效數值')\n\n    if (df['area'] <= 0).any():\n        raise ValueError('農地面積必須大於零')\n\n    if (df['tons'] < 0).any():\n        raise ValueError('施灌量不可為負數')\n\n    for col in ['period', 'events']:\n\n        if (df[col] < 1).any():\n            raise ValueError(f'{col} 必須大於零')\n\n        if (df[col] % 1 != 0).any():\n            raise ValueError(f'{col} 必須為整數')\n\n    if (\n        (df['base_events'] < 0).any()\n        or (df['base_events'] % 1 != 0).any()\n        or (df['base_events'] > df['events']).any()\n    ):\n        raise ValueError('基肥次數設定錯誤')\n\n    if (\n        (df['mix'] < 0).any()\n        or (df['depth_limit'] < 0).any()\n    ):\n        raise ValueError('混水比例及深度不可為負數')\n\n    df['top_events'] = (\n        df['events'] - df['base_events']\n    )\n\n    # 核對農地明細身分及面積\n\n    original = prepare_web_land()\n\n    if len(df) != len(original):\n        raise ValueError('不可任意新增或刪除農地明細')\n\n    for col in ['row_id', 'ID', 'crop', 'land']:\n\n        if (\n            df[col].astype(str).tolist()\n            != original[col].astype(str).tolist()\n        ):\n            raise ValueError(f'不可修改原始欄位：{col}')\n\n    if not np.allclose(\n        df['area'],\n        original['area']\n    ):\n        raise ValueError('不可修改原始農地面積')\n\n    chemistry = dict(zip(\n        CHEM_KEYS,\n        [\n            optional_value(ph),\n            optional_value(ec),\n            optional_value(tn),\n            optional_value(tp),\n            optional_value(cu),\n            optional_value(zn)\n        ]\n    ))\n\n    if chemistry['pH'] is not None:\n\n        if not 0 <= chemistry['pH'] <= 14:\n            raise ValueError('pH 必須介於0至14')\n\n    if density <= 0 or (transport_mode != '不進行車輛載運分析' and (truck_capacity is None or truck_capacity <= 0)):\n        raise ValueError('密度及載重必須大於零')\n\n    if not 0 <= available_ratio <= 100:\n        raise ValueError('可供施灌比例必須介於0至100%')\n\n    for value, name, maximum in [\n        (operation_days, '運作天數', 366),\n        *(([(work_days, '載運作業天數', 366), (truck_count, '車輛數量', None)]) if transport_mode != '不進行車輛載運分析' else [])\n    ]:\n\n        if value is None or value < 1 or value % 1 != 0:\n            raise ValueError(f'{name}必須為正整數')\n\n        if maximum and value > maximum:\n            raise ValueError(f'{name}超過合理範圍')\n\n    daily = optional_value(daily_wastewater)\n    annual = optional_value(annual_wastewater)\n\n    if supply_mode == '每日廢水產生量':\n\n        annual = (\n            daily * operation_days\n            if daily is not None else None\n        )\n\n    elif supply_mode == '尚無資料':\n\n        annual = None\n        daily = None\n\n    else:\n\n        daily = None\n\n    soil_df = pd.DataFrame(soil_df).copy()\n\n    if soil_df['ID'].astype(str).tolist() != (\n        prepare_web_soil()['ID'].astype(str).tolist()\n    ):\n        raise ValueError('土壤監測農地編號不一致')\n\n    for col in [\n        'Cu', 'Zn', 'EC',\n        'Cu_limit', 'Zn_limit', 'EC_limit'\n    ]:\n\n        soil_df[col] = soil_df[col].apply(\n            lambda x: optional_value(x)\n        )\n\n    web_scenario = df\n\n    web_config = {\n        'county': county,\n        'animal': animal,\n        'treatment': treatment,\n\n        'description':\n            f'本場畜牧種類為{animal}，'\n            f'處理方式為{treatment}。',\n\n        'density': float(density),\n\n        'chemistry': chemistry,\n        'chemistry_record': '網頁輸入檢測值',\n\n        'supply_mode': supply_mode,\n        'daily_wastewater': daily,\n        'annual_wastewater': annual,\n        'operation_days': int(operation_days),\n        'available_ratio': float(available_ratio),\n\n        'storage_capacity':\n            optional_value(storage_capacity),\n\n        'initial_storage':\n            optional_value(initial_storage),\n\n        'truck_capacity': float(truck_capacity) if transport_mode != '不進行車輛載運分析' else None,\n        'truck_count': int(truck_count) if transport_mode != '不進行車輛載運分析' else None,\n        'work_days': int(work_days) if transport_mode != '不進行車輛載運分析' else None,\n\n        'transport_period': transport_period,\n        'transport_mode': transport_mode,\n\n        'soil_monitoring': soil_df,\n        'show_ranges': show_ranges\n    }\n\n    return '參數儲存成功'\n\n\n# ==========================================\n# 5. 提供第四部分使用的設定函數\n# ==========================================\n\ndef get_settings():\n\n    if web_scenario is None or web_config is None:\n\n        raise ValueError('請先完成網頁參數設定')\n\n    return (\n        web_scenario.copy(deep=True),\n        copy.deepcopy(web_config)\n    )\n\n\nprint('網頁參數設定模組已載入')", D)
exec('import pandas as pd\nimport numpy as np\nimport matplotlib.pyplot as plt\nimport matplotlib.font_manager as fm\nimport math\nimport os\n\ndisplay = lambda *a, **kw: None; clear_output = lambda *a, **kw: None\n\n\n\n# ==========================================\n# 1. 中文圖表設定\n# ==========================================\n\nfont_path = (\n    \'/usr/share/fonts/opentype/noto/\'\n    \'NotoSansCJK-Regular.ttc\'\n)\n\nif os.path.exists(font_path):\n\n    fm.fontManager.addfont(font_path)\n\n    plt.rcParams[\'font.family\'] = (\n        fm.FontProperties(\n            fname=font_path\n        ).get_name()\n    )\n\nplt.rcParams[\'axes.unicode_minus\'] = False\nplt.rcParams[\'figure.dpi\'] = 120\n\nGREEN = \'#438B76\'\nBLUE = \'#6486AF\'\nORANGE = \'#D99A56\'\nRED = \'#C65D57\'\nGRAY = \'#A8ADB3\'\n\nresults = {}\n\n\n# ==========================================\n# 2. 共用數值處理函數\n# ==========================================\n\ndef safe_divide(a, b):\n\n    if pd.isna(a) or pd.isna(b) or b <= 0:\n        return np.nan\n\n    return a / b\n\n\ndef safe_sum(series):\n\n    # 任何一筆缺值時，不將缺值當成0\n\n    if series.isna().any():\n        return np.nan\n\n    return series.sum()\n\n\ndef fmt(value, digits=2):\n\n    if pd.isna(value):\n        return \'資料不足\'\n\n    return f\'{value:,.{digits}f}\'\n\n\ndef percentage_change(old, new):\n\n    if pd.isna(old) or pd.isna(new) or old == 0:\n        return np.nan\n\n    return (new - old) / old * 100\n\n\n# ==========================================\n# 3. 原始方案資料整理\n# ==========================================\n\ndef prepare_original():\n\n    original = base.copy().reset_index(drop=True)\n\n    original[\'row_id\'] = (\n        np.arange(len(original)) + 1\n    )\n\n    # 原始混水比例暫採1：1\n    original[\'mix\'] = 1.0\n\n    # 原始基肥次數尚未確認\n    original[\'base_events\'] = np.nan\n    original[\'top_events\'] = np.nan\n\n    original[\'depth_limit\'] = (\n        original[\'soil\']\n        .map(limits)\n        .fillna(0)\n    )\n\n    return original\n\n\n# ==========================================\n# 4. 施灌過程與水力負荷計算\n# ==========================================\n\ndef calculate_irrigation(\n    df,\n    config,\n    chemistry\n):\n\n    df = df.copy()\n\n    density_value = config[\'density\']\n\n    if density_value <= 0:\n        raise ValueError(\'沼液密度必須大於0\')\n\n    required = [\n        \'area\', \'tons\',\n        \'period\', \'events\',\n        \'mix\', \'depth_limit\'\n    ]\n\n    for column in required:\n\n        df[column] = pd.to_numeric(\n            df[column],\n            errors=\'raise\'\n        )\n\n        if not np.isfinite(df[column]).all():\n\n            raise ValueError(\n                f\'{column}包含無效數值\'\n            )\n\n    if (df[\'area\'] <= 0).any():\n        raise ValueError(\'農地面積必須大於0\')\n\n    if (df[\'tons\'] < 0).any():\n        raise ValueError(\'施灌量不可為負值\')\n\n    if (\n        (df[\'period\'] <= 0).any()\n        or (df[\'events\'] <= 0).any()\n    ):\n\n        raise ValueError(\n            \'期數及施灌次數必須大於0\'\n        )\n\n    # 面積換算\n\n    df[\'area_m2\'] = (\n        df[\'area\'] * 10000\n    )\n\n    # 年度施灌次數\n\n    df[\'annual_events\'] = (\n        df[\'period\'] * df[\'events\']\n    )\n\n    # 沼液重量換算體積\n\n    df[\'volume\'] = (\n        df[\'tons\'] / density_value\n    )\n\n    # 每期施灌量\n\n    df[\'period_volume\'] = (\n        df[\'volume\'] / df[\'period\']\n    )\n\n    # 單次施灌量\n\n    df[\'event_volume\'] = (\n        df[\'volume\'] / df[\'annual_events\']\n    )\n\n    # 混水量\n\n    df[\'water_volume\'] = (\n        df[\'volume\'] * df[\'mix\']\n    )\n\n    # 混水後總體積\n\n    df[\'mixed_volume\'] = (\n        df[\'volume\'] + df[\'water_volume\']\n    )\n\n    # 單次混水後體積\n\n    df[\'event_mixed_volume\'] = (\n        df[\'mixed_volume\']\n        / df[\'annual_events\']\n    )\n\n    # 年度施灌深度\n\n    df[\'annual_depth\'] = (\n        df[\'mixed_volume\']\n        / df[\'area_m2\']\n        * 1000\n    )\n\n    # 單次施灌深度\n\n    df[\'event_depth\'] = (\n        df[\'event_mixed_volume\']\n        / df[\'area_m2\']\n        * 1000\n    )\n\n    # ======================================\n    # 基肥及追肥次數與施灌量\n    # ======================================\n\n    df[\'annual_base_events\'] = (\n        df[\'base_events\'] * df[\'period\']\n    )\n\n    df[\'annual_top_events\'] = (\n        df[\'top_events\'] * df[\'period\']\n    )\n\n    # 暫採每次施灌量平均分配\n\n    df[\'base_volume\'] = (\n        df[\'annual_base_events\']\n        * df[\'event_volume\']\n    )\n\n    df[\'top_volume\'] = (\n        df[\'annual_top_events\']\n        * df[\'event_volume\']\n    )\n\n    # ======================================\n    # 最低施灌次數\n    # ======================================\n\n    df[\'min_events\'] = np.nan\n\n    df[\'min_events_per_period\'] = np.nan\n\n    df[\'depth_status\'] = (\n        \'未設定深度上限\'\n    )\n\n    for i, row in df.iterrows():\n\n        limit = row[\'depth_limit\']\n\n        if limit <= 0:\n            continue\n\n        minimum = math.ceil(\n            row[\'annual_depth\'] / limit\n        )\n\n        minimum_per_period = math.ceil(\n            minimum / row[\'period\']\n        )\n\n        df.loc[i, \'min_events\'] = minimum\n\n        df.loc[i, \'min_events_per_period\'] = (\n            minimum_per_period\n        )\n\n        if row[\'event_depth\'] > limit + 1e-9:\n\n            df.loc[i, \'depth_status\'] = (\n                \'超過設定深度\'\n            )\n\n        else:\n\n            df.loc[i, \'depth_status\'] = (\n                \'符合設定深度\'\n            )\n\n    # ======================================\n    # 氮磷與重金屬質量負荷\n    # ======================================\n\n    for pollutant in [\n        \'TN\', \'TP\', \'Cu\', \'Zn\'\n    ]:\n\n        concentration = chemistry.get(\n            pollutant\n        )\n\n        if (\n            concentration is None\n            or pd.isna(concentration)\n        ):\n\n            df[f\'{pollutant}_load\'] = np.nan\n\n            df[f\'{pollutant}_area_load\'] = np.nan\n\n            df[f\'{pollutant}_event_load\'] = np.nan\n\n            continue\n\n        # mg/L × m³ ÷1000 = kg\n\n        df[f\'{pollutant}_load\'] = (\n\n            concentration\n            * df[\'volume\']\n            / 1000\n\n        )\n\n        df[f\'{pollutant}_area_load\'] = (\n\n            df[f\'{pollutant}_load\']\n            / df[\'area\']\n\n        )\n\n        df[f\'{pollutant}_event_load\'] = (\n\n            df[f\'{pollutant}_load\']\n            / df[\'annual_events\']\n\n        )\n\n    # 總磷換算五氧化二磷當量\n\n    df[\'P2O5_load\'] = (\n        df[\'TP_load\'] * 2.291\n    )\n\n    return df\n\n\n# ==========================================\n# 5. 各筆農地年度負荷加總\n# ==========================================\n\ndef summarize_land(df):\n\n    rows = []\n\n    for land_id, group in df.groupby(\n        \'ID\',\n        sort=False\n    ):\n\n        if land_id not in lands:\n\n            raise ValueError(\n                f\'找不到農地編號：{land_id}\'\n            )\n\n        # 同一農地可能有不同作物\n        # 面積不可重複加總\n\n        area = float(\n            lands[land_id][\'面積\']\n        )\n\n        if area <= 0:\n            raise ValueError(\'農地面積異常\')\n\n        row = {\n\n            \'ID\': land_id,\n\n            \'area\': area,\n\n            \'crop\': \'、\'.join(\n                group[\'crop\']\n                .astype(str)\n                .unique()\n            ),\n\n            \'tons\': group[\'tons\'].sum(),\n\n            \'volume\': group[\'volume\'].sum(),\n\n            \'mixed_volume\': (\n                group[\'mixed_volume\'].sum()\n            ),\n\n            \'annual_events\': (\n                group[\'annual_events\'].sum()\n            )\n\n        }\n\n        row[\'annual_depth\'] = (\n            row[\'mixed_volume\']\n            / (area * 10000)\n            * 1000\n        )\n\n        for pollutant in [\n            \'TN\', \'TP\', \'Cu\', \'Zn\'\n        ]:\n\n            load = safe_sum(\n                group[f\'{pollutant}_load\']\n            )\n\n            row[f\'{pollutant}_load\'] = load\n\n            row[f\'{pollutant}_area_load\'] = (\n                safe_divide(load, area)\n            )\n\n        rows.append(row)\n\n    return pd.DataFrame(rows)\n\n\n# ==========================================\n# 6. 廢水產生量與施灌供需平衡\n# ==========================================\n\ndef calculate_supply(df, config):\n\n    demand = df[\'volume\'].sum()\n\n    annual_wastewater = (\n        config[\'annual_wastewater\']\n    )\n\n    ratio = config[\'available_ratio\']\n\n    capacity = config[\'storage_capacity\']\n\n    opening = config[\'initial_storage\']\n\n    if annual_wastewater is None:\n\n        supply = np.nan\n        balance = np.nan\n        satisfaction = np.nan\n        shortage = np.nan\n        surplus = np.nan\n\n        status = \'缺少廢水產生量資料\'\n\n    else:\n\n        supply = (\n            annual_wastewater\n            * ratio / 100\n        )\n\n        balance = supply - demand\n\n        satisfaction = (\n            safe_divide(supply, demand)\n            * 100\n        )\n\n        shortage = max(\n            demand - supply,\n            0\n        )\n\n        surplus = max(\n            supply - demand,\n            0\n        )\n\n        if balance < -1e-9:\n\n            status = \'年度供應不足\'\n\n        elif balance > 1e-9:\n\n            status = \'年度供應有剩餘\'\n\n        else:\n\n            status = \'年度供需平衡\'\n\n    # ======================================\n    # 納入期初存量的年度平衡\n    # ======================================\n\n    if opening is not None and pd.notna(supply):\n\n        total_available = supply + opening\n\n        balance_with_stock = (\n            total_available - demand\n        )\n\n    else:\n\n        total_available = np.nan\n        balance_with_stock = np.nan\n\n    # 僅能計算年度理論期末差額\n    # 不能由年度總量判斷每日溢流\n\n    if pd.isna(balance_with_stock):\n\n        storage_status = (\n            \'資料不足，無法估算年度期末存量\'\n        )\n\n    elif balance_with_stock < 0:\n\n        storage_status = (\n            \'納入期初存量後仍有供應缺口\'\n        )\n\n    elif capacity is None:\n\n        storage_status = (\n            \'尚未提供貯存容量\'\n        )\n\n    elif balance_with_stock > capacity:\n\n        storage_status = (\n            \'理論期末剩餘量超過貯存容量，\'\n            \'須檢討其他合法去化途徑\'\n        )\n\n    else:\n\n        storage_status = (\n            \'年度期末差額未超過容量，\'\n            \'仍須以實際時程檢核貯存需求\'\n        )\n\n    supply_table = pd.DataFrame({\n\n        \'分析項目\': [\n\n            \'年度廢水產生量（m³）\',\n            \'可供施灌比例（%）\',\n            \'年度可供應沼液量（m³）\',\n            \'年度計畫施灌需求（m³）\',\n            \'年度供需差額（m³）\',\n            \'年度供應缺口（m³）\',\n            \'年度剩餘量（m³）\',\n            \'需求滿足率（%）\',\n            \'期初可用存量（m³）\',\n            \'含期初存量可供應量（m³）\',\n            \'含期初存量供需差額（m³）\',\n            \'貯存容量（m³）\',\n            \'年度供需判讀\',\n            \'貯存條件判讀\'\n\n        ],\n\n        \'結果\': [\n\n            annual_wastewater,\n            ratio,\n            supply,\n            demand,\n            balance,\n            shortage,\n            surplus,\n            satisfaction,\n            opening,\n            total_available,\n            balance_with_stock,\n            capacity,\n            status,\n            storage_status\n\n        ]\n\n    })\n\n    return {\n\n        \'table\': supply_table,\n\n        \'annual_wastewater\': annual_wastewater,\n\n        \'supply\': supply,\n\n        \'demand\': demand,\n\n        \'balance\': balance,\n\n        \'shortage\': shortage,\n\n        \'surplus\': surplus,\n\n        \'satisfaction\': satisfaction,\n\n        \'balance_with_stock\': balance_with_stock,\n\n        \'status\': status,\n\n        \'storage_status\': storage_status\n\n    }\n\n\n# ==========================================\n# 7. 土壤污染監測與施灌條件判讀\n# ==========================================\n\ndef analyze_soil(\n    land_summary,\n    config\n):\n\n    monitoring = (\n        config[\'soil_monitoring\']\n        .copy()\n    )\n\n    rows = []\n\n    for _, row in monitoring.iterrows():\n\n        for pollutant in [\n            \'Cu\', \'Zn\', \'EC\'\n        ]:\n\n            value = row[pollutant]\n\n            limit = row[\n                f\'{pollutant}_limit\'\n            ]\n\n            source_text = str(\n                row[\'limit_source\']\n            ).strip()\n\n            ratio = safe_divide(\n                value,\n                limit\n            )\n\n            if pd.isna(ratio):\n\n                status = \'監測值或門檻不足\'\n\n            elif not source_text:\n\n                status = (\n                    \'門檻來源或檢測方法待確認\'\n                )\n\n            elif ratio >= 1:\n\n                status = (\n                    \'達到或超過輸入門檻\'\n                )\n\n            elif ratio >= 0.8:\n\n                status = \'接近輸入門檻\'\n\n            else:\n\n                status = \'低於輸入門檻\'\n\n            rows.append({\n\n                \'ID\': row[\'ID\'],\n\n                \'監測點\': row[\'point\'],\n\n                \'監測日期\': row[\'date\'],\n\n                \'污染指標\': pollutant,\n\n                \'監測值\': value,\n\n                \'輸入門檻\': limit,\n\n                \'門檻比值\': ratio,\n\n                \'門檻使用率(%)\': (\n                    ratio * 100\n                ),\n\n                \'判讀結果\': status,\n\n                \'門檻來源及方法\': source_text\n\n            })\n\n    soil_table = pd.DataFrame(rows)\n\n    # ======================================\n    # 各筆農地綜合判讀\n    # ======================================\n\n    summary_rows = []\n\n    for _, land in land_summary.iterrows():\n\n        land_id = land[\'ID\']\n\n        selected = soil_table[\n            soil_table[\'ID\'] == land_id\n        ]\n\n        statuses = (\n            selected[\'判讀結果\'].tolist()\n        )\n\n        if \'達到或超過輸入門檻\' in statuses:\n\n            advice = (\n                \'優先確認適用門檻與監測結果，\'\n                \'檢討年度施灌量及是否須暫停施灌\'\n            )\n\n        elif \'接近輸入門檻\' in statuses:\n\n            advice = (\n                \'建議加強監測並檢討年度污染物負荷\'\n            )\n\n        elif (\n            \'監測值或門檻不足\' in statuses\n            or \'門檻來源或檢測方法待確認\' in statuses\n            or not statuses\n        ):\n\n            advice = (\n                \'資料不足，無法完成整體污染判讀\'\n            )\n\n        else:\n\n            advice = (\n                \'目前監測值低於輸入門檻，\'\n                \'仍須持續追蹤\'\n            )\n\n        summary_rows.append({\n\n            \'ID\': land_id,\n\n            \'年度施灌量(t)\': land[\'tons\'],\n\n            \'TN負荷(kg/ha/year)\': (\n                land[\'TN_area_load\']\n            ),\n\n            \'Cu負荷(kg/ha/year)\': (\n                land[\'Cu_area_load\']\n            ),\n\n            \'Zn負荷(kg/ha/year)\': (\n                land[\'Zn_area_load\']\n            ),\n\n            \'綜合判讀\': advice\n\n        })\n\n    soil_summary = pd.DataFrame(\n        summary_rows\n    )\n\n    return soil_table, soil_summary\n\n\n# ==========================================\n# 8. 車輛載運與物流計算\n# ==========================================\n\ndef calculate_transport(df, config):\n    if config["transport_mode"] == "不進行車輛載運分析":\n        return dict(transport=pd.DataFrame(), event_transport=pd.DataFrame(), transport_tons=None, annual_trips=None, separate_trips=None)\n\n    truck_capacity = config[\n        \'truck_capacity\'\n    ]\n\n    truck_count = config[\n        \'truck_count\'\n    ]\n\n    work_days = config[\n        \'work_days\'\n    ]\n\n    if config[\'transport_mode\'] == \'僅載運沼液\':\n\n        transport_tons = (\n            df[\'tons\'].sum()\n        )\n\n    else:\n\n        # 混水重量以水密度1公噸/m³估算\n\n        transport_tons = (\n\n            df[\'tons\'].sum()\n\n            + df[\'water_volume\'].sum()\n\n        )\n\n    annual_trips = math.ceil(\n\n        transport_tons\n        / truck_capacity\n\n    )\n\n    # 各筆農地與作物施灌明細分開載運\n    # 不考慮不同明細共用同一車次\n\n    if config[\'transport_mode\'] == \'僅載運沼液\':\n\n        event_tons = (\n\n            df[\'tons\']\n            / df[\'annual_events\']\n\n        )\n\n    else:\n\n        event_tons = (\n\n            df[\'tons\']\n            + df[\'water_volume\']\n\n        ) / df[\'annual_events\']\n\n    event_transport = df[[\n        \'ID\',\n        \'crop\',\n        \'annual_events\'\n    ]].copy()\n\n    event_transport[\'單次施灌載運量(t)\'] = (\n        event_tons\n    )\n\n    event_transport[\'每次最低載運趟數\'] = (\n        np.ceil(\n            event_tons / truck_capacity\n        ).astype(int)\n    )\n\n    event_transport[\'年度分次載運趟數\'] = (\n\n        event_transport[\'每次最低載運趟數\']\n\n        * event_transport[\'annual_events\']\n\n    )\n\n    separate_trips = int(\n\n        event_transport[\n            \'年度分次載運趟數\'\n        ].sum()\n\n    )\n\n    periods = [\n\n        (\'每作業日\', work_days),\n\n        (\'每曆週\', 52),\n\n        (\'每曆月\', 12),\n\n        (\'每年\', 1)\n\n    ]\n\n    rows = []\n\n    for period_name, divisor in periods:\n\n        rows.append({\n\n            \'載運期間\': period_name,\n\n            \'平均載運量(t)\': (\n                transport_tons / divisor\n            ),\n\n            \'理論最低平均趟數\': (\n                annual_trips / divisor\n            ),\n\n            \'分次載運平均趟數\': (\n                separate_trips / divisor\n            ),\n\n            \'平均每車趟數\': (\n                separate_trips\n                / divisor\n                / truck_count\n            )\n\n        })\n\n    transport = pd.DataFrame(rows)\n\n    return {\n\n        \'transport\': transport,\n\n        \'event_transport\': event_transport,\n\n        \'transport_tons\': transport_tons,\n\n        \'annual_trips\': annual_trips,\n\n        \'separate_trips\': separate_trips\n\n    }\n\n\n# ==========================================\n# 9. 原始與修改後方案比較\n# ==========================================\n\ndef compare_scenarios(\n    original,\n    modified,\n    original_land,\n    modified_land\n):\n\n    rows = []\n\n    metrics = [\n\n        (\n            \'年度施灌量（公噸）\',\n            original[\'tons\'].sum(),\n            modified[\'tons\'].sum()\n        ),\n\n        (\n            \'年度沼液體積（m³）\',\n            original[\'volume\'].sum(),\n            modified[\'volume\'].sum()\n        ),\n\n        (\n            \'年度混水後體積（m³）\',\n            original[\'mixed_volume\'].sum(),\n            modified[\'mixed_volume\'].sum()\n        ),\n\n        (\n            \'年度施灌明細次數合計\',\n            original[\'annual_events\'].sum(),\n            modified[\'annual_events\'].sum()\n        ),\n\n        (\n            \'最大單次施灌深度（mm）\',\n            original[\'event_depth\'].max(),\n            modified[\'event_depth\'].max()\n        ),\n\n        (\n            \'最大農地年度施灌深度（mm）\',\n            original_land[\'annual_depth\'].max(),\n            modified_land[\'annual_depth\'].max()\n        )\n\n    ]\n\n    for pollutant in [\n        \'TN\', \'TP\', \'Cu\', \'Zn\'\n    ]:\n\n        metrics.append((\n\n            f\'{pollutant}年度輸入量（kg）\',\n\n            safe_sum(\n                original[f\'{pollutant}_load\']\n            ),\n\n            safe_sum(\n                modified[f\'{pollutant}_load\']\n            )\n\n        ))\n\n    for name, old, new in metrics:\n\n        rows.append({\n\n            \'比較項目\': name,\n\n            \'原始方案\': old,\n\n            \'修改後方案\': new,\n\n            \'變化量\': new - old,\n\n            \'變化率(%)\': (\n                percentage_change(old, new)\n            )\n\n        })\n\n    return pd.DataFrame(rows)\n\n\n# ==========================================\n# 10. 沼液檢測值變化比較\n# ==========================================\n\ndef compare_chemistry(\n    original_values,\n    new_values\n):\n\n    rows = []\n\n    for key in [\n        \'pH\', \'EC\', \'TN\',\n        \'TP\', \'Cu\', \'Zn\'\n    ]:\n\n        old = original_values.get(key)\n\n        new = new_values.get(key)\n\n        old = (\n            np.nan if old is None else old\n        )\n\n        new = (\n            np.nan if new is None else new\n        )\n\n        rows.append({\n\n            \'檢測項目\': key,\n\n            \'原始檢測值\': old,\n\n            \'選用檢測值\': new,\n\n            \'變化量\': new - old,\n\n            # pH是對數尺度，不使用百分比變化\n\n            \'變化率(%)\': (\n\n                np.nan\n\n                if key == \'pH\'\n\n                else percentage_change(\n                    old,\n                    new\n                )\n\n            )\n\n        })\n\n    return pd.DataFrame(rows)\n\n\n# ==========================================\n# 11. 歷史水質極端值檢核\n# ==========================================\n\ndef analyze_outliers(config):\n\n    rows = []\n\n    for key in [\n        \'pH\', \'EC\', \'TN\',\n        \'TP\', \'Cu\', \'Zn\'\n    ]:\n\n        selected = (\n            config[\'chemistry\'].get(key)\n        )\n\n        if key not in chem_records.columns:\n\n            values = pd.Series(\n                dtype=float\n            )\n\n        else:\n\n            values = pd.to_numeric(\n\n                chem_records[key],\n\n                errors=\'coerce\'\n\n            ).dropna()\n\n        n = len(values)\n\n        q1 = np.nan\n        q3 = np.nan\n        lower = np.nan\n        upper = np.nan\n\n        # 8筆為本系統設定的最低探索性樣本數\n        # 非正式統計或法規要求\n\n        if selected is None:\n\n            status = \'缺少選用檢測值\'\n\n        elif n < 8:\n\n            status = (\n                \'歷史樣本不足，暫不判定極端值\'\n            )\n\n        else:\n\n            q1 = values.quantile(0.25)\n\n            q3 = values.quantile(0.75)\n\n            iqr = q3 - q1\n\n            lower = q1 - 1.5 * iqr\n\n            upper = q3 + 1.5 * iqr\n\n            if iqr == 0:\n\n                status = (\n                    \'歷史資料變異不足，須人工確認\'\n                )\n\n            elif selected < lower or selected > upper:\n\n                status = (\n                    \'統計極端值，建議複核\'\n                )\n\n            else:\n\n                status = (\n                    \'未超出IQR統計界線\'\n                )\n\n        rows.append({\n\n            \'檢測項目\': key,\n\n            \'選用檢測值\': selected,\n\n            \'參考樣本數\': n,\n\n            \'Q1\': q1,\n\n            \'Q3\': q3,\n\n            \'IQR下界\': lower,\n\n            \'IQR上界\': upper,\n\n            \'判讀結果\': status\n\n        })\n\n    return pd.DataFrame(rows)\n\n\n# ==========================================\n# 12. 計算結果自動檢核\n# ==========================================\n\ndef validate_results(\n    modified,\n    land_summary,\n    config,\n    supply_result,\n    transport_result\n):\n\n    checks = []\n\n    def add_check(\n        name,\n        passed,\n        detail\n    ):\n\n        checks.append({\n\n            \'檢核項目\': name,\n\n            \'結果\': (\n\n                \'通過\' if passed\n\n                else \'需確認\'\n\n            ),\n\n            \'說明\': detail\n\n        })\n\n    # 農地面積檢核\n\n    expected_area = sum(\n\n        float(x[\'面積\'])\n\n        for x in lands.values()\n\n    )\n\n    add_check(\n\n        \'農地面積加總\',\n\n        np.isclose(\n\n            land_summary[\'area\'].sum(),\n\n            expected_area\n\n        ),\n\n        \'同一農地面積僅計算一次\'\n\n    )\n\n    # 年度施灌量\n\n    add_check(\n\n        \'年度施灌量一致性\',\n\n        np.isclose(\n\n            modified[\'tons\'].sum(),\n\n            land_summary[\'tons\'].sum()\n\n        ),\n\n        \'農地作物明細與農地總表比較\'\n\n    )\n\n    # 沼液體積\n\n    add_check(\n\n        \'沼液重量與體積換算\',\n\n        np.allclose(\n\n            modified[\'volume\']\n            * config[\'density\'],\n\n            modified[\'tons\']\n\n        ),\n\n        \'體積×密度＝重量\'\n\n    )\n\n    # 單次施灌量\n\n    add_check(\n\n        \'單次施灌量\',\n\n        np.allclose(\n\n            modified[\'event_volume\']\n            * modified[\'annual_events\'],\n\n            modified[\'volume\']\n\n        ),\n\n        \'單次量×年度次數＝年度量\'\n\n    )\n\n    # 每期施灌量\n\n    add_check(\n\n        \'每期施灌量\',\n\n        np.allclose(\n\n            modified[\'period_volume\']\n            * modified[\'period\'],\n\n            modified[\'volume\']\n\n        ),\n\n        \'每期量×年度期數＝年度量\'\n\n    )\n\n    # 基肥追肥次數\n\n    add_check(\n\n        \'基肥及追肥次數\',\n\n        np.allclose(\n\n            modified[\'base_events\']\n            + modified[\'top_events\'],\n\n            modified[\'events\']\n\n        ),\n\n        \'基肥次數＋追肥次數＝施灌次數\'\n\n    )\n\n    # 基肥追肥分配量\n\n    add_check(\n\n        \'基肥及追肥施灌量\',\n\n        np.allclose(\n\n            modified[\'base_volume\']\n            + modified[\'top_volume\'],\n\n            modified[\'volume\']\n\n        ),\n\n        \'基肥量＋追肥量＝年度沼液量\'\n\n    )\n\n    # 混水量\n\n    add_check(\n\n        \'混水後體積\',\n\n        np.allclose(\n\n            modified[\'volume\']\n            + modified[\'water_volume\'],\n\n            modified[\'mixed_volume\']\n\n        ),\n\n        \'沼液體積＋水量＝混水後體積\'\n\n    )\n\n    # 施灌深度\n\n    add_check(\n\n        \'單次施灌深度\',\n\n        np.allclose(\n\n            modified[\'event_depth\']\n            * modified[\'area_m2\']\n            / 1000,\n\n            modified[\'event_mixed_volume\']\n\n        ),\n\n        \'深度×面積換算回體積\'\n\n    )\n\n    # 污染物質量平衡\n\n    for pollutant in [\n        \'TN\', \'TP\', \'Cu\', \'Zn\'\n    ]:\n\n        concentration = (\n\n            config[\'chemistry\'].get(\n                pollutant\n            )\n\n        )\n\n        if concentration is None:\n\n            checks.append({\n\n                \'檢核項目\': (\n                    f\'{pollutant}質量負荷\'\n                ),\n\n                \'結果\': \'資料不足\',\n\n                \'說明\': \'缺少沼液檢測濃度\'\n\n            })\n\n            continue\n\n        expected_load = (\n\n            concentration\n            * modified[\'volume\'].sum()\n            / 1000\n\n        )\n\n        actual_load = safe_sum(\n\n            modified[f\'{pollutant}_load\']\n\n        )\n\n        add_check(\n\n            f\'{pollutant}質量負荷\',\n\n            np.isclose(\n                expected_load,\n                actual_load\n            ),\n\n            \'濃度×年度體積÷1000\'\n\n        )\n\n    # 廢水供需\n\n    checks.append({\n\n        \'檢核項目\': \'廢水供需平衡\',\n\n        \'結果\': supply_result[\'status\'],\n\n        \'說明\': (\n            \'供應量與施灌需求量比較\'\n        )\n\n    })\n\n    # 施灌深度\n\n    exceed = int((\n\n        modified[\'depth_status\']\n        == \'超過設定深度\'\n\n    ).sum())\n\n    unknown = int((\n\n        modified[\'depth_status\']\n        == \'未設定深度上限\'\n\n    ).sum())\n\n    add_check(\n\n        \'單次施灌深度條件\',\n\n        exceed == 0 and unknown == 0,\n\n        f\'超過設定深度：{exceed}筆；\'\n        f\'未設定深度：{unknown}筆\'\n\n    )\n\n    if transport_result[\'annual_trips\'] is not None:\n        # 車輛載運\n\n        add_check(\n\n            \'年度理論載運趟數\',\n\n            transport_result[\'annual_trips\']\n            == math.ceil(\n\n                transport_result[\'transport_tons\']\n                / config[\'truck_capacity\']\n\n            ),\n\n            \'載運重量÷單車載重後無條件進位\'\n\n        )\n\n    return pd.DataFrame(checks)\n\n\n# ==========================================\n# 13. 自動生成工程改善建議\n# ==========================================\n\ndef generate_recommendations(\n    modified,\n    config,\n    supply_result,\n    soil_table,\n    soil_summary,\n    outlier_table,\n    transport_result\n):\n\n    advice = []\n\n    # 廢水供需\n\n    if supply_result[\'status\'] == \'年度供應不足\':\n\n        advice.append(\n\n            f"年度沼液供應缺口為"\n            f"{supply_result[\'shortage\']:,.2f} m³。"\n            "應依實際可供應量及作物肥分需求，"\n            "重新檢討施灌方案。"\n\n        )\n\n    elif supply_result[\'status\'] == \'年度供應有剩餘\':\n\n        advice.append(\n\n            f"年度可供應沼液剩餘量為"\n            f"{supply_result[\'surplus\']:,.2f} m³。"\n            "應確認貯存能力及其他合法去化方式，"\n            "不得僅因剩餘而增加農地施灌量。"\n\n        )\n\n    elif supply_result[\'status\'] == \'年度供需平衡\':\n\n        advice.append(\n\n            \'年度總量供需平衡，\'\n            \'仍須確認各月份供應及施灌時程。\'\n\n        )\n\n    else:\n\n        advice.append(\n\n            \'尚缺廢水產生量資料，\'\n            \'建議取得實際操作紀錄。\'\n\n        )\n\n    advice.append(\n        supply_result[\'storage_status\']\n    )\n\n    # 施灌深度\n\n    exceeded = modified[\n\n        modified[\'depth_status\']\n        == \'超過設定深度\'\n\n    ]\n\n    for _, row in exceeded.iterrows():\n\n        advice.append(\n\n            f"農地{row[\'ID\']}－{row[\'crop\']}："\n            f"單次施灌深度"\n            f"{row[\'event_depth\']:.2f} mm，"\n            f"超過設定值"\n            f"{row[\'depth_limit\']:.2f} mm。"\n            f"若維持年度總量與平均分配假設，"\n            f"每期至少需"\n            f"{int(row[\'min_events_per_period\'])}次。"\n            "實際次數仍須考量土壤入滲及降雨。"\n\n        )\n\n    unknown = modified[\n\n        modified[\'depth_status\']\n        == \'未設定深度上限\'\n\n    ]\n\n    if not unknown.empty:\n\n        advice.append(\n\n            f\'共有{len(unknown)}筆施灌明細\'\n            \'尚未設定深度上限，\'\n            \'無法完成深度條件判讀。\'\n\n        )\n\n    # 土壤污染\n\n    soil_exceed = soil_table[\n\n        soil_table[\'判讀結果\']\n        == \'達到或超過輸入門檻\'\n\n    ]\n\n    for _, row in soil_exceed.iterrows():\n\n        advice.append(\n\n            f"農地{row[\'ID\']}之"\n            f"{row[\'污染指標\']}監測值"\n            f"達輸入門檻的"\n            f"{row[\'門檻使用率(%)\']:.1f}%。"\n            "應確認門檻適用性、監測方法及"\n            "是否符合停止施灌條件。"\n\n        )\n\n    soil_near = soil_table[\n\n        soil_table[\'判讀結果\']\n        == \'接近輸入門檻\'\n\n    ]\n\n    if not soil_near.empty:\n\n        advice.append(\n\n            f\'共有{len(soil_near)}項土壤監測值\'\n            \'達輸入門檻的80%以上但未達100%，\'\n            \'建議加強追蹤及檢討污染物輸入量。\'\n            \'80%為系統自訂提醒值，非法定標準。\'\n\n        )\n\n    if soil_table[\'門檻比值\'].isna().any():\n\n        advice.append(\n\n            \'部分土壤監測資料或適用門檻缺漏，\'\n            \'不得將缺值視為未受污染。\'\n\n        )\n\n    # 水質極端值\n\n    outliers = outlier_table[\n\n        outlier_table[\'判讀結果\']\n        == \'統計極端值，建議複核\'\n\n    ]\n\n    for _, row in outliers.iterrows():\n\n        advice.append(\n\n            f"{row[\'檢測項目\']}超出歷史資料"\n            "IQR統計界線，建議核對檢測日期、"\n            "單位、樣品來源及原始檢測報告。"\n\n        )\n\n    if transport_result[\'annual_trips\'] is not None:\n        # 車輛載運\n\n        advice.append(\n\n            f"年度理論最低載運需求為"\n            f"{transport_result[\'annual_trips\']}趟；"\n            f"若各筆施灌明細分次獨立載運，"\n            f"估算為"\n            f"{transport_result[\'separate_trips\']}趟。"\n            "實際作業仍須依合法載重及排程調整。"\n\n        )\n\n    # 一般工程建議\n\n    advice.extend([\n\n        \'增加施灌次數可降低平均單次水力負荷，\'\n        \'但年度沼液量固定時，\'\n        \'不會降低年度氮磷及重金屬輸入量。\',\n\n        \'混水可降低混合液濃度，\'\n        \'但不會減少原沼液所帶入的污染物質量，\'\n        \'且可能增加農地水力負荷。\',\n\n        \'基肥及追肥目前採平均單次施灌量分配，\'\n        \'尚未納入不同作物生長階段的肥分需求。\',\n\n        \'應持續追蹤土壤EC、銅、鋅及\'\n        \'地下水氨氮與硝酸鹽氮。\',\n\n        \'所有修改方案均須確認作物肥分需求、\'\n        \'核准施灌量及適用法規，\'\n        \'不得直接作為施灌核准依據。\'\n\n    ])\n\n    return advice\n\n\n# ==========================================\n# 14. 圖表共用函數\n# ==========================================\n\ndef finish_figure(\n    fig,\n    ax,\n    title,\n    ylabel=None\n):\n\n    ax.set_title(\n        title,\n        fontsize=15,\n        pad=15\n    )\n\n    if ylabel:\n\n        ax.set_ylabel(ylabel)\n\n    ax.grid(\n        axis=\'y\',\n        alpha=0.2\n    )\n\n    ax.set_axisbelow(True)\n\n    ax.spines[\'top\'].set_visible(False)\n    ax.spines[\'right\'].set_visible(False)\n\n    fig.tight_layout()\n\n    return fig\n\n\ndef no_data_figure(title, message):\n\n    fig, ax = plt.subplots(\n        figsize=(9, 4)\n    )\n\n    ax.axis(\'off\')\n\n    ax.set_title(\n        title,\n        fontsize=15\n    )\n\n    ax.text(\n\n        0.5,\n        0.5,\n\n        message,\n\n        ha=\'center\',\n        va=\'center\',\n\n        fontsize=13,\n\n        transform=ax.transAxes\n\n    )\n\n    fig.tight_layout()\n\n    return fig\n\n\n# ==========================================\n# 15. 生成12項分析圖表\n# ==========================================\n\ndef create_figures(\n    original,\n    modified,\n    land_summary,\n    supply_result,\n    soil_table,\n    transport_result\n):\n\n    figures = []\n\n    labels = (\n\n        modified[\'ID\'].astype(str)\n\n        + \'-\'\n\n        + modified[\'crop\'].astype(str)\n\n    ).tolist()\n\n    x = np.arange(len(labels))\n\n    width = 0.36\n\n    # --------------------------------------\n    # 圖1：年度施灌量比較\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(8, 5)\n    )\n\n    values = [\n\n        original[\'tons\'].sum(),\n\n        modified[\'tons\'].sum()\n\n    ]\n\n    bars = ax.bar(\n\n        [\'原始方案\', \'修改後方案\'],\n\n        values,\n\n        color=[GRAY, GREEN],\n\n        width=0.55\n\n    )\n\n    ax.bar_label(\n        bars,\n        fmt=\'%.2f\'\n    )\n\n    finish_figure(\n\n        fig, ax,\n\n        \'年度施灌量比較\',\n\n        \'公噸/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'年度施灌量比較\',\n\n        \'比較原始與修改後年度沼液投入量，\'\n        \'作為後續肥分及污染負荷分析基礎。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖2：各筆單次施灌深度\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(13, 6)\n    )\n\n    ax.bar(\n\n        x - width / 2,\n\n        original[\'event_depth\'],\n\n        width,\n\n        label=\'原始方案\',\n\n        color=GRAY\n\n    )\n\n    ax.bar(\n\n        x + width / 2,\n\n        modified[\'event_depth\'],\n\n        width,\n\n        label=\'修改後方案\',\n\n        color=GREEN\n\n    )\n\n    valid = (\n        modified[\'depth_limit\'] > 0\n    )\n\n    ax.scatter(\n\n        x[valid],\n\n        modified.loc[\n            valid,\n            \'depth_limit\'\n        ],\n\n        color=RED,\n\n        marker=\'_\',\n\n        s=180,\n\n        label=\'設定深度上限\'\n\n    )\n\n    ax.set_xticks(x)\n\n    ax.set_xticklabels(\n\n        labels,\n\n        rotation=65,\n\n        ha=\'right\'\n\n    )\n\n    ax.legend()\n\n    finish_figure(\n\n        fig, ax,\n\n        \'各筆農地作物單次施灌深度\',\n\n        \'mm/次\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'單次施灌深度比較\',\n\n        \'比較各筆施灌明細之平均單次深度\'\n        \'與使用者設定上限。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖3：年度施灌次數\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(13, 6)\n    )\n\n    ax.bar(\n\n        x - width / 2,\n\n        original[\'annual_events\'],\n\n        width,\n\n        color=GRAY,\n\n        label=\'原始方案\'\n\n    )\n\n    ax.bar(\n\n        x + width / 2,\n\n        modified[\'annual_events\'],\n\n        width,\n\n        color=BLUE,\n\n        label=\'修改後方案\'\n\n    )\n\n    ax.set_xticks(x)\n\n    ax.set_xticklabels(\n\n        labels,\n\n        rotation=65,\n\n        ha=\'right\'\n\n    )\n\n    ax.legend()\n\n    finish_figure(\n\n        fig, ax,\n\n        \'年度施灌次數比較\',\n\n        \'次/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'年度施灌次數比較\',\n\n        \'比較期數與每期施灌次數修改後，\'\n        \'各農地作物之年度施灌頻率變化。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖4：氮磷年度輸入量\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(8, 5)\n    )\n\n    pollutants = [\'TN\', \'TP\']\n\n    px = np.arange(2)\n\n    ax.bar(\n\n        px - width / 2,\n\n        [\n\n            safe_sum(\n                original[f\'{p}_load\']\n            )\n\n            for p in pollutants\n\n        ],\n\n        width,\n\n        color=GRAY,\n\n        label=\'原始方案\'\n\n    )\n\n    ax.bar(\n\n        px + width / 2,\n\n        [\n\n            safe_sum(\n                modified[f\'{p}_load\']\n            )\n\n            for p in pollutants\n\n        ],\n\n        width,\n\n        color=GREEN,\n\n        label=\'修改後方案\'\n\n    )\n\n    ax.set_xticks(px)\n\n    ax.set_xticklabels(\n        [\'總氮 TN\', \'總磷 TP\']\n    )\n\n    ax.legend()\n\n    finish_figure(\n\n        fig, ax,\n\n        \'年度氮磷輸入量\',\n\n        \'kg/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'年度氮磷輸入量比較\',\n\n        \'反映施灌量與選用沼液濃度\'\n        \'改變後的年度肥分輸入質量。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖5：重金屬年度輸入量\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(8, 5)\n    )\n\n    pollutants = [\'Cu\', \'Zn\']\n\n    ax.bar(\n\n        px - width / 2,\n\n        [\n\n            safe_sum(\n                original[f\'{p}_load\']\n            )\n\n            for p in pollutants\n\n        ],\n\n        width,\n\n        color=GRAY,\n\n        label=\'原始方案\'\n\n    )\n\n    ax.bar(\n\n        px + width / 2,\n\n        [\n\n            safe_sum(\n                modified[f\'{p}_load\']\n            )\n\n            for p in pollutants\n\n        ],\n\n        width,\n\n        color=ORANGE,\n\n        label=\'修改後方案\'\n\n    )\n\n    ax.set_xticks(px)\n\n    ax.set_xticklabels(\n        [\'銅 Cu\', \'鋅 Zn\']\n    )\n\n    ax.legend()\n\n    finish_figure(\n\n        fig, ax,\n\n        \'年度重金屬輸入量\',\n\n        \'kg/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'年度重金屬輸入量比較\',\n\n        \'表示沼液所帶入的銅與鋅質量，\'\n        \'不等同於土壤實際累積濃度。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖6：各筆農地單位面積氮負荷\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(11, 5)\n    )\n\n    ax.bar(\n\n        land_summary[\'ID\'].astype(str),\n\n        land_summary[\'TN_area_load\'],\n\n        color=GREEN\n\n    )\n\n    ax.set_xlabel(\'農地編號\')\n\n    finish_figure(\n\n        fig, ax,\n\n        \'各筆農地年度單位面積氮負荷\',\n\n        \'kg/ha/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'各筆農地氮負荷\',\n\n        \'比較不同農地承受的年度氮輸入量，\'\n        \'不直接代表氮肥過量或不足。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖7：載運需求\n    # --------------------------------------\n\n    if transport_result[\'annual_trips\'] is not None:\n        fig, ax = plt.subplots(\n            figsize=(8, 5)\n        )\n\n        bars = ax.bar(\n\n            [\'年度理論最低\', \'各明細分次載運\'],\n\n            [\n\n                transport_result[\'annual_trips\'],\n\n                transport_result[\'separate_trips\']\n\n            ],\n\n            color=[BLUE, ORANGE]\n\n        )\n\n        ax.bar_label(bars)\n\n        finish_figure(\n\n            fig, ax,\n\n            \'年度載運趟數比較\',\n\n            \'趟/year\'\n\n        )\n\n        figures.append((\n\n            fig,\n\n            \'年度載運需求比較\',\n\n            \'年度理論最低趟數假設充分整合載運，\'\n            \'分次載運則考量各施灌明細分別進位。\'\n\n        ))\n\n    # --------------------------------------\n    # 圖8：廢水供需平衡\n    # --------------------------------------\n\n    if pd.isna(supply_result[\'supply\']):\n\n        fig = no_data_figure(\n\n            \'年度沼液供需平衡\',\n\n            \'尚未提供廢水產生量資料\'\n\n        )\n\n    else:\n\n        fig, ax = plt.subplots(\n            figsize=(8, 5)\n        )\n\n        bars = ax.bar(\n\n            [\'可供應沼液量\', \'計畫施灌需求量\'],\n\n            [\n\n                supply_result[\'supply\'],\n\n                supply_result[\'demand\']\n\n            ],\n\n            color=[GREEN, BLUE]\n\n        )\n\n        ax.bar_label(\n            bars,\n            fmt=\'%.2f\'\n        )\n\n        finish_figure(\n\n            fig, ax,\n\n            \'年度沼液供需平衡\',\n\n            \'m³/year\'\n\n        )\n\n    figures.append((\n\n        fig,\n\n        \'年度沼液供需平衡\',\n\n        \'比較年度可利用沼液量與施灌需求，\'\n        \'不包含混水需求及期初存量。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖9：土壤監測門檻使用率\n    # --------------------------------------\n\n    valid_soil = soil_table.dropna(\n\n        subset=[\'門檻使用率(%)\']\n\n    )\n\n    if valid_soil.empty:\n\n        fig = no_data_figure(\n\n            \'土壤監測門檻使用率\',\n\n            \'尚無可比較的監測值及門檻\'\n\n        )\n\n    else:\n\n        fig, ax = plt.subplots(\n            figsize=(12, 6)\n        )\n\n        soil_labels = (\n\n            valid_soil[\'ID\'].astype(str)\n\n            + \'-\'\n\n            + valid_soil[\'污染指標\']\n\n        )\n\n        ratios = valid_soil[\n            \'門檻使用率(%)\'\n        ]\n\n        colors = [\n\n            RED if v >= 100\n\n            else ORANGE if v >= 80\n\n            else GREEN\n\n            for v in ratios\n\n        ]\n\n        ax.bar(\n\n            soil_labels,\n\n            ratios,\n\n            color=colors\n\n        )\n\n        ax.axhline(\n\n            100,\n\n            color=RED,\n\n            linestyle=\'--\',\n\n            label=\'輸入門檻100%\'\n\n        )\n\n        ax.axhline(\n\n            80,\n\n            color=ORANGE,\n\n            linestyle=\':\',\n\n            label=\'自訂提醒值80%\'\n\n        )\n\n        ax.tick_params(\n            axis=\'x\',\n            rotation=65\n        )\n\n        ax.legend()\n\n        finish_figure(\n\n            fig, ax,\n\n            \'土壤監測門檻使用率\',\n\n            \'%\'\n\n        )\n\n    figures.append((\n\n        fig,\n\n        \'土壤監測門檻使用率\',\n\n        \'監測值除以使用者輸入門檻。\'\n        \'80%為自訂提醒值，並非法定標準。\'\n        \'須確認門檻來源及檢測方法一致。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖10：基肥與追肥次數\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(13, 6)\n    )\n\n    ax.bar(\n\n        x,\n\n        modified[\'annual_base_events\'],\n\n        color=ORANGE,\n\n        label=\'基肥\'\n\n    )\n\n    ax.bar(\n\n        x,\n\n        modified[\'annual_top_events\'],\n\n        bottom=modified[\'annual_base_events\'],\n\n        color=GREEN,\n\n        label=\'追肥\'\n\n    )\n\n    ax.set_xticks(x)\n\n    ax.set_xticklabels(\n\n        labels,\n\n        rotation=65,\n\n        ha=\'right\'\n\n    )\n\n    ax.legend()\n\n    finish_figure(\n\n        fig, ax,\n\n        \'年度基肥與追肥次數\',\n\n        \'次/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'年度基肥與追肥次數\',\n\n        \'依使用者設定之基肥及追肥次數\'\n        \'計算年度施灌頻率。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖11：各筆農地年度水力負荷\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(11, 5)\n    )\n\n    ax.bar(\n\n        land_summary[\'ID\'].astype(str),\n\n        land_summary[\'annual_depth\'],\n\n        color=BLUE\n\n    )\n\n    ax.set_xlabel(\'農地編號\')\n\n    finish_figure(\n\n        fig, ax,\n\n        \'各筆農地年度累計施灌深度\',\n\n        \'mm/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'年度水力負荷\',\n\n        \'將同一農地不同作物的混水後\'\n        \'年度施灌體積加總，再除以農地面積。\'\n        \'不代表單次積水深度。\'\n\n    ))\n\n    # --------------------------------------\n    # 圖12：沼液及混水用量\n    # --------------------------------------\n\n    fig, ax = plt.subplots(\n        figsize=(9, 5)\n    )\n\n    scenario_names = [\n\n        \'原始方案\',\n\n        \'修改後方案\'\n\n    ]\n\n    liquid = [\n\n        original[\'volume\'].sum(),\n\n        modified[\'volume\'].sum()\n\n    ]\n\n    water = [\n\n        original[\'water_volume\'].sum(),\n\n        modified[\'water_volume\'].sum()\n\n    ]\n\n    ax.bar(\n\n        scenario_names,\n\n        liquid,\n\n        color=GREEN,\n\n        label=\'沼液\'\n\n    )\n\n    ax.bar(\n\n        scenario_names,\n\n        water,\n\n        bottom=liquid,\n\n        color=BLUE,\n\n        label=\'混水用水\'\n\n    )\n\n    ax.legend()\n\n    finish_figure(\n\n        fig, ax,\n\n        \'年度沼液及混水用量\',\n\n        \'m³/year\'\n\n    )\n\n    figures.append((\n\n        fig,\n\n        \'年度沼液與混水用量\',\n\n        \'混水會增加總施灌體積及水力負荷，\'\n        \'但不會降低原沼液帶入的污染物質量。\'\n\n    ))\n\n    return figures\n\n\n# ==========================================\n# 16. 執行所有分析\n# ==========================================\n\ndef run_analysis(show=True):\n\n    global results\n\n    # 清除舊結果，避免錯誤時沿用舊報告\n\n    for fig, _, _ in results.get(\n        \'figures\',\n        []\n    ):\n\n        plt.close(fig)\n\n    results = {}\n\n    # 取得第三個儲存格的最新設定\n\n    scenario, config = get_settings()\n\n    # 原始方案\n\n    original_input = prepare_original()\n\n    original = calculate_irrigation(\n\n        original_input,\n\n        config,\n\n        original_chem\n\n    )\n\n    # 修改後方案\n\n    modified = calculate_irrigation(\n\n        scenario,\n\n        config,\n\n        config[\'chemistry\']\n\n    )\n\n    # 農地負荷\n\n    original_land = summarize_land(\n        original\n    )\n\n    land_summary = summarize_land(\n        modified\n    )\n\n    # 廢水供需\n\n    supply_result = calculate_supply(\n\n        modified,\n\n        config\n\n    )\n\n    # 土壤污染判讀\n\n    soil_table, soil_summary = analyze_soil(\n\n        land_summary,\n\n        config\n\n    )\n\n    # 載運分析\n\n    transport_result = calculate_transport(\n\n        modified,\n\n        config\n\n    )\n\n    # 方案比較\n\n    comparison = compare_scenarios(\n\n        original,\n\n        modified,\n\n        original_land,\n\n        land_summary\n\n    )\n\n    # 沼液水質變化\n\n    chemistry_comparison = compare_chemistry(\n\n        original_chem,\n\n        config[\'chemistry\']\n\n    )\n\n    # 歷史極端值\n\n    outlier_table = analyze_outliers(\n        config\n    )\n\n    # 數值檢核\n\n    validation = validate_results(\n\n        modified,\n\n        land_summary,\n\n        config,\n\n        supply_result,\n\n        transport_result\n\n    )\n\n    # 工程改善建議\n\n    recommendations = generate_recommendations(\n\n        modified,\n\n        config,\n\n        supply_result,\n\n        soil_table,\n\n        soil_summary,\n\n        outlier_table,\n\n        transport_result\n\n    )\n\n    # 生成圖表\n\n    figures = create_figures(\n\n        original,\n\n        modified,\n\n        land_summary,\n\n        supply_result,\n\n        soil_table,\n\n        transport_result\n\n    )\n\n    # ======================================\n    # 儲存所有結果\n    # 供第五個儲存格生成Word與Excel\n    # ======================================\n\n    results = {\n\n        \'config\': config,\n\n        \'original\': original,\n\n        \'modified\': modified,\n\n        \'original_land\': original_land,\n\n        \'land_summary\': land_summary,\n\n        \'comparison\': comparison,\n\n        \'chemistry_comparison\': (\n            chemistry_comparison\n        ),\n\n        \'supply\': supply_result,\n\n        \'supply_table\': (\n            supply_result[\'table\']\n        ),\n\n        \'soil_table\': soil_table,\n\n        \'soil_summary\': soil_summary,\n\n        \'outlier_table\': outlier_table,\n\n        \'validation\': validation,\n\n        \'transport\': (\n            transport_result[\'transport\']\n        ),\n\n        \'event_transport\': (\n            transport_result[\'event_transport\']\n        ),\n\n        \'transport_tons\': (\n            transport_result[\'transport_tons\']\n        ),\n\n        \'annual_trips\': (\n            transport_result[\'annual_trips\']\n        ),\n\n        \'separate_trips\': (\n            transport_result[\'separate_trips\']\n        ),\n\n        \'recommendations\': recommendations,\n\n        \'figures\': figures\n\n    }\n\n    if not show:\n\n        return results\n\n    # ======================================\n    # 顯示所有分析結果\n    # ======================================\n\n    print(\'=\' * 65)\n\n    print(\'施灌決策與環境工程分析 V2\')\n\n    print(\'畜牧場：\', farm)\n\n    print(\'=\' * 65)\n\n    print(\'\\n【一、整體施灌方案比較】\')\n\n    display(comparison.round(4))\n\n    print(\'\\n【二、廢水供需平衡】\')\n\n    display(\n        supply_result[\'table\']\n    )\n\n    print(\'\\n【三、沼液水質變化】\')\n\n    display(\n        chemistry_comparison.round(4)\n    )\n\n    print(\'\\n【四、施灌過程計算】\')\n\n    display(\n\n        modified[[\n\n            \'ID\',\n            \'crop\',\n            \'area\',\n            \'tons\',\n            \'period\',\n            \'events\',\n            \'annual_events\',\n            \'volume\',\n            \'period_volume\',\n            \'event_volume\',\n            \'event_mixed_volume\'\n\n        ]].rename(columns={\n\n            \'ID\': \'農地編號\',\n\n            \'crop\': \'作物\',\n\n            \'area\': \'面積(ha)\',\n\n            \'tons\': \'年度施灌量(t)\',\n\n            \'period\': \'期數\',\n\n            \'events\': \'每期次數\',\n\n            \'annual_events\': \'年度次數\',\n\n            \'volume\': \'年度沼液量(m³)\',\n\n            \'period_volume\': \'每期沼液量(m³)\',\n\n            \'event_volume\': \'單次沼液量(m³)\',\n\n            \'event_mixed_volume\': \'單次混水後量(m³)\'\n\n        }).round(4)\n\n    )\n\n    print(\'\\n【五、基肥及追肥計算】\')\n\n    display(\n\n        modified[[\n\n            \'ID\',\n            \'crop\',\n            \'annual_base_events\',\n            \'annual_top_events\',\n            \'base_volume\',\n            \'top_volume\'\n\n        ]].rename(columns={\n\n            \'ID\': \'農地編號\',\n\n            \'crop\': \'作物\',\n\n            \'annual_base_events\': \'年度基肥次數\',\n\n            \'annual_top_events\': \'年度追肥次數\',\n\n            \'base_volume\': \'年度基肥沼液量(m³)\',\n\n            \'top_volume\': \'年度追肥沼液量(m³)\'\n\n        }).round(4)\n\n    )\n\n    print(\'\\n【六、施灌深度與最低次數】\')\n\n    display(\n\n        modified[[\n\n            \'ID\',\n            \'crop\',\n            \'soil\',\n            \'event_depth\',\n            \'depth_limit\',\n            \'min_events\',\n            \'min_events_per_period\',\n            \'depth_status\'\n\n        ]].rename(columns={\n\n            \'ID\': \'農地編號\',\n\n            \'crop\': \'作物\',\n\n            \'soil\': \'土壤質地\',\n\n            \'event_depth\': \'單次施灌深度(mm)\',\n\n            \'depth_limit\': \'設定上限(mm)\',\n\n            \'min_events\': \'最低年度次數\',\n\n            \'min_events_per_period\': \'最低每期次數\',\n\n            \'depth_status\': \'判讀結果\'\n\n        }).round(4)\n\n    )\n\n    print(\'\\n【七、各筆農地污染物負荷】\')\n\n    display(\n\n        land_summary.round(6)\n\n    )\n\n    print(\'\\n【八、土壤污染監測判讀】\')\n\n    display(\n\n        soil_table.round(4)\n\n    )\n\n    print(\'\\n【九、農地綜合判讀】\')\n\n    display(\n\n        soil_summary.round(4)\n\n    )\n\n    print(\'\\n【十、車輛載運需求】\')\n\n    display(\n\n        transport_result[\n            \'transport\'\n        ].round(2)\n\n    )\n\n    print(\'\\n【十一、各筆施灌載運需求】\')\n\n    display(\n\n        transport_result[\n            \'event_transport\'\n        ].round(2)\n\n    )\n\n    print(\'\\n【十二、歷史水質極端值檢核】\')\n\n    display(\n\n        outlier_table.round(4)\n\n    )\n\n    print(\'\\n【十三、計算結果自動檢核】\')\n\n    display(validation)\n\n    print(\'\\n【十四、工程改善建議】\')\n\n    for i, advice in enumerate(\n\n        recommendations,\n\n        1\n\n    ):\n\n        print(f\'{i}. {advice}\')\n\n    print(\'\\n【十五、分析圖表】\')\n\n    for i, (\n        fig,\n        title,\n        explanation\n    ) in enumerate(figures, 1):\n\n        print(f\'\\n圖{i}：{title}\')\n\n        display(fig)\n\n        print(\'圖表說明：\', explanation)\n\n        # 避免Colab重複顯示圖表\n        plt.close(fig)\n\n    print(\'\\n\' + \'=\' * 65)\n\n    print(\'施灌決策分析完成\')\n\n    print(\'已生成分析圖表：\', len(figures), \'張\')\n\n    print(\'所有結果已儲存至results\')\n\n    print(\'可接續生成Word及Excel報告\')\n\n    print(\'=\' * 65)\n\n    return results\n\n\n# ==========================================\n# 17. 建立分析執行按鈕\n# ==========================================\n', D)
exec('# ==========================================\n# 第五部分：生成施灌決策分析報告書\n# ==========================================\n\nfrom docx import Document\nfrom docx.shared import Inches, Pt, RGBColor\nfrom docx.enum.text import WD_ALIGN_PARAGRAPH\nfrom docx.enum.table import WD_TABLE_ALIGNMENT\nfrom docx.oxml.ns import qn\nfrom docx.oxml import OxmlElement\nfrom datetime import datetime\nfrom zoneinfo import ZoneInfo\nfrom io import BytesIO\n\n\n# ==========================================\n# 1. 報告書基本格式\n# ==========================================\n\ndef setup_document():\n\n    report = Document()\n\n    section = report.sections[0]\n\n    section.page_width = Inches(8.27)\n    section.page_height = Inches(11.69)\n\n    section.top_margin = Inches(0.8)\n    section.bottom_margin = Inches(0.8)\n    section.left_margin = Inches(0.8)\n    section.right_margin = Inches(0.8)\n\n    # 內文字型\n    for style_name in [\n        \'Normal\', \'Title\',\n        \'Heading 1\', \'Heading 2\',\n        \'Heading 3\', \'Caption\'\n    ]:\n\n        s = report.styles[style_name]\n\n        s.font.name = \'Microsoft JhengHei\'\n\n        s.element.get_or_add_rPr().rFonts.set(\n            qn(\'w:eastAsia\'),\n            \'Microsoft JhengHei\'\n        )\n\n    normal = report.styles[\'Normal\']\n\n    normal.font.size = Pt(11)\n\n    normal.paragraph_format.line_spacing = 1.4\n\n    normal.paragraph_format.space_after = Pt(6)\n\n    report.styles[\'Heading 1\'].font.color.rgb = (\n        RGBColor.from_string(\'286B57\')\n    )\n\n    report.styles[\'Heading 2\'].font.color.rgb = (\n        RGBColor.from_string(\'345E73\')\n    )\n\n    # 頁首\n    header = section.header.paragraphs[0]\n\n    header.text = (\n        f\'{farm}｜施灌決策輔助系統\'\n    )\n\n    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT\n\n    for run in header.runs:\n        run.font.size = Pt(9)\n\n    # 頁尾及頁碼\n    footer = section.footer.paragraphs[0]\n\n    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER\n\n    footer.add_run(\'施灌決策分析報告書｜第 \')\n\n    field = OxmlElement(\'w:fldSimple\')\n\n    field.set(qn(\'w:instr\'), \'PAGE\')\n\n    footer._p.append(field)\n\n    footer.add_run(\' 頁\')\n\n    return report\n\n\n# ==========================================\n# 2. 數值格式整理\n# ==========================================\n\ndef format_value(value):\n\n    if pd.isna(value):\n        return \'\'\n\n    if isinstance(\n        value,\n        (float, np.floating)\n    ):\n\n        return f\'{value:,.6f}\'.rstrip(\'0\').rstrip(\'.\')\n\n    return str(value)\n\n\n# ==========================================\n# 3. Word 表格生成函數\n# ==========================================\n\ndef add_dataframe(report, df):\n\n    df=df.copy().replace(r\'資料不足.*|未設定深度上限|缺少選用檢測值\',np.nan,regex=True).dropna(axis=1,how=\'all\')\n    if df.empty: return\n    table = report.add_table(\n        rows=1,\n        cols=len(df.columns)\n    )\n\n    table.style = \'Table Grid\'\n\n    table.alignment = WD_TABLE_ALIGNMENT.CENTER\n\n    # 表頭\n    for i, column in enumerate(df.columns):\n\n        cell = table.rows[0].cells[i]\n\n        cell.text = str(column)\n\n        shading = OxmlElement(\'w:shd\')\n\n        shading.set(\n            qn(\'w:fill\'),\n            \'286B57\'\n        )\n\n        cell._tc.get_or_add_tcPr().append(\n            shading\n        )\n\n        for p in cell.paragraphs:\n\n            for run in p.runs:\n\n                run.font.bold = True\n\n                run.font.color.rgb = (\n                    RGBColor(255, 255, 255)\n                )\n\n                run.font.size = Pt(9)\n\n    # 跨頁重複表頭\n    header_property = OxmlElement(\n        \'w:tblHeader\'\n    )\n\n    table.rows[0]._tr.get_or_add_trPr().append(\n        header_property\n    )\n\n    # 表格內容\n    for index, (_, row) in enumerate(\n        df.iterrows()\n    ):\n\n        cells = table.add_row().cells\n\n        for i, value in enumerate(row):\n\n            cells[i].text = format_value(value)\n\n            if index % 2 == 0:\n\n                shading = OxmlElement(\'w:shd\')\n\n                shading.set(\n                    qn(\'w:fill\'),\n                    \'F1F6F3\'\n                )\n\n                cells[i]._tc.get_or_add_tcPr().append(\n                    shading\n                )\n\n            for p in cells[i].paragraphs:\n\n                for run in p.runs:\n\n                    run.font.size = Pt(9)\n\n    report.add_paragraph()\n\n    return table\n\n\n# ==========================================\n# 4. 圖表及說明插入函數\n# ==========================================\n\ndef add_figure(report, fig, title,\n               explanation, number):\n\n    image_stream = BytesIO()\n\n    fig.savefig(\n        image_stream,\n        format=\'png\',\n        dpi=250,\n        bbox_inches=\'tight\',\n        facecolor=\'white\'\n    )\n\n    image_stream.seek(0)\n\n    report.add_picture(\n        image_stream,\n        width=Inches(6.4)\n    )\n\n    report.paragraphs[-1].alignment = (\n        WD_ALIGN_PARAGRAPH.CENTER\n    )\n\n    caption = report.add_paragraph(\n        f\'圖 {number}\u3000{title}\'\n    )\n\n    caption.alignment = (\n        WD_ALIGN_PARAGRAPH.CENTER\n    )\n\n    caption.runs[0].bold = True\n\n    report.add_paragraph(\n        \'圖表說明：\' + explanation\n    )\n\n\n# ==========================================\n# 5. 生成完整報告書\n# ==========================================\n\ndef generate_report(result):\n\n    # 重新計算，確保報告使用最新資料\n    results = result\n\n    if not results:\n\n        raise ValueError(\n            \'尚未取得施灌分析結果\'\n        )\n\n    config = results[\'config\']\n    original = results[\'original\']\n    modified = results[\'modified\']\n    comparison = results[\'comparison\']\n    land_summary = results[\'land_summary\']\n    transport = results[\'transport\']\n    recommendations = results[\'recommendations\']\n    figures = results[\'figures\']\n\n    report = setup_document()\n\n    now = datetime.now(\n        ZoneInfo(\'Asia/Taipei\')\n    )\n\n    original_tons = original[\'tons\'].sum()\n\n    modified_tons = modified[\'tons\'].sum()\n\n    total_area = sum(\n        x[\'面積\'] for x in lands.values()\n    )\n\n    change_rate = (\n        (modified_tons - original_tons)\n        / original_tons * 100\n        if original_tons != 0\n        else np.nan\n    )\n\n\n    # ======================================\n    # 封面\n    # ======================================\n\n    report.add_paragraph(\'\\n\\n\')\n\n    title = report.add_paragraph()\n\n    title.alignment = (\n        WD_ALIGN_PARAGRAPH.CENTER\n    )\n\n    run = title.add_run(\n        \'施灌決策分析報告書\'\n    )\n\n    run.bold = True\n    run.font.size = Pt(30)\n\n    run.font.color.rgb = (\n        RGBColor.from_string(\'286B57\')\n    )\n\n    subtitle = report.add_paragraph(\n        \'沼液沼渣農地施灌方案模擬與決策輔助\'\n    )\n\n    subtitle.alignment = (\n        WD_ALIGN_PARAGRAPH.CENTER\n    )\n\n    report.add_paragraph(\'\\n\\n\')\n\n    cover_info = [\n\n        f\'畜牧場名稱：{farm}\',\n\n        f\'所在縣市：{config["county"]}\',\n\n        f\'畜牧種類：{config["animal"]}\',\n\n        f\'處理方式：{config["treatment"]}\',\n\n        f\'報告生成日期：{now:%Y年%m月%d日}\',\n\n        \'系統名稱：施灌決策輔助系統\'\n\n    ]\n\n    for item in cover_info:\n\n        p = report.add_paragraph(item)\n\n        p.alignment = (\n            WD_ALIGN_PARAGRAPH.CENTER\n        )\n\n    report.add_paragraph(\'\\n\')\n\n    p = report.add_paragraph(\n        \'本文件為施灌情境分析及決策輔助資料，\'\n        \'不取代正式核准之肥分使用計畫書。\'\n    )\n\n    p.alignment = (\n        WD_ALIGN_PARAGRAPH.CENTER\n    )\n\n    report.add_page_break()\n\n\n    # ======================================\n    # 目錄\n    # ======================================\n\n    report.add_heading(\'報告書目錄\', level=1)\n\n    chapters = [\n\n        \'一、執行摘要\',\n\n        \'二、畜牧場與農地基本資料\',\n\n        \'三、沼液水質及歷史數值級距\',\n\n        \'四、施灌方案參數設定\',\n\n        \'五、施灌過程及水力負荷分析\',\n\n        \'六、土壤施灌深度及次數判讀\',\n\n        \'七、氮磷肥分及重金屬負荷分析\',\n\n        \'八、車輛載運與作業規劃\',\n\n        \'九、原始方案與修改後方案比較\',\n\n        \'十、分析圖表及說明\',\n\n        \'十一、環境工程判讀及改善建議\',\n\n        \'十二、分析假設與限制\'\n\n    ]\n\n    if results[\'annual_trips\'] is None: chapters.remove(\'八、車輛載運與作業規劃\')\n    if results[\'depth_table\'].empty: chapters.remove(\'六、土壤施灌深度及次數判讀\')\n    for chapter in chapters:\n\n        report.add_paragraph(chapter)\n\n    report.add_page_break()\n\n\n    # ======================================\n    # 第一章：執行摘要\n    # ======================================\n\n    report.add_heading(\n        \'一、執行摘要\',\n        level=1\n    )\n\n    report.add_paragraph(\n\n        f\'本報告以{farm}原始肥分計畫書為基礎，\'\n        \'透過施灌量、施灌期數、施灌頻率、\'\n        \'土壤質地、混水比例及車輛載運條件等\'\n        \'參數進行情境模擬與比較，\'\n        \'提供農地施灌及作業規劃之決策參考。\'\n\n    )\n\n    summary = pd.DataFrame({\n\n        \'項目\': [\n\n            \'農地筆數\',\n            \'農地與作物施灌明細\',\n            \'總施灌面積（ha）\',\n            \'原始年度施灌量（公噸）\',\n            \'修改後年度施灌量（公噸）\',\n            \'施灌量變化率（%）\',\n            \'年度理論最低載運趟數\',\n            \'超過設定深度明細筆數\',\n            \'未設定深度明細筆數\'\n\n        ],\n\n        \'分析結果\': [\n\n            len(lands),\n\n            len(modified),\n\n            total_area,\n\n            original_tons,\n\n            modified_tons,\n\n            change_rate,\n\n            results[\'annual_trips\'],\n\n            int((\n                modified[\'depth_status\']\n                == \'超過設定深度\'\n            ).sum()),\n\n            int((\n                modified[\'depth_status\']\n                == \'未設定深度上限\'\n            ).sum())\n\n        ]\n\n    })\n\n    if results[\'annual_trips\'] is None: summary=summary[summary[\'項目\']!=\'年度理論最低載運趟數\']\n    summary=summary[summary[\'項目\']!=\'未設定深度明細筆數\']\n    if results[\'depth_table\'].empty: summary=summary[summary[\'項目\']!=\'超過設定深度明細筆數\']\n    add_dataframe(report, summary)\n\n\n    # ======================================\n    # 第二章：基本資料\n    # ======================================\n\n    report.add_heading(\n        \'二、畜牧場與農地基本資料\',\n        level=1\n    )\n\n    basic = pd.DataFrame({\n\n        \'項目\': [\n\n            \'畜牧場名稱\',\n            \'所在縣市\',\n            \'畜牧種類\',\n            \'沼液處理方式\',\n            \'農地筆數\',\n            \'總施灌面積（ha）\',\n            \'資料來源\'\n\n        ],\n\n        \'內容\': [\n\n            farm,\n            config[\'county\'],\n            config[\'animal\'],\n            config[\'treatment\'],\n            len(lands),\n            total_area,\n            source\n\n        ]\n\n    })\n\n    add_dataframe(report, basic)\n\n    report.add_heading(\n        \'2.1 各筆農地基本資料\',\n        level=2\n    )\n\n    land_table = pd.DataFrame.from_dict(\n        lands,\n        orient=\'index\'\n    ).reset_index()\n\n    land_table = land_table.rename(\n        columns={\n            \'index\': \'農地編號\',\n            \'面積\': \'面積（ha）\'\n        }\n    )\n\n    add_dataframe(report, land_table)\n\n    report.add_heading(\n        \'2.2 原始作物施灌總表\',\n        level=2\n    )\n\n    crop_table = pd.DataFrame(\n\n        crops,\n\n        columns=[\n            \'作物種類\',\n            \'面積（ha）\',\n            \'年度施灌量（公噸）\'\n        ]\n\n    )\n\n    add_dataframe(report, crop_table)\n\n\n    # ======================================\n    # 第三章：沼液水質\n    # ======================================\n\n    report.add_heading(\n        \'三、沼液水質及歷史數值級距\',\n        level=1\n    )\n\n    chemistry = pd.DataFrame({\n\n        \'檢測項目\': [\n            \'pH\', \'EC\', \'TN\',\n            \'TP\', \'Cu\', \'Zn\'\n        ],\n\n        \'檢測數值\': [\n\n            chem.get(\'pH\'),\n            chem.get(\'EC\'),\n            chem.get(\'TN\'),\n            chem.get(\'TP\'),\n            chem.get(\'Cu\'),\n            chem.get(\'Zn\')\n\n        ],\n\n        \'單位\': [\n\n            \'無因次\',\n            \'μS/cm\',\n            \'mg/L\',\n            \'mg/L\',\n            \'mg/L\',\n            \'mg/L\'\n\n        ]\n\n    })\n\n    add_dataframe(report, chemistry)\n\n    report.add_paragraph(\n\n        \'總氮與總磷作為肥分輸入量計算依據；\'\n        \'銅與鋅作為重金屬輸入負荷計算依據。\'\n        \'pH及EC則提供沼液酸鹼性與導電度資訊。\'\n\n    )\n\n    report.add_paragraph(\n\n        \'本次模擬沿用原計畫書檢測數值，\'\n        \'畜種、縣市及處理方式的修改\'\n        \'不會自動改變沼液水質。\'\n\n    )\n\n    if config[\'show_ranges\'] and ranges:\n\n        report.add_heading(\n            \'3.1 原計畫書表二歷史數值級距\',\n            level=2\n        )\n\n        if ranges:\n\n            # 保留原始表格內容\n            width = max(\n                len(row) for row in ranges\n            )\n\n            table = report.add_table(\n                rows=0,\n                cols=width\n            )\n\n            table.style = \'Table Grid\'\n\n            for row in ranges:\n\n                cells = table.add_row().cells\n\n                for j, value in enumerate(row):\n\n                    cells[j].text = str(value)\n\n                    for p in cells[j].paragraphs:\n\n                        for run in p.runs:\n\n                            run.font.size = Pt(8)\n\n            report.add_paragraph(\n\n                \'資料來源：原始肥分計畫書表二。\'\n                \'歷史數值級距僅作為分布比較參考，\'\n                \'不代表法定標準或環境安全門檻。\'\n\n            )\n\n        else:\n\n            report.add_paragraph(\n                \'原始計畫書未成功擷取歷史級距表。\'\n            )\n\n    else:\n\n        report.add_paragraph(\n            \'依使用者設定，本報告不呈現表二。\'\n        )\n\n\n    # ======================================\n    # 第四章：參數設定\n    # ======================================\n\n    report.add_heading(\n        \'四、施灌方案參數設定\',\n        level=1\n    )\n\n    parameters = pd.DataFrame({\n\n        \'設定項目\': [\n\n            \'沼液密度（公噸/m³）\',\n            \'單車載重（公噸）\',\n            \'車輛數量\',\n            \'年度作業天數\',\n            \'載運內容\',\n            \'載運呈現期間\'\n\n        ],\n\n        \'設定值\': [\n\n            config[\'density\'],\n            config[\'truck_capacity\'],\n            config[\'truck_count\'],\n            config[\'work_days\'],\n            config[\'transport_mode\'],\n            config[\'transport_period\']\n\n        ]\n\n    })\n\n    if results[\'annual_trips\'] is None: parameters=parameters.iloc[:1]\n    add_dataframe(report, parameters)\n\n    parameter_columns = {\n\n        \'ID\': \'農地\',\n        \'crop\': \'作物\',\n        \'soil\': \'土壤質地\',\n        \'tons\': \'年施灌量(t)\',\n        \'period\': \'期數\',\n        \'events\': \'每期次數\',\n        \'mix\': \'混水比例1:X\',\n        \'depth_limit\': \'深度上限(mm)\'\n\n    }\n\n    add_dataframe(\n\n        report,\n\n        modified[list(parameter_columns)]\n        .rename(columns=parameter_columns)\n\n    )\n\n\n    # ======================================\n    # 第五章：水力負荷\n    # ======================================\n\n    report.add_heading(\n        \'五、施灌過程及水力負荷分析\',\n        level=1\n    )\n\n    report.add_heading(\n        \'5.1 計算方法\',\n        level=2\n    )\n\n    formulas = [\n\n        \'年度沼液體積（m³）＝\'\n        \'年度沼液重量（公噸）÷ 沼液密度\',\n\n        \'年度施灌次數＝年度期數 × 每期施灌次數\',\n\n        \'每期施灌量＝年度沼液體積 ÷ 年度期數\',\n\n        \'單次沼液量＝年度沼液體積 ÷ 年度施灌次數\',\n\n        \'混水後體積＝沼液體積 ×（1＋混水比例）\',\n\n        \'施灌深度（mm）＝\'\n        \'施灌體積（m³）÷ 農地面積（m²）× 1000\'\n\n    ]\n\n    for formula in formulas:\n\n        report.add_paragraph(formula)\n\n    report.add_heading(\n        \'5.2 各筆施灌量計算結果\',\n        level=2\n    )\n\n    hydraulic_columns = {\n\n        \'ID\': \'農地\',\n        \'crop\': \'作物\',\n        \'annual_events\': \'年次數\',\n        \'volume\': \'年沼液量(m³)\',\n        \'period_volume\': \'每期量(m³)\',\n        \'event_volume\': \'單次量(m³)\'\n\n    }\n\n    add_dataframe(\n\n        report,\n\n        modified[list(hydraulic_columns)]\n        .rename(columns=hydraulic_columns)\n\n    )\n\n    report.add_heading(\n        \'5.3 混水及施灌深度\',\n        level=2\n    )\n\n    mixed_columns = {\n\n        \'ID\': \'農地\',\n        \'crop\': \'作物\',\n        \'water_volume\': \'年混水量(m³)\',\n        \'mixed_volume\': \'年總體積(m³)\',\n        \'event_mixed_volume\': \'單次混水後(m³)\',\n        \'event_depth\': \'單次深度(mm)\'\n\n    }\n\n    add_dataframe(\n\n        report,\n\n        modified[list(mixed_columns)]\n        .rename(columns=mixed_columns)\n\n    )\n\n    report.add_paragraph(\n\n        \'在年度沼液投入量固定的條件下，\'\n        \'增加施灌頻率可降低平均單次施灌量。\'\n        \'增加混水比例則會增加施灌液總體積\'\n        \'及農地水力負荷。\'\n\n    )\n\n\n    # ======================================\n    # 第六章：施灌深度判讀\n    # ======================================\n\n    if not results[\'depth_table\'].empty:\n        report.add_heading(\n            \'六、土壤施灌深度及次數判讀\',\n            level=1\n        )\n\n        report.add_paragraph(\n\n            \'最低年度施灌次數以年度混水後施灌深度\'\n            \'除以設定的單次施灌深度上限，\'\n            \'並無條件進位至整數。\'\n\n        )\n\n        report.add_paragraph(\n\n            \'最低每期施灌次數則以最低年度施灌次數\'\n            \'除以年度期數後無條件進位。\'\n\n        )\n\n        depth_columns = {\n\n            \'ID\': \'農地\',\n            \'crop\': \'作物\',\n            \'event_depth\': \'單次深度(mm)\',\n            \'depth_limit\': \'上限(mm)\',\n            \'min_events\': \'最低年次數\',\n            \'min_events_per_period\': \'最低每期次數\',\n            \'depth_status\': \'判讀結果\'\n\n        }\n\n        depth_table = results[\'depth_table\'][\n            list(depth_columns)\n        ].copy()\n\n        depth_table[\'depth_limit\'] = (\n            depth_table[\'depth_limit\']\n            .replace(0, np.nan)\n        )\n\n        add_dataframe(\n\n            report,\n\n            depth_table.rename(\n                columns=depth_columns\n            )\n\n        )\n\n        status_table = (\n\n            results[\'depth_table\'][\'depth_status\']\n            .value_counts()\n            .rename_axis(\'判讀結果\')\n            .reset_index(name=\'明細筆數\')\n\n        )\n\n        add_dataframe(report, status_table)\n\n        report.add_paragraph(\n\n            \'本項判讀僅比較計算深度與設定深度，\'\n            \'並未直接模擬土壤入滲速率、\'\n            \'含水率、地表逕流及地下水污染傳輸。\'\n\n        )\n\n\n    # ======================================\n    # 第七章：肥分及重金屬\n    # ======================================\n\n    report.add_heading(\n        \'七、氮磷肥分及重金屬負荷分析\',\n        level=1\n    )\n\n    report.add_paragraph(\n\n        \'年度污染物輸入量（kg/year）＝\'\n        \'檢測濃度（mg/L）×\'\n        \'年度沼液體積（m³）÷1000。\'\n\n    )\n\n    report.add_paragraph(\n\n        \'單位面積負荷（kg/ha/year）＝\'\n        \'年度污染物輸入量÷農地面積（ha）。\'\n\n    )\n\n    report.add_heading(\n        \'7.1 全場年度污染物輸入量\',\n        level=2\n    )\n\n    load_table = pd.DataFrame({\n\n        \'污染指標\': [\n            \'總氮（TN）\',\n            \'總磷（TP）\',\n            \'銅（Cu）\',\n            \'鋅（Zn）\'\n        ],\n\n        \'年度輸入量（kg/year）\': [\n\n            modified[\'TN_load\'].sum(min_count=1),\n            modified[\'TP_load\'].sum(min_count=1),\n            modified[\'Cu_load\'].sum(min_count=1),\n            modified[\'Zn_load\'].sum(min_count=1)\n\n        ]\n\n    })\n\n    add_dataframe(report, load_table)\n\n    report.add_heading(\n        \'7.2 各筆農地年度輸入負荷\',\n        level=2\n    )\n\n    load_columns = {\n\n        \'ID\': \'農地\',\n        \'area\': \'面積(ha)\',\n        \'TN_load\': \'總氮(kg)\',\n        \'TP_load\': \'總磷(kg)\',\n        \'Cu_load\': \'銅(kg)\',\n        \'Zn_load\': \'鋅(kg)\'\n\n    }\n\n    add_dataframe(\n\n        report,\n\n        land_summary[list(load_columns)]\n        .rename(columns=load_columns)\n\n    )\n\n    report.add_heading(\n        \'7.3 各筆農地單位面積負荷\',\n        level=2\n    )\n\n    area_columns = {\n\n        \'ID\': \'農地\',\n        \'TN_area_load\': \'總氮(kg/ha)\',\n        \'TP_area_load\': \'總磷(kg/ha)\',\n        \'Cu_area_load\': \'銅(kg/ha)\',\n        \'Zn_area_load\': \'鋅(kg/ha)\'\n\n    }\n\n    add_dataframe(\n\n        report,\n\n        land_summary[list(area_columns)]\n        .rename(columns=area_columns)\n\n    )\n\n    report.add_heading(\n        \'7.4 各作物單次輸入負荷\',\n        level=2\n    )\n\n    event_columns = {\n\n        \'ID\': \'農地\',\n        \'crop\': \'作物\',\n        \'TN_event_load\': \'總氮(kg/次)\',\n        \'TP_event_load\': \'總磷(kg/次)\',\n        \'Cu_event_load\': \'銅(kg/次)\',\n        \'Zn_event_load\': \'鋅(kg/次)\'\n\n    }\n\n    add_dataframe(\n\n        report,\n\n        modified[list(event_columns)]\n        .rename(columns=event_columns)\n\n    )\n\n    report.add_paragraph(\n\n        \'上述數值代表沼液所帶入的物質質量，\'\n        \'不等同於作物實際吸收量、\'\n        \'土壤殘留量或地下水污染濃度。\'\n\n    )\n\n\n    # ======================================\n    # 第八章：載運規劃\n    # ======================================\n\n    if results[\'annual_trips\'] is not None:\n        report.add_heading(\n            \'八、車輛載運與作業規劃\',\n            level=1\n        )\n\n        transport_info = pd.DataFrame({\n\n            \'項目\': [\n\n                \'年度載運重量（公噸）\',\n                \'單車載重（公噸）\',\n                \'車輛數量\',\n                \'年度作業天數\',\n                \'年度理論最低趟數\',\n                \'載運內容\'\n\n            ],\n\n            \'設定及結果\': [\n\n                results[\'transport_tons\'],\n                config[\'truck_capacity\'],\n                config[\'truck_count\'],\n                config[\'work_days\'],\n                results[\'annual_trips\'],\n                config[\'transport_mode\']\n\n            ]\n\n        })\n\n        add_dataframe(report, transport_info)\n\n        report.add_paragraph(\n\n            \'年度理論最低載運趟數＝\'\n            \'年度載運重量÷單車載重，\'\n            \'並無條件進位至整數。\'\n\n        )\n\n        period_map = {\n\n            \'每日\': \'每作業日\',\n            \'每週\': \'每曆週\',\n            \'每月\': \'每曆月\',\n            \'每年\': \'每年\'\n\n        }\n\n        selected_period = period_map[\n            config[\'transport_period\']\n        ]\n\n        report.add_heading(\n            \'8.1 使用者指定載運期間\',\n            level=2\n        )\n\n        add_dataframe(\n\n            report,\n\n            transport[\n                transport[\'載運期間\']\n                == selected_period\n            ].round(2)\n\n        )\n\n        report.add_heading(\n            \'8.2 完整載運需求比較\',\n            level=2\n        )\n\n        add_dataframe(\n            report,\n            transport.round(2)\n        )\n\n        report.add_paragraph(\n\n            \'上述每日、每週及每月趟數為平均需求，\'\n            \'不代表實際整數排班。\'\n            \'實際載運作業仍須考量車輛合法載重、\'\n            \'運輸距離、作業時間及農地施灌日期。\'\n\n        )\n\n\n    # ======================================\n    # 第九章：方案比較\n    # ======================================\n\n    report.add_heading(\n        \'九、原始方案與修改後方案比較\',\n        level=1\n    )\n\n    add_dataframe(\n        report,\n        comparison.round(4)\n    )\n\n    if pd.notna(change_rate):\n\n        report.add_paragraph(\n\n            f\'修改後年度施灌量為\'\n            f\'{modified_tons:,.2f}公噸，\'\n            f\'相較原始方案變化\'\n            f\'{change_rate:+.2f}%。\'\n\n        )\n\n    report.add_paragraph(\n\n        \'在沼液濃度及密度相同的假設下，\'\n        \'年度氮磷及重金屬負荷會隨沼液\'\n        \'投入體積呈線性變化。\'\n\n    )\n\n\n    # ======================================\n    # 第十章：所有圖表及說明\n    # ======================================\n\n    report.add_page_break()\n\n    report.add_heading(\n        \'十、分析圖表及說明\',\n        level=1\n    )\n\n    for i, (\n        fig, title, explanation\n    ) in enumerate(figures, 1):\n\n        if i > 1:\n            report.add_page_break()\n\n        report.add_heading(\n            f\'10.{i} {title}\',\n            level=2\n        )\n\n        add_figure(\n\n            report,\n\n            fig,\n\n            title,\n\n            explanation,\n\n            i\n\n        )\n\n        # 依實際結果增加文字判讀\n        if i == 1:\n\n            report.add_paragraph(\n\n                f\'本次方案年度施灌量由\'\n                f\'{original_tons:,.2f}公噸\'\n                f\'調整為{modified_tons:,.2f}公噸。\'\n\n            )\n\n        elif i == 2:\n\n            exceed_count = int((\n\n                modified[\'depth_status\']\n                == \'超過設定深度\'\n\n            ).sum())\n\n            report.add_paragraph(\n\n                f\'本次共有{exceed_count}筆\'\n                \'農地與作物明細超過設定深度。\'\n                \'未設定上限的明細不納入符合性判定。\'\n\n            )\n\n        elif i == 3:\n\n            report.add_paragraph(\n\n                \'年度施灌次數為各作物施灌明細\'\n                \'的期數與每期次數乘積，\'\n                \'不代表全場不重複的作業日期數。\'\n\n            )\n\n        elif i == 4:\n\n            report.add_paragraph(\n\n                \'修改後總氮輸入量：\'\n                + format_value(\n                    modified[\'TN_load\']\n                    .sum(min_count=1)\n                )\n                + \' kg/year；總磷輸入量：\'\n                + format_value(\n                    modified[\'TP_load\']\n                    .sum(min_count=1)\n                )\n                + \' kg/year。\'\n\n            )\n\n        elif i == 5:\n\n            report.add_paragraph(\n\n                \'修改後銅輸入量：\'\n                + format_value(\n                    modified[\'Cu_load\']\n                    .sum(min_count=1)\n                )\n                + \' kg/year；鋅輸入量：\'\n                + format_value(\n                    modified[\'Zn_load\']\n                    .sum(min_count=1)\n                )\n                + \' kg/year。\'\n\n            )\n\n        elif i == 6:\n\n            valid = land_summary.dropna(\n                subset=[\'TN_area_load\']\n            )\n\n            if not valid.empty:\n\n                highest = valid.loc[\n                    valid[\'TN_area_load\'].idxmax()\n                ]\n\n                report.add_paragraph(\n\n                    f"本次單位面積氮負荷最高者"\n                    f"為農地{highest[\'ID\']}，"\n                    f"其年度氮負荷為"\n                    f"{highest[\'TN_area_load\']:.2f}"\n                    " kg/ha/year。"\n                    "此結果僅代表相對負荷較高，"\n                    "不代表已超過作物需求或法規標準。"\n\n                )\n\n        elif title == \'年度載運需求比較\' and results[\'annual_trips\'] is not None:\n\n            report.add_paragraph(\n\n                f"依目前設定，年度理論最低"\n                f"載運需求為"\n                f"{results[\'annual_trips\']}趟。"\n\n            )\n\n\n    # ======================================\n    # 第十一章：改善建議\n    # ======================================\n\n    report.add_page_break()\n\n    report.add_heading(\n        \'十一、環境工程判讀及改善建議\',\n        level=1\n    )\n\n    for i, advice in enumerate(\n        recommendations, 1\n    ):\n\n        report.add_paragraph(\n            f\'{i}. {advice}\'\n        )\n\n    report.add_heading(\n        \'11.1 後續環境監測建議\',\n        level=2\n    )\n\n    monitoring = pd.DataFrame({\n\n        \'監測對象\': [\n\n            \'沼液\',\n            \'農地土壤\',\n            \'農地土壤\',\n            \'地下水\',\n            \'地下水\',\n            \'施灌作業\'\n\n        ],\n\n        \'監測項目\': [\n\n            \'pH、EC、TN、TP、Cu、Zn\',\n\n            \'pH、EC及含水率\',\n\n            \'銅、鋅及養分濃度\',\n\n            \'氨氮及硝酸鹽氮\',\n\n            \'EC及水位\',\n\n            \'施灌量、日期及降雨紀錄\'\n\n        ],\n\n        \'監測目的\': [\n\n            \'確認沼液水質及肥分變化\',\n\n            \'評估鹽分及水力負荷\',\n\n            \'追蹤長期累積情形\',\n\n            \'追蹤地下水氮污染變化\',\n\n            \'輔助判讀污染傳輸\',\n\n            \'確認實際作業與計畫一致性\'\n\n        ]\n\n    })\n\n    add_dataframe(report, monitoring)\n\n    report.add_paragraph(\n\n        \'實際監測項目、頻率及停止施灌條件，\'\n        \'應依適用法規與核准計畫辦理。\'\n\n    )\n\n\n    # ======================================\n    # 第十二章：假設與限制\n    # ======================================\n\n    report.add_heading(\n        \'十二、分析假設與限制\',\n        level=1\n    )\n\n    limitations = [\n\n        \'本系統使用原始肥分計畫書所提供之資料，\'\n        \'未重新進行實驗室水質檢測。\',\n\n        \'沼液密度由使用者設定，\'\n        \'原始與修改後方案採相同密度比較。\',\n\n        \'原始方案混水比例暫採1：1。\',\n\n        \'原始施灌次數暫解讀為每期施灌次數，\'\n        \'須核對原計畫書欄位定義。\',\n\n        \'各期及各次施灌量暫採平均分配，\'\n        \'未納入作物不同生長階段之肥分需求。\',\n\n        \'同一農地不同作物的年度負荷進行加總，\'\n        \'但尚未模擬同日施灌的疊加水力負荷。\',\n\n        \'尚未納入土壤入滲速率、初始含水率、\'\n        \'降雨、蒸發散及地下水深度。\',\n\n        \'尚未建立不同畜種、處理方式\'\n        \'及各縣市沼液水質資料庫。\',\n\n        \'歷史數值級距不代表法定標準，\'\n        \'符合設定深度亦不代表環境安全。\',\n\n        \'污染物輸入量不等同於土壤累積濃度，\'\n        \'尚未納入作物吸收、淋洗及逕流等機制。\',\n\n        \'載運趟數為理論最低需求，\'\n        \'未納入實際路線、車程及排班限制。\',\n\n        \'本報告僅供情境模擬與決策輔助，\'\n        \'不得直接取代正式肥分使用計畫書\'\n        \'或作為施灌核准依據。\'\n\n    ]\n\n    if results[\'annual_trips\'] is None: limitations=[x for x in limitations if not x.startswith(\'載運趟數\')]\n    for i, limitation in enumerate(\n        limitations, 1\n    ):\n\n        report.add_paragraph(\n            f\'{i}. {limitation}\'\n        )\n\n    report.add_paragraph(\n        \'—— 報告書結束 ——\'\n    )\n\n\n    # ======================================\n    # 6. 儲存 Word 檔案\n    # ======================================\n\n    safe_farm = re.sub(\n        r\'[\\\\/:*?"<>|]\',\n        \'_\',\n        farm\n    )\n\n    output_name = (\n        f\'{safe_farm}_施灌決策分析報告書.docx\'\n    )\n\n    output_name = os.path.join(report_dir, output_name)\n    report.save(output_name)\n\n    return output_name\n\n\n# ==========================================\n# 7. 建立生成及下載按鈕\n# ==========================================\n', D)
exec('\ndef write_dynamic_excel(path, result):\n    from xlsxwriter.utility import xl_col_to_name\n    names={\'original\': \'原始施灌方案\', \'modified\': \'調整後施灌方案\', \'comparison\': \'施灌方案比較\', \'land_summary\': \'農地施灌彙整\', \'transport\': \'載運需求分析\', \'validation\': \'資料檢核\', \'supply_table\': \'廢水供需平衡\', \'soil_table\': \'土壤監測分析\', \'outlier_table\': \'異常值分析\'}\n    cfg=result[\'config\']\n    with pd.ExcelWriter(path,engine=\'xlsxwriter\') as writer:\n        book=writer.book\n        book.set_calc_mode(\'auto\')\n        inputs=book.add_format({\'bg_color\':\'#FFF2CC\'})\n        calc=book.add_format({\'bg_color\':\'#E2EFDA\',\'num_format\':\'0.000000\'})\n        params={\'density\':cfg[\'density\'], **{\'old_\'+k:original_chem.get(k) for k in [\'TN\',\'TP\',\'Cu\',\'Zn\']}, **{\'new_\'+k:cfg[\'chemistry\'].get(k) for k in [\'pH\',\'EC\',\'TN\',\'TP\',\'Cu\',\'Zn\']}, **{k:cfg.get(k) for k in [\'annual_wastewater\',\'daily_wastewater\',\'operation_days\',\'available_ratio\',\'initial_storage\',\'storage_capacity\',\'truck_capacity\',\'truck_count\',\'work_days\',\'transport_mode\']}}\n        if result[\'annual_trips\'] is None:\n            for key in (\'truck_capacity\',\'truck_count\',\'work_days\',\'transport_mode\'): params.pop(key,None)\n        pd.DataFrame(list(params.items()),columns=[\'參數\',\'原始值\']).to_excel(writer,sheet_name=\'原始參數\',index=False)\n        ps=writer.sheets[\'原始參數\']; ps.set_column(\'A:A\',28); ps.set_column(\'B:B\',25,inputs)\n        refs={k:"\'原始參數\'!$B$"+str(i+2) for i,k in enumerate(params)}\n        frames={k:result[k].reset_index(drop=True) for k in [\'original\',\'modified\',\'comparison\',\'land_summary\',\'supply_table\',\'soil_table\',\'transport\',\'outlier_table\',\'validation\']}\n        frames[\'原始農地彙整\']=summarize_land(frames[\'original\'])\n        if not frames[\'outlier_table\'].empty: frames[\'歷史檢測\']=chem_records.reset_index(drop=True)\n        frames[\'分次載運\']=result[\'event_transport\'].reset_index(drop=True)\n        if result[\'annual_trips\'] is None:\n            frames.pop(\'transport\'); frames.pop(\'分次載運\')\n        for k,df in frames.items():\n            if k in [\'supply_table\',\'soil_table\',\'outlier_table\'] and df.empty: continue\n            df.replace(r\'資料不足.*|未設定深度上限|缺少選用檢測值|尚未提供貯存容量\',np.nan,regex=True).to_excel(writer,sheet_name=names.get(k,k),index=False); sh=writer.sheets[names.get(k,k)]; sh.freeze_panes(1,0); sh.set_column(0,len(df.columns)-1,20)\n        def cell(k,c,i): return xl_col_to_name(frames[k].columns.get_loc(c))+str(i+2)\n        def rng(k,c): return "\'"+names.get(k,k)+"\'!"+cell(k,c,0)+\':\'+cell(k,c,len(frames[k])-1)\n        def put(k,c,i,f):\n            v=frames[k].iloc[i][c]; cached=\'\' if pd.isna(v) or (isinstance(v,str) and v==\'未設定深度上限\') else (v.item() if hasattr(v,\'item\') else v)\n            writer.sheets[names.get(k,k)].write_formula(i+1,frames[k].columns.get_loc(c),\'=\'+f,calc,cached)\n        def div(a,b): return f\'IF(AND(ISNUMBER({a}),ISNUMBER({b}),{b}>0),{a}/{b},"")\'\n        def total(k,c):\n            r=rng(k,c); return f\'IF(COUNT({r})=ROWS({r}),SUM({r}),"")\'\n        for k,prefix in [(\'original\',\'old_\'),(\'modified\',\'new_\')]:\n            for i in range(len(frames[k])):\n                a=lambda c:cell(k,c,i)\n                fs={\'area_m2\':a(\'area\')+\'*10000\',\'annual_events\':a(\'period\')+\'*\'+a(\'events\'),\'volume\':div(a(\'tons\'),refs[\'density\']),\'period_volume\':div(a(\'volume\'),a(\'period\')),\'event_volume\':div(a(\'volume\'),a(\'annual_events\')),\'water_volume\':a(\'volume\')+\'*\'+a(\'mix\'),\'mixed_volume\':a(\'volume\')+\'+\'+a(\'water_volume\'),\'event_mixed_volume\':div(a(\'mixed_volume\'),a(\'annual_events\')),\'annual_depth\':f\'IF({a("area_m2")}>0,{a("mixed_volume")}/{a("area_m2")}*1000,"")\',\'event_depth\':f\'IF({a("area_m2")}>0,{a("event_mixed_volume")}/{a("area_m2")}*1000,"")\',\'annual_base_events\':f\'IF(ISNUMBER({a("base_events")}),{a("base_events")}*{a("period")},"")\',\'annual_top_events\':f\'IF(ISNUMBER({a("top_events")}),{a("top_events")}*{a("period")},"")\',\'base_volume\':f\'IF(ISNUMBER({a("annual_base_events")}),{a("annual_base_events")}*{a("event_volume")},"")\',\'top_volume\':f\'IF(ISNUMBER({a("annual_top_events")}),{a("annual_top_events")}*{a("event_volume")},"")\',\'min_events\':f\'IF({a("depth_limit")}>0,ROUNDUP({a("annual_depth")}/{a("depth_limit")},0),"")\',\'min_events_per_period\':f\'IF(ISNUMBER({a("min_events")}),ROUNDUP({a("min_events")}/{a("period")},0),"")\',\'depth_status\':f\'IF({a("depth_limit")}<=0,"",IF({a("event_depth")}>{a("depth_limit")}+0.000000001,"超過設定深度","符合設定深度"))\'}\n                if k==\'modified\': fs[\'top_events\']=a(\'events\')+\'-\'+a(\'base_events\')\n                for p in [\'TN\',\'TP\',\'Cu\',\'Zn\']:\n                    ref=refs[prefix+p]; fs[p+\'_load\']=f\'IF(ISNUMBER({ref}),{ref}*{a("volume")}/1000,"")\'; fs[p+\'_area_load\']=div(a(p+\'_load\'),a(\'area\')); fs[p+\'_event_load\']=div(a(p+\'_load\'),a(\'annual_events\'))\n                fs[\'P2O5_load\']=f\'IF(ISNUMBER({a("TP_load")}),{a("TP_load")}*2.291,"")\'\n                for c,f in fs.items(): put(k,c,i,f)\n        for k,src in [(\'land_summary\',\'modified\'),(\'原始農地彙整\',\'original\')]:\n            for i,row in frames[k].iterrows():\n                a=lambda c:cell(k,c,i)\n                for c in [\'tons\',\'volume\',\'mixed_volume\',\'annual_events\']+[p+\'_load\' for p in [\'TN\',\'TP\',\'Cu\',\'Zn\']]:\n                    rr=rng(src,c); ids=rng(src,\'ID\'); crit=a(\'ID\'); put(k,c,i,f\'IF(COUNTIFS({ids},{crit},{rr},">=0")=COUNTIF({ids},{crit}),SUMIF({ids},{crit},{rr}),"")\')\n                put(k,\'annual_depth\',i,a(\'mixed_volume\')+\'/\'+a(\'area\')+\'/10\')\n                for p in [\'TN\',\'TP\',\'Cu\',\'Zn\']: put(k,p+\'_area_load\',i,div(a(p+\'_load\'),a(\'area\')))\n        k=\'comparison\'\n        for i,c in enumerate([\'tons\',\'volume\',\'mixed_volume\',\'annual_events\',\'event_depth\',\'annual_depth\',\'TN_load\',\'TP_load\',\'Cu_load\',\'Zn_load\']):\n            for col,src in [(\'原始方案\',\'original\'),(\'修改後方案\',\'modified\')]:\n                if i==5: src=\'原始農地彙整\' if src==\'original\' else \'land_summary\'\n                put(k,col,i,\'MAX(\'+rng(src,c)+\')\' if i in [4,5] else total(src,c))\n            a=cell(k,\'原始方案\',i); b=cell(k,\'修改後方案\',i); d=cell(k,\'變化量\',i)\n            put(k,\'變化量\',i,f\'IF(AND(ISNUMBER({a}),ISNUMBER({b})),{b}-{a},"")\'); put(k,\'變化率(%)\',i,f\'IF(AND(ISNUMBER({d}),ISNUMBER({a}),{a}<>0),{d}/{a}*100,"")\')\n        k=\'soil_table\'\n        for i in range(len(frames[k])):\n            a=lambda c:cell(k,c,i)\n            put(k,\'門檻比值\',i,div(a(\'監測值\'),a(\'輸入門檻\'))); r=a(\'門檻比值\'); put(k,\'門檻使用率(%)\',i,f\'IF(ISNUMBER({r}),{r}*100,"")\'); put(k,\'判讀結果\',i,f\'IF(NOT(ISNUMBER({r})),"",IF({a("門檻來源及方法")}="","門檻來源或檢測方法待確認",IF({r}>=1,"達到或超過輸入門檻",IF({r}>=0.8,"接近輸入門檻","低於輸入門檻"))))\')\n        if not frames[\'supply_table\'].empty:\n            k=\'supply_table\'; a=lambda i:cell(k,\'結果\',i)\n            for i,key in [(0,\'annual_wastewater\'),(1,\'available_ratio\'),(8,\'initial_storage\'),(11,\'storage_capacity\')]:\n                r=refs[key]; f=f\'IF(ISNUMBER({r}),{r},"")\'\n                if i==0 and cfg.get(\'supply_mode\')==\'每日廢水產生量\': f=f\'IF(ISNUMBER({refs["daily_wastewater"]}),{refs["daily_wastewater"]}*{refs["operation_days"]},"")\'\n                put(k,\'結果\',i,f)\n            for i,f in {2:f\'IF(ISNUMBER({a(0)}),{a(0)}*{a(1)}/100,"")\',3:total(\'modified\',\'volume\'),4:f\'IF(ISNUMBER({a(2)}),{a(2)}-{a(3)},"")\',5:f\'IF(ISNUMBER({a(4)}),MAX(-{a(4)},0),"")\',6:f\'IF(ISNUMBER({a(4)}),MAX({a(4)},0),"")\',7:f\'IF(AND(ISNUMBER({a(2)}),{a(3)}>0),{a(2)}/{a(3)}*100,"")\',9:f\'IF(AND(ISNUMBER({a(2)}),ISNUMBER({a(8)})),{a(2)}+{a(8)},"")\',10:f\'IF(ISNUMBER({a(9)}),{a(9)}-{a(3)},"")\',12:f\'IF(NOT(ISNUMBER({a(4)})),"",IF({a(4)}<-0.000000001,"年度供應不足",IF({a(4)}>0.000000001,"年度供應有剩餘","年度供需平衡")))\'}.items(): put(k,\'結果\',i,f)\n        if result[\'annual_trips\'] is not None:\n            k=\'分次載運\'\n            for i in range(len(frames[k])):\n                m=lambda c:"\'調整後施灌方案\'!"+cell(\'modified\',c,i); a=lambda c:cell(k,c,i)\n                put(k,\'annual_events\',i,m(\'annual_events\')); put(k,\'單次施灌載運量(t)\',i,f\'({m("tons")}+IF({refs["transport_mode"]}="僅載運沼液",0,{m("water_volume")}))/{m("annual_events")}\'); put(k,\'每次最低載運趟數\',i,f\'ROUNDUP({a("單次施灌載運量(t)")}/{refs["truck_capacity"]},0)\'); put(k,\'年度分次載運趟數\',i,a(\'每次最低載運趟數\')+\'*\'+a(\'annual_events\'))\n            k=\'transport\'; t=f\'SUM({rng("modified","tons")})+IF({refs["transport_mode"]}="僅載運沼液",0,SUM({rng("modified","water_volume")}))\'; trips=f\'SUM({rng("分次載運","年度分次載運趟數")})\'\n            for i,d in enumerate([refs[\'work_days\'],\'52\',\'12\',\'1\']):\n                for c,f in {\'平均載運量(t)\':f\'({t})/{d}\',\'理論最低平均趟數\':f\'ROUNDUP(({t})/{refs["truck_capacity"]},0)/{d}\',\'分次載運平均趟數\':f\'{trips}/{d}\',\'平均每車趟數\':f\'{trips}/{d}/{refs["truck_count"]}\'}.items(): put(k,c,i,f)\n        k=\'outlier_table\'\n        for i,row in frames[k].iterrows():\n            p=row[\'檢測項目\']; a=lambda c:cell(k,c,i); ref=refs[\'new_\'+p]; rr=rng(\'歷史檢測\',p)\n            put(k,\'選用檢測值\',i,f\'IF(ISNUMBER({ref}),{ref},"")\'); put(k,\'參考樣本數\',i,f\'COUNT({rr})\')\n            for c,q in [(\'Q1\',1),(\'Q3\',3)]: put(k,c,i,f\'IF(AND(ISNUMBER({a("選用檢測值")}),{a("參考樣本數")}>=8),QUARTILE({rr},{q}),"")\')\n            for c,f in [(\'IQR下界\',a(\'Q1\')+\'-1.5*(\'+a(\'Q3\')+\'-\'+a(\'Q1\')+\')\'),(\'IQR上界\',a(\'Q3\')+\'+1.5*(\'+a(\'Q3\')+\'-\'+a(\'Q1\')+\')\')]: put(k,c,i,f\'IF(ISNUMBER({a("Q1")}),{f},"")\')\n        if not result[\'depth_table\'].empty:\n            result[\'depth_table\'][[\'ID\',\'crop\',\'event_depth\',\'depth_limit\',\'min_events\',\'min_events_per_period\',\'depth_status\']].to_excel(writer,sheet_name=\'施灌深度判讀\',index=False)\n        write_monitoring_sheets(writer,result.get(\'monitoring_tables\',{}))\n        pd.DataFrame({\'說明\':[\'綠底為公式；原始參數與明細輸入可修改。\',\'資料檢核、部分文字判讀及 Word 為生成時快照，修改後請回網站重新分析。\',\'背景值不是當年度監測值；缺值不補零。\',\'農地彙整面積為原始地籍面積，不重複加總作物面積。\']}).to_excel(writer,sheet_name=\'使用說明\',index=False)\n        writer.sheets[\'使用說明\'].set_column(\'A:A\',100)\n        for font_format in book.formats:\n            font_format.set_font_name(\'DFKai-SB\')\n\ndef web_run_analysis():\n    t=time.perf_counter(); r=run_analysis(show=False); r=filter_analysis(r); return r,time.perf_counter()-t\n\ndef web_generate_reports(result):\n    global report_dir\n    t=time.perf_counter(); report_dir=tempfile.mkdtemp(dir=OUTPUT_DIR)\n    word=generate_report(result)\n    if result.get(\'monitoring_tables\'): append_monitoring_word(word,result[\'monitoring_tables\'])\n    # Apply font after monitoring sections are appended, including headers and tables.\n    doc=Document(word)\n    from docx.oxml.ns import qn\n    from docx.oxml import OxmlElement\n    for part in [doc.part, *[p for p in doc.part.related_parts.values() if p.content_type.endswith((\'header+xml\',\'footer+xml\',\'styles+xml\'))]]:\n        root=part.element\n        for rpr in list(root.iter(qn(\'w:rPr\'))):\n            fonts=rpr.find(qn(\'w:rFonts\'))\n            if fonts is None:\n                fonts=OxmlElement(\'w:rFonts\'); rpr.insert(0,fonts)\n            for key in list(fonts.attrib):\n                if \'theme\' in key.lower(): del fonts.attrib[key]\n            for key in (\'ascii\',\'hAnsi\',\'eastAsia\',\'cs\'): fonts.set(qn(\'w:\'+key),\'DFKai-SB\')\n        for run in root.iter(qn(\'w:r\')):\n            rpr=run.get_or_add_rPr()\n            fonts=rpr.get_or_add_rFonts()\n            for key in (\'ascii\',\'hAnsi\',\'eastAsia\',\'cs\'): fonts.set(qn(\'w:\'+key),\'DFKai-SB\')\n    doc.save(word)\n    excel=os.path.join(report_dir,\'施灌決策計算表.xlsx\')\n    write_dynamic_excel(excel,result)\n    check=pd.DataFrame({\'檢核項目\':[\'Word 檔案可讀\',\'Excel 檔案可讀\'],\'結果\':[\'通過\' if Document(word).paragraphs else \'待確認\',\'通過\' if pd.ExcelFile(excel).sheet_names else \'待確認\']})\n    z=os.path.join(report_dir,\'完整成果.zip\')\n    with zipfile.ZipFile(z,\'w\',zipfile.ZIP_DEFLATED) as f:\n        for p in [word,excel]: f.write(p,os.path.basename(p))\n    return word,excel,z,check,time.perf_counter()-t\n', D)
exec('# ==========================================\n# 第六部分：Gradio 網頁操作介面 V4.0\n# ==========================================\n\nimport gradio as gr\nimport pickle\nimport hashlib\nimport secrets\n\n# ==========================================\n# 1. 系統快取\n# ==========================================\n\nWEB_CACHE = {\n    \'key\': None,\n    \'result\': None,\n    \'reports\': None\n}\n\n\ndef invalidate_cache():\n\n    WEB_CACHE.update({\n        \'key\': None,\n        \'result\': None,\n        \'reports\': None\n    })\n\n\ndef current_key():\n\n    scenario, config = get_settings()\n\n    payload = (\n        source,\n        farm,\n        base,\n        original_chem,\n        chem_records,\n        lands,\n        limits,\n        scenario,\n        config\n    )\n\n    return hashlib.sha256(\n        pickle.dumps(payload)\n    ).hexdigest()\n\n\n# ==========================================\n# 2. 上傳肥分計畫書\n# ==========================================\n\ndef upload_plan(file_path):\n\n    global web_scenario, web_config\n\n    invalidate_cache()\n\n    web_scenario = None\n    web_config = None\n\n    try:\n\n        load_plan(file_path)\n\n        land_df = prepare_web_land()\n        soil_df = prepare_web_soil()\n\n        summary = pd.DataFrame({\n            \'項目\': [\n                \'畜牧場名稱\',\n                \'農地筆數\',\n                \'農地總面積(ha)\',\n                \'年度施灌量(t)\'\n            ],\n            \'數值\': [\n                farm,\n                len(lands),\n                sum(\n                    float(x[\'面積\'])\n                    for x in lands.values()\n                ),\n                base[\'tons\'].sum()\n            ]\n        })\n\n        values = [\n            optional_value(chem.get(k))\n            for k in CHEM_KEYS\n        ]\n\n        return (\n            f\'成功讀取：{farm}\',\n            summary,\n            land_df,\n            soil_df,\n            *values,\n            \'請確認參數後按下儲存\',\n            None,\n            None,\n            None\n        )\n\n    except Exception as e:\n\n        raise gr.Error(str(e))\n\n\n# ==========================================\n# 3. 儲存參數\n# ==========================================\n\ndef save_parameters(*args):\n\n    try:\n\n        message = save_web_settings(*args)\n\n        return (\n            message,\n            None,\n            None,\n            None\n        )\n\n    except Exception as e:\n\n        raise gr.Error(str(e))\n\n\n# ==========================================\n# 4. 分析及快取\n# ==========================================\n\ndef obtain_analysis():\n\n    key = current_key()\n\n    if (\n        WEB_CACHE[\'key\'] == key\n        and WEB_CACHE[\'result\'] is not None\n    ):\n\n        return WEB_CACHE[\'result\'], True, 0\n\n    result, elapsed = web_run_analysis()\n\n    WEB_CACHE.update({\n        \'key\': key,\n        \'result\': result,\n        \'reports\': None\n    })\n\n    return result, False, elapsed\n\n\ndef analyze_web(*args):\n\n    try:\n\n        save_web_settings(*args)\n\n        r, cached, elapsed = obtain_analysis()\n\n        message = (\n            \'已使用快取分析成果\'\n            if cached\n            else f\'分析完成，耗時 {elapsed:.2f} 秒\'\n        )\n\n        figures = r.get(\'figures\', [])\n\n        gallery = []\n\n        for i, (fig, title, explanation) in enumerate(\n            figures\n        ):\n\n            path = os.path.join(\n                OUTPUT_DIR,\n                f\'{current_key()}_{i}.png\'\n            )\n\n            if not os.path.exists(path):\n\n                fig.savefig(\n                    path,\n                    dpi=150,\n                    bbox_inches=\'tight\'\n                )\n\n            gallery.append(\n                (path, title)\n            )\n\n        return (\n            message,\n            r[\'comparison\'],\n            gr.update(value=r[\'supply_table\'],visible=not r[\'supply_table\'].empty),\n            r[\'land_summary\'],\n            gr.update(value=r[\'soil_table\'],visible=not r[\'soil_table\'].empty),\n            gr.update(value=r[\'transport\'], visible=not r[\'transport\'].empty),\n            gr.update(value=r[\'outlier_table\'],visible=not r[\'outlier_table\'].empty),\n            r[\'validation\'],\n            \'\\n\\n\'.join(\n                r[\'recommendations\']\n            ),\n            gallery,\n            None,\n            None,\n            None\n        )\n\n    except Exception as e:\n\n        raise gr.Error(str(e))\n\n\n# ==========================================\n# 5. 報告生成\n# ==========================================\n\ndef export_web(*args):\n\n    try:\n\n        save_web_settings(*args)\n\n        r, cached, elapsed = obtain_analysis()\n\n        if WEB_CACHE[\'reports\'] is None:\n\n            WEB_CACHE[\'reports\'] = (\n                web_generate_reports(r)\n            )\n\n            message = \'報告生成完成\'\n\n        else:\n\n            message = \'已使用既有報告成果\'\n\n        (\n            word_file,\n            excel_file,\n            zip_file,\n            check,\n            report_time\n        ) = WEB_CACHE[\'reports\']\n\n        return (\n            message,\n            word_file,\n            excel_file,\n            zip_file,\n            check\n        )\n\n    except Exception as e:\n\n        raise gr.Error(str(e))\n\n\n# ==========================================\n# 6. 網頁外觀\n# ==========================================\n\nCSS = """\n.gradio-container {\n    max-width: 1400px !important;\n    margin: auto !important;\n}\n\n#system-header {\n    background: #286B57;\n    color: white;\n    padding: 28px;\n    border-radius: 15px;\n    margin-bottom: 20px;\n}\n\n#system-header h1 {\n    color: white;\n}\n\nfooter {\n    display: none !important;\n}\n"""\n\n\n# ==========================================\n# 7. 建立操作網頁\n# ==========================================\n\n', D)

PLAN_FIELDS=[['申請人', ''], ['縣市', ''], ['畜牧場', ''], ['畜種', '豬'], ['處理方式', '厭氧發酵'], ['檢測單位', ''], ['採樣日期', ''], ['歷史級距', '否'], ['2', ''], ['2_days', ''], ['4', ''], ['4_other', ''], ['5', ''], ['6', ''], ['7_choices', ''], ['7_total', ''], ['7_days_1', ''], ['7_days_2', ''], ['7_days_3', ''], ['8_1', ''], ['8_2', ''], ['8_3', ''], ['輸送方式', '3'], ['p_inch', ''], ['p_hp', ''], ['p_vol', ''], ['t_cnt', ''], ['t_max', ''], ['t_tank', ''], ['s_cnt', '1'], ['s_max', '17'], ['s_tank', '14'], ['計算載重(t)', '14'], ['載運頻率', '1'], ['上游氨氮', ''], ['下游氨氮', '']]
DECISION_UI='with gr.Tab("03｜施灌決策輔助"):\n    with gr.Tabs():\n\n        # ==================================\n        # 第一頁：資料上傳\n        # ==================================\n\n        with gr.Tab(\'01｜資料上傳\'):\n\n            gr.Markdown(\n                \'## 上傳原始肥分計畫書\'\n            )\n\n            plan_source = gr.Radio([\'自行上傳肥分計畫書\',\'沿用第一部分生成的肥分計畫書\'],value=\'自行上傳肥分計畫書\',label=\'肥分計畫書來源\')\n            active_plan = gr.State(None)\n            plan_file = gr.File(\n                label=\'肥分計畫書\',\n                file_types=[\'.docx\'],\n                type=\'filepath\'\n            )\n\n            upload_button = gr.Button(\n                \'讀取肥分計畫書\',\n                variant=\'primary\'\n            )\n\n            upload_status = gr.Textbox(\n                label=\'資料讀取狀態\',\n                interactive=False\n            )\n\n            summary_table = gr.Dataframe(\n                label=\'畜牧場基本資料\',\n                interactive=False\n            )\n\n        # ==================================\n        # 第二頁：參數設定\n        # ==================================\n\n        with gr.Tab(\'02｜參數設定\'):\n\n            with gr.Accordion(\n                \'畜牧場基本資料\',\n                open=True\n            ):\n\n                with gr.Row():\n\n                    county = gr.Dropdown(\n                        COUNTY_CHOICES,\n                        value=None, allow_custom_value=True,\n                        label=\'縣市（自動讀取，可修改或手動輸入）\'\n                    )\n\n                    animal = gr.Dropdown(\n                        [\'未確認\', \'豬\', \'牛\', \'其他\'],\n                        value=\'未確認\',\n                        label=\'畜牧種類\'\n                    )\n\n                    treatment = gr.Dropdown(\n                        [\n                            \'未確認\',\n                            \'厭氧發酵（未曝氣）\',\n                            \'厭氧發酵後曝氣\',\n                            \'曝氣處理\',\n                            \'其他\'\n                        ],\n                        value=\'未確認\',\n                        label=\'處理方式\'\n                    )\n\n                density = gr.Number(\n                    value=1,\n                    label=\'沼液密度(t/m³)\'\n                )\n\n                show_ranges = gr.Checkbox(\n                    value=True,\n                    label=\'呈現歷年沼液數值級距\'\n                )\n\n            with gr.Accordion(\n                \'沼液檢測資料\',\n                open=True\n            ):\n\n                with gr.Row():\n\n                    ph = gr.Number(label=\'酸鹼值（pH）\')\n                    ec = gr.Number(label=\'導電度（μS/cm）\')\n\n                with gr.Row():\n\n                    tn = gr.Number(label=\'總氮（mg/L）\')\n                    tp = gr.Number(label=\'總磷（mg/L）\')\n\n                with gr.Row():\n\n                    cu = gr.Number(label=\'銅（mg/L）\')\n                    zn = gr.Number(label=\'鋅（mg/L）\')\n\n            with gr.Accordion(\n                \'農地施灌參數\',\n                open=False\n            ):\n\n                gr.Markdown("""\n                可修改施灌量、期數、施灌次數、\n                基肥次數、土壤質地、混水比例及深度上限。\n\n                請勿修改原始農地編號、作物及面積。\n                """)\n\n                land_table = gr.Dataframe(\n                    label=\'農地施灌設定\',\n                    type=\'pandas\',\n                    datatype=\'str\',\n                    interactive=True\n                )\n\n            with gr.Accordion(\n                \'土壤污染監測\',\n                open=False\n            ):\n\n                soil_excel_file = gr.File(label=\'歷年土壤監測 Excel\',file_types=[\'.xlsx\'],type=\'filepath\')\n                soil_import_button = gr.Button(\'自動配對並匯入土壤資料\',variant=\'primary\')\n                soil_import_status = gr.Textbox(label=\'匯入結果\',interactive=False)\n                soil_preview = gr.Dataframe(label=\'背景值及年度監測比較\',interactive=False,visible=False)\n                soil_table = gr.State(None)\n                soil_display = gr.Dataframe(label=\'決策參考資料（年度優先，背景僅供基準）\', interactive=False, visible=False)\n\n\n            with gr.Accordion(\'地下水污染監測\',open=False):\n                gw_file=gr.File(label=\'歷年地下水監測 Excel\',file_types=[\'.xlsx\'],type=\'filepath\')\n                gw_button=gr.Button(\'自動匯入及分析地下水\')\n                gw_status=gr.Textbox(label=\'匯入狀態\',interactive=False)\n                gw_table=gr.Dataframe(label=\'地下水監測判讀\',interactive=False)\n                gw_compare=gr.Dataframe(label=\'上下游比較\',interactive=False)\n                gw_download=gr.File(label=\'地下水公式分析 Excel\')\n\n            with gr.Accordion(\n                \'廢水供需平衡設定\',\n                open=False\n            ):\n\n                supply_template=gr.File(value=make_supply_template(),label=\'下載廢水資料範本\',interactive=False)\n                supply_file=gr.File(label=\'上傳廢水資料 Excel\',file_types=[\'.xlsx\'],type=\'filepath\')\n                supply_import=gr.Button(\'自動匯入廢水資料\')\n                supply_status=gr.Textbox(label=\'匯入狀態\',interactive=False)\n                supply_mode = gr.Dropdown(\n                    [\n                        \'尚無資料\',\n                        \'每日廢水產生量\',\n                        \'年度廢水產生量\'\n                    ],\n                    value=\'尚無資料\',\n                    label=\'廢水資料輸入方式\'\n                )\n\n                with gr.Row():\n\n                    daily_wastewater = gr.Number(\n                        label=\'每日廢水量(m³／日)\'\n                    )\n\n                    annual_wastewater = gr.Number(\n                        label=\'年度廢水量(m³／年)\'\n                    )\n\n                with gr.Row():\n\n                    operation_days = gr.Number(\n                        value=365,\n                        label=\'年度運作天數\'\n                    )\n\n                    available_ratio = gr.Slider(\n                        0, 100,\n                        value=100,\n                        label=\'可供施灌比例(%)\'\n                    )\n\n                with gr.Row():\n\n                    storage_capacity = gr.Number(\n                        label=\'貯存容量(m³)\'\n                    )\n\n                    initial_storage = gr.Number(\n                        label=\'期初存量(m³)\'\n                    )\n\n            with gr.Accordion(\n                \'車輛載運設定\',\n                open=False\n            ):\n\n                transport_mode = gr.Dropdown(\n                    [\n                        \'不進行車輛載運分析\',\n                        \'僅載運沼液\',\n                        \'載運混水後液體\'\n                    ],\n                    value=\'不進行車輛載運分析\',\n                    label=\'載運方式\'\n                )\n\n                with gr.Row(visible=False) as transport_fields:\n\n                    truck_capacity = gr.Number(\n                        value=14,\n                        label=\'單車載重(t)\'\n                    )\n\n                    truck_count = gr.Number(\n                        value=1,\n                        label=\'車輛數量\'\n                    )\n\n                    work_days = gr.Number(\n                        value=120,\n                        label=\'年度作業天數\'\n                    )\n\n                transport_period = gr.Dropdown(\n                    [\n                        \'每日\',\n                        \'每週\',\n                        \'每月\',\n                        \'每年\'\n                    ],\n                    value=\'每月\',\n                    label=\'載運統計期間\', visible=False\n                )\n\n            transport_mode.change(lambda m: (gr.update(visible=m!=\'不進行車輛載運分析\'), gr.update(visible=m!=\'不進行車輛載運分析\')), transport_mode, [transport_fields, transport_period])\n\n            save_button = gr.Button(\n                \'儲存所有參數\',\n                variant=\'primary\'\n            )\n\n            save_status = gr.Textbox(\n                label=\'設定狀態\',\n                interactive=False\n            )\n\n        # ==================================\n        # 第三頁：環境工程分析\n        # ==================================\n\n        with gr.Tab(\'03｜決策分析\'):\n\n            analysis_button = gr.Button(\n                \'執行完整環境工程分析\',\n                variant=\'primary\'\n            )\n\n            analysis_status = gr.Textbox(\n                label=\'分析狀態\',\n                interactive=False\n            )\n\n            with gr.Accordion(\'方案比較\', visible=False) as comparison_section:\n\n                comparison_output = gr.Dataframe(\n                    interactive=False\n                )\n\n            with gr.Accordion(\'廢水供需平衡\', visible=False) as supply_section:\n\n                supply_output = gr.Dataframe(\n                    interactive=False\n                )\n\n            with gr.Accordion(\'農地污染物負荷\', visible=False) as land_section:\n\n                land_output = gr.Dataframe(\n                    interactive=False\n                )\n\n            with gr.Accordion(\'土壤污染判讀\', visible=False) as soil_section:\n\n                soil_output = gr.Dataframe(\n                    interactive=False\n                )\n\n            with gr.Accordion(\'載運需求\', visible=False) as transport_section:\n\n                transport_output = gr.Dataframe(\n                    visible=False, interactive=False\n                )\n\n            with gr.Accordion(\'歷史異常值檢核\', visible=False) as history_section:\n\n                outlier_output = gr.Dataframe(\n                    interactive=False\n                )\n\n            with gr.Accordion(\'數值檢核\', visible=False) as validation_section:\n\n                validation_output = gr.Dataframe(\n                    interactive=False\n                )\n\n            with gr.Accordion(\'工程改善建議\', visible=False) as recommendation_section:\n\n                recommendation_output = gr.Textbox(\n                    lines=12,\n                    interactive=False\n                )\n\n            with gr.Accordion(\'完整分析圖表\', visible=False) as charts_section:\n\n                chart_gallery = gr.Gallery(\n                    label=\'環境工程分析圖表\',\n                    columns=2,\n                    height=\'auto\'\n                )\n\n        # ==================================\n        # 第四頁：報告下載\n        # ==================================\n\n        with gr.Tab(\'04｜成果下載\'):\n\n            gr.Markdown(\n                \'## Word、Excel及完整分析成果\'\n            )\n\n            report_button = gr.Button(\n                \'生成完整分析報告\',\n                variant=\'primary\'\n            )\n\n            report_status = gr.Textbox(\n                label=\'報告生成狀態\',\n                interactive=False\n            )\n\n            word_download = gr.File(\n                label=\'Word施灌決策分析報告書\'\n            )\n\n            excel_download = gr.File(\n                label=\'Excel施灌決策計算表\'\n            )\n\n            zip_download = gr.File(\n                label=\'ZIP完整分析成果\'\n            )\n\n            export_check = gr.Dataframe(\n                label=\'輸出數值一致性檢核\',\n                interactive=False\n            )\n\n    # ======================================\n    # 8. 所有參數元件\n    # ======================================\n\n    parameter_inputs = [\n\n        land_table,\n        soil_table,\n\n        county,\n        animal,\n        treatment,\n        density,\n\n        ph,\n        ec,\n        tn,\n        tp,\n        cu,\n        zn,\n\n        supply_mode,\n        daily_wastewater,\n        annual_wastewater,\n        operation_days,\n        available_ratio,\n        storage_capacity,\n        initial_storage,\n\n        truck_capacity,\n        truck_count,\n        work_days,\n        transport_period,\n        transport_mode,\n\n        show_ranges\n    ]\n\n    # ======================================\n    # 9. 綁定上傳功能\n    # ======================================\n\n    load_event = upload_button.click(\n\n        fn=chinese_upload,\n\n        inputs=[plan_file,plan_source,shared_plan],\n\n        outputs=[\n            upload_status,\n            summary_table,\n            land_table,\n            soil_table,\n            ph,\n            ec,\n            tn,\n            tp,\n            cu,\n            zn,\n            save_status,\n            word_download,\n            excel_download,\n            zip_download,\n            active_plan,\n            county, animal, treatment\n        ],\n\n        concurrency_id=\'system\',\n        concurrency_limit=1\n    )\n\n    # ======================================\n    # 10. 綁定儲存功能\n    # ======================================\n\n    save_button.click(\n\n        fn=chinese_input(save_parameters),\n\n        inputs=parameter_inputs,\n\n        outputs=[\n            save_status,\n            word_download,\n            excel_download,\n            zip_download\n        ],\n\n        concurrency_id=\'system\',\n        concurrency_limit=1\n    )\n\n    # ======================================\n    # 11. 綁定分析功能\n    # ======================================\n\n    analysis_button.click(\n\n        fn=chinese_input(analyze_with_monitoring),\n\n        inputs=parameter_inputs,\n\n        outputs=[\n            analysis_status,\n            comparison_output,\n            supply_output,\n            land_output,\n            soil_output,\n            transport_output,\n            outlier_output,\n            validation_output,\n            recommendation_output,\n            chart_gallery,\n            word_download,\n            excel_download,\n            zip_download, soil_section, history_section, comparison_section, supply_section, land_section, transport_section, validation_section, recommendation_section, charts_section\n        ],\n\n        concurrency_id=\'system\',\n        concurrency_limit=1\n    )\n\n    # ======================================\n    # 12. 綁定報告功能\n    # ======================================\n\n    report_button.click(\n\n        fn=chinese_input(export_web),\n\n        inputs=parameter_inputs,\n\n        outputs=[\n            report_status,\n            word_download,\n            excel_download,\n            zip_download,\n            export_check\n        ],\n\n        concurrency_id=\'system\',\n        concurrency_limit=1\n    )\n\n\n\n    soil_import_button.click(fn=import_soil_monitoring,inputs=[soil_excel_file,active_plan],outputs=[soil_table,soil_import_status,soil_preview,soil_display],concurrency_id=\'system\',concurrency_limit=1)\n    soil_excel_file.upload(fn=import_soil_monitoring,inputs=[soil_excel_file,active_plan],outputs=[soil_table,soil_import_status,soil_preview,soil_display],concurrency_id=\'system\',concurrency_limit=1)\n    soil_excel_file.clear(clear_soil_monitoring,[],[soil_table,soil_import_status,soil_preview,soil_display],concurrency_id=\'system\',concurrency_limit=1)\n    load_event.success(lambda: tuple(gr.update(visible=False) for _ in range(9)),[],[soil_section,history_section, comparison_section, supply_section, land_section, transport_section, validation_section, recommendation_section, charts_section],concurrency_id=\'system\',concurrency_limit=1)\n\n    gw_button.click(import_groundwater,[gw_file,active_plan],[gw_status,gw_table,gw_compare,gw_download],concurrency_id=\'system\',concurrency_limit=1)\n    supply_import.click(import_supply,[supply_file,active_plan],[supply_mode,daily_wastewater,annual_wastewater,operation_days,available_ratio,storage_capacity,initial_storage,supply_status],concurrency_id=\'system\',concurrency_limit=1)\n    supply_file.upload(import_supply,[supply_file,active_plan],[supply_mode,daily_wastewater,annual_wastewater,operation_days,available_ratio,storage_capacity,initial_storage,supply_status],concurrency_id=\'system\',concurrency_limit=1)\n    load_event.success(lambda: (gr.update(value=None,visible=False),gr.update(value=None,visible=False),None,\'\',None,\'\',None,None,None,None,\'尚無資料\',None,None,365,100,None,None,\'\'),[],[soil_display,soil_preview,soil_excel_file,soil_import_status,gw_file,gw_status,gw_table,gw_compare,gw_download,supply_file,supply_mode,daily_wastewater,annual_wastewater,operation_days,available_ratio,storage_capacity,initial_storage,supply_status],concurrency_id=\'system\',concurrency_limit=1)\n\n    plan_source.change(lambda mode: gr.update(visible=mode==\'自行上傳肥分計畫書\'),plan_source,plan_file)\n    plan_source.change(lambda: \'來源已變更；請按讀取肥分計畫書。未重新讀取前仍使用上次成功讀取的資料。\',[],upload_status)\n    plan_file.change(lambda: \'請按讀取肥分計畫書以套用新檔案。\',[],upload_status)\n'
# 土壤監測 Excel 匯入（雲林縣總表格式）

def set_environment_word_kai(path):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    doc = Document(path)
    # Apply to styles and all existing text runs, including headers and tables.
    for root in [doc.styles.element, doc.part.element] + [part.element for part in doc.part.related_parts.values() if part.content_type.endswith(('header+xml', 'footer+xml'))]:
        for el in root.iter(qn('w:r')):
            el.get_or_add_rPr()
        for el in root.iter(qn('w:style')):
            el.get_or_add_rPr()
        for rp in root.iter(qn('w:rPr')):
            fonts = rp.find(qn('w:rFonts'))
            if fonts is None:
                fonts = OxmlElement('w:rFonts'); rp.insert(0, fonts)
            for key in list(fonts.attrib):
                if key.lower().endswith('theme'):
                    del fonts.attrib[key]
            for key in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                fonts.set(qn('w:' + key), 'DFKai-SB')
    doc.save(path)


def import_soil_monitoring(excel_path, plan_path, mode):
    if not excel_path or not plan_path or 'lands' not in D:
        raise gr.Error('請先讀取肥分計畫書，再上傳土壤 Excel')
    def norm(v):
        return '' if pd.isna(v) else re.sub(r'\s+', '', str(v)).replace('台','臺')
    def parcel(v):
        return re.sub(r'\.0+$', '', norm(v).replace('地號',''))
    def number(v):
        try:
            x=float(str(v).replace(',',''))
            return x if np.isfinite(x) and x>=0 else np.nan
        except (ValueError,TypeError):
            return np.nan
    doc=Document(plan_path)
    farm, _, lands, *_=D['parse'](doc)
    if farm!=D['farm'] or lands!=D['lands']:
        raise gr.Error('計畫書已變更，請重新讀取')
    locations={}
    for table in doc.tables:
        rows=[[c.text.strip() for c in r.cells] for r in table.rows]
        if '地號' in ' '.join(rows[0]) and '質地' in ' '.join(rows[0]):
            for r in rows[1:]:
                if r[0] in lands:
                    locations[r[0]]=(norm(r[2]),norm(r[3]),parcel(r[4]))
    df=pd.read_excel(excel_path,sheet_name='總表')
    required=['畜牧場名稱','檢測項目','鄉鎮','地段','地號','項目','停灌標準','背景值','115年監測值']
    if not set(required)<=set(df.columns):
        raise gr.Error('Excel 欄位不符：'+ '、'.join(set(required)-set(df.columns)))
    df=df[df['畜牧場名稱'].map(norm)==re.sub(r'^雲林縣','',norm(farm))]
    if df.empty: raise ValueError('找不到該畜牧場監測資料：'+repr(farm))
    result=D['prepare_web_soil'](); preview=[]; count=0
    for i,row in result.iterrows():
        lid=row['ID']; result.at[i,'point']='未找到對應監測點'
        if lid not in locations: continue
        town,section,no=locations[lid]
        m=df[(df['鄉鎮'].map(norm)==town)&(df['地段'].map(norm)==section)&(df['地號'].map(parcel)==no)]
        if m.empty: continue
        points=m['檢測項目'].dropna().unique()
        if len(points)!=1:
            result.at[i,'point']='多監測點，需人工確認'; continue
        count+=1; result.at[i,'point']=str(points[0]); result.at[i,'date']=mode+'（採樣日期未提供）'
        result.at[i,'limit_source']='雲林縣土壤監測總表；檔列停灌標準，方法待確認；'+mode
        for key,label in [('Cu','銅'),('Zn','鋅'),('EC','導電度')]:
            rec=m[m['項目'].map(norm)==label]
            if len(rec)!=1: continue
            r=rec.iloc[0]; v=number(r[mode]); lim=number(r['停灌標準'])
            result.at[i,key]=v; result.at[i,key+'_limit']=lim
            preview.append({'農地':lid,'地段':section,'地號':no,'監測點':points[0],'指標':key,'背景值':number(r['背景值']),'115年監測值':number(r['115年監測值']),'停灌標準':lim,'門檻使用率(%)':v/lim*100 if pd.notna(v) and pd.notna(lim) and lim>0 else np.nan})
    message=f'{farm}：配對 {count}/{len(result)} 筆農地。來源：{mode}。背景值不代表目前污染狀況；缺值不補零。'
    D.setdefault('monitoring_sources',{})['soil']=excel_path
    D['invalidate_cache']()
    return result,message,pd.DataFrame(preview).dropna(axis=1,how="all").fillna("")
D['import_soil_monitoring']=import_soil_monitoring

# 地下水與廢水資料匯入：獨立資料來源，不混用
SUPPLY_COLS=['畜牧場名稱','每日廢水量(m³/day)','年度廢水量(m³/year)','年度運作天數','可供施灌比例(%)','貯存容量(m³)','期初存量(m³)']
def farm_key(v):
    return re.sub(r'^雲林縣','',re.sub(r'\s+','',str(v)).replace('台','臺'))
def selected_farm(plan):
    if not plan or 'farm' not in D: raise gr.Error('請先讀取肥分計畫書')
    f,_,lands,*_=D['parse'](Document(plan))
    if f!=D['farm'] or lands!=D['lands']: raise gr.Error('請重新讀取目前計畫書')
    return f

def make_supply_template():
    path=os.path.join(OUTPUT_DIR,'廢水供需匯入範本.xlsx')
    with pd.ExcelWriter(path,engine='xlsxwriter') as w:
        pd.DataFrame(columns=SUPPLY_COLS).to_excel(w,sheet_name='廢水資料',index=False)
        w.sheets['廢水資料'].set_column('A:G',26)
        pd.DataFrame({'說明':['每家畜牧場一列；名稱須與計畫書一致。','每日或年度廢水量至少填一項；每日模式必填運作天數。','可供施灌比例必填，使用0至100數字。','貯存容量及期初存量可留空，不代表零。','若同時填每日與年度量，須一致。']}).to_excel(w,sheet_name='說明',index=False)
        w.sheets['說明'].set_column('A:A',90)
    return path

def import_supply(path,plan):
    f=selected_farm(plan)
    if not path: raise gr.Error('請上傳廢水資料 Excel')
    df=pd.read_excel(path,sheet_name='廢水資料')
    if not set(SUPPLY_COLS)<=set(df): raise gr.Error('請使用廢水匯入範本欄位')
    m=df[df[SUPPLY_COLS[0]].map(farm_key)==farm_key(f)]
    if len(m)!=1: raise gr.Error('須有且僅有一筆相符畜牧場資料')
    daily,annual,days,ratio,capacity,opening=[D['optional_value'](m.iloc[0][c]) for c in SUPPLY_COLS[1:]]
    if ratio is None or ratio>100: raise gr.Error('請填寫0至100的可供施灌比例')
    if days is not None and (days<1 or days>366 or days%1): raise gr.Error('運作天數須為1至366整數')
    if daily is not None:
        if days is None: raise gr.Error('每日模式必須提供運作天數')
        if annual is not None and not math.isclose(annual,daily*days,rel_tol=1e-6): raise gr.Error('每日與年度廢水量不一致')
        annual=daily*days; mode='每日廢水產生量'
    elif annual is not None: mode='年度廢水產生量'
    else: raise gr.Error('缺少廢水量')
    if capacity is not None and opening is not None and opening>capacity: raise gr.Error('期初存量超過容量')
    return mode,daily,annual,days if days is not None else 365,ratio,capacity,opening,f'{f}：匯入成功。年度模式未提供運作天數時，介面保留365（不參與年度量計算）。'

def groundwater_data(path,f):
    df=pd.read_excel(path,sheet_name='總表')
    cols=['畜牧場名稱','檢測項目','鄉鎮','地段','地號','項目','停灌標準','背景值','115年監測值','經度','緯度']
    if not set(cols)<=set(df): raise ValueError('地下水總表欄位不符')
    m=df.loc[df['畜牧場名稱'].map(farm_key)==farm_key(f),cols].copy()
    if m.empty: raise ValueError('找不到畜牧場地下水資料')
    for c in ['停灌標準','背景值','115年監測值']:
        m[c]=pd.to_numeric(m[c],errors='coerce'); m.loc[m[c]<0,c]=np.nan
    m=m.reset_index(drop=True)
    m['背景變化率(%)']=(m['115年監測值']-m['背景值'])/m['背景值'].where(m['背景值']>0)*100
    m['門檻使用率(%)']=m['115年監測值']/m['停灌標準'].where(m['停灌標準']>0)*100
    m['判讀']=np.where(m['門檻使用率(%)'].isna(),'監測值或門檻不足',np.where(m['門檻使用率(%)']>=100,'達到或超過檔列門檻','低於檔列門檻'))
    pairs=[]
    for item,g in m.groupby('項目'):
        u=g.index[g['檢測項目']=='上游'].tolist(); d=g.index[g['檢測項目']=='下游'].tolist()
        if len(u)==len(d)==1:
            a,b=u[0],d[0]; x,y=m.loc[a,'115年監測值'],m.loc[b,'115年監測值']; pairs.append([item,a,b,x,y,y-x,(y-x)/x*100 if pd.notna(x) and x>0 else np.nan])
    return m,pairs

def import_groundwater(path,plan):
    f=selected_farm(plan)
    if not path: raise gr.Error('請上傳地下水 Excel')
    m,pairs=groundwater_data(path,f)
    compare=pd.DataFrame([ [x[0],*x[3:]] for x in pairs],columns=['項目','上游監測值','下游監測值','上下游差值','變化率(%)'])
    dest=os.path.join(tempfile.mkdtemp(dir=OUTPUT_DIR),'地下水監測公式分析.xlsx')
    with pd.ExcelWriter(dest,engine='xlsxwriter') as w:
        m.to_excel(w,sheet_name='監測資料',index=False); compare.to_excel(w,sheet_name='上下游比較',index=False)
        fmt=w.book.add_format({'bg_color':'#E2EFDA','num_format':'0.00'})
        sh=w.sheets['監測資料']; sh.set_column('A:N',20); sh.freeze_panes(1,0)
        def cache(v): return '' if pd.isna(v) else v
        for i,r in m.iterrows():
            j=i+2
            for col,formula in [(11,f'=IF(AND(ISNUMBER(I{j}),ISNUMBER(H{j}),H{j}>0),(I{j}-H{j})/H{j}*100,"")'),(12,f'=IF(AND(ISNUMBER(I{j}),ISNUMBER(G{j}),G{j}>0),I{j}/G{j}*100,"")')]:
                sh.write_formula(i+1,col,formula,fmt,cache(r.iloc[col]))
            sh.write_formula(i+1,13,f'=IF(NOT(ISNUMBER(M{j})),"監測值或門檻不足",IF(M{j}>=100,"達到或超過檔列門檻","低於檔列門檻"))',None,r['判讀'])
        sh=w.sheets['上下游比較']; sh.set_column('A:E',24)
        for i,(_,a,b,x,y,diff,rate) in enumerate(pairs):
            j=i+2
            for col,k,v in [(1,a,x),(2,b,y)]:
                ref=f"'監測資料'!I{k+2}"; sh.write_formula(i+1,col,f'=IF(ISNUMBER({ref}),{ref},"")',fmt,cache(v))
            sh.write_formula(i+1,3,f'=IF(AND(ISNUMBER(B{j}),ISNUMBER(C{j})),C{j}-B{j},"")',fmt,cache(diff))
            sh.write_formula(i+1,4,f'=IF(AND(ISNUMBER(D{j}),B{j}>0),D{j}/B{j}*100,"")',fmt,cache(rate))
        pd.DataFrame({'說明':['綠底為公式；缺值保留空白。','背景值非當年度監測值。','門檻為來源檔所列，檢測方法及適用性待確認。','上下游差異不能單獨證明污染來源；多監測點不任意配對。']}).to_excel(w,sheet_name='說明',index=False)
        w.sheets['說明'].set_column('A:A',90)
    return f'{f}：讀取{len(m)}筆監測紀錄；115年缺值不補零。',m,compare,dest

D.update({k:globals()[k] for k in ["make_supply_template","import_supply","import_groundwater"]})
# 使用 Gradio 原生配色，不強制白色背景。
def select_plan(uploaded, mode, shared):
    path = shared if mode == '沿用第一部分生成的肥分計畫書' else uploaded
    if isinstance(path, dict): path = path.get("path")
    if not path or not os.path.isfile(path):
        raise gr.Error('請先在第一部分生成肥分計畫書' if mode == '沿用第一部分生成的肥分計畫書' else '請先上傳 Word 肥分計畫書')
    return path


COUNTY_CHOICES = ['臺北市','新北市','基隆市','桃園市','新竹市','新竹縣','苗栗縣','臺中市','彰化縣','南投縣','雲林縣','嘉義市','嘉義縣','臺南市','高雄市','屏東縣','宜蘭縣','花蓮縣','臺東縣','澎湖縣','金門縣','連江縣']

def normalize_county(value):
    v=str(value or '').strip().replace('台','臺')
    if v in COUNTY_CHOICES: return v
    matches=[c for c in COUNTY_CHOICES if c[:-1]==v]
    return matches[0] if len(matches)==1 else None

def detect_plan_county(doc):
    found=set()
    for p in doc.paragraphs[:25]:
        m=re.match(r'^\s*[-－–—]\s*([^\s]+)',p.text)
        if m:
            v=normalize_county(m.group(1))
            if v: found.add(v)
        m=re.match(r'^\s*(?:所在縣市|畜牧場所在縣市|縣市)\s*[:：]\s*(\S+)',p.text)
        if m:
            v=normalize_county(m.group(1))
            if v: found.add(v)
    for table in doc.tables:
        for row in table.rows:
            cells=[c.text.strip() for c in row.cells]
            for i,c in enumerate(cells[:-1]):
                if c in ('所在縣市','畜牧場所在縣市'):
                    v=normalize_county(cells[i+1])
                    if v: found.add(v)
    return next(iter(found)) if len(found)==1 else None

def plan_metadata(path):
    doc=Document(path)
    county=detect_plan_county(doc); animal='未確認'; treatment='未確認'
    for table in doc.tables:
        for row in table.rows:
            cells=[c.text for c in row.cells]
            if len(cells)<3: continue
            if cells[1]=='畜牧業種類':
                if '■非草食性動物' in cells[2]: animal='豬'
                elif '■草食性動物' in cells[2]: animal='牛'
            if cells[1]=='沼液、沼渣':
                if '■經厭氧發酵後再經曝氣處理後' in cells[2]: treatment='厭氧發酵後曝氣'
                elif '■經厭氧發酵後' in cells[2]: treatment='厭氧發酵（未曝氣）'
    return county,animal,treatment

def import_detail_tests(path, farm, sample_date, gw_up, gw_down):
    # Do not overwrite manually entered values when no file/name is available.
    if not path or not str(farm or '').strip():
        return (*[gr.skip() for _ in range(10)], '請上傳檢測總表並填寫畜牧場名稱。')
    try:
        df = pd.read_excel(path, sheet_name=3, dtype=object)
        if df.shape[1] < 22:
            raise ValueError('檢測總表第4分頁欄位不足')
        def norm(x):
            return ''.join(str(x).split()).replace('畜牧場','').replace('牧場','')
        match = df[df.iloc[:,1].map(norm) == norm(farm)]
        if len(match) != 1:
            raise ValueError(f'場名配對 {len(match)} 筆，請核對場名或手動填寫')
        r = match.iloc[0]
        ph = str(r.iloc[13]).split('/')
        def number(x):
            try:
                v = float(str(x).replace(',','').strip())
                return v if math.isfinite(v) else None
            except (ValueError, TypeError):
                return None
        num_vals = [number(x) for x in [ph[0], ph[1] if len(ph)>1 else None, r.iloc[14], r.iloc[18]]]
        txt_vals = [format_chem_input_cell(x) for x in [r.iloc[19], r.iloc[20], r.iloc[21]]]
        vals = [*num_vals, *txt_vals]
        excel_date_fmt = FertilizerPlanGenerator()._parse_date_input(r.iloc[12]) if pd.notna(r.iloc[12]) else ''
        user_date_str = str(sample_date or '').strip()
        date = user_date_str if user_date_str else excel_date_fmt
        up = format_chem_input_cell(r.iloc[23]) if len(r)>23 else ''
        down = format_chem_input_cell(r.iloc[26]) if len(r)>26 else ''
        missing = [k for k,v in zip(['pH','水溫','導電度','總氮'], num_vals) if v is None]
        missing += [k for k,v in zip(['總磷','銅','鋅'], txt_vals) if not v]
        nd_notes = [f'{k}={v}' for k,v in zip(['總磷','銅','鋅'], txt_vals) if is_nd_text(v)]
        msg = '已匯入 '+str(farm)+'；生成時以畫面最後編輯的數值與採樣日期為準。'
        if nd_notes:
            msg += '（已自動保留未檢出原文：'+'、'.join(nd_notes)+'）'
        if user_date_str and excel_date_fmt:
            msg += f'（保留您輸入的採樣日期；總表紀錄為 {excel_date_fmt}）'
        if missing: msg += ' 以下欄位缺值或為多筆斜線資料，請核對原始報告後手動填寫：'+'、'.join(missing)
        return (*vals,date,up if up else gw_up,down if down else gw_down,msg)
    except Exception as exc:
        return (*[gr.skip() for _ in range(10)], '匯入未完成：'+str(exc))

def make_plan_with_metadata(*args):
    args=list(args)
    # 若畫面上的檢測數值皆已填寫，以畫面最後編輯的數值為準；若尚未匯入但有上傳檢測總表，則自動讀取總表
    chem_vals = args[24:31]
    if any(v is not None and str(v).strip() != '' for v in chem_vals):
        args[1]=None
    status,word,excel,path=make_plan_web(*args)
    county=str(args[3]).strip()
    county={'高雄':'高雄市','台南':'臺南市','臺南':'臺南市','台南市':'臺南市','雲林':'雲林縣','彰化':'彰化縣','屏東':'屏東縣'}.get(county,county)
    animal={'非草食性動物（養豬／沼液）':'豬','草食性動物（養牛／沼液沼渣）':'牛'}.get(args[8],'未確認')
    treatment={'經厭氧發酵後':'厭氧發酵（未曝氣）','經厭氧發酵後再經曝氣處理後':'厭氧發酵後曝氣'}.get(args[11],'未確認')
    return status,word,excel,{'path':path,'metadata':(county,animal,treatment)}

def upload_selected_plan(uploaded, mode, shared):
    path = select_plan(uploaded, mode, shared)
    try:
        result = D['upload_plan'](path)
    except Exception as exc:
        import traceback
        traceback.print_exc()
        raise gr.Error('計畫書讀取失敗：'+str(exc)) from exc
    D['monitoring_sources'] = {'plan':path,'soil':None,'gw':None}
    meta=shared.get('metadata') if mode=='沿用第一部分生成的肥分計畫書' and isinstance(shared,dict) else None
    county, animal, treatment = meta or plan_metadata(path)
    county = normalize_county(county) or detect_plan_county(Document(path))
    note = '｜縣市已帶入，可修改' if county else '｜未辨識縣市，請手動輸入'
    return (result[0] + '｜來源：' + mode + note, *result[1:], path, county, animal, treatment)

def environment_selected(uploaded, mode, shared):
    return environment_report(select_plan(uploaded, mode, shared))

D['upload_selected_plan'] = upload_selected_plan

# 共用監測分析：背景與年度分開，僅輸出有足夠資料的結果。
def monitoring_tables(plan, soil=None, gw=None):
    if not soil and not gw: return {}
    f,_,lands,*_=D['parse'](Document(plan))
    tables={}
    locations=set()
    for t in Document(plan).tables:
        rows=[[c.text.strip() for c in r.cells] for r in t.rows]
        if rows and '地號' in ' '.join(rows[0]) and '質地' in ' '.join(rows[0]):
            for r in rows[1:]:
                if len(r)>4 and r[0] in lands: locations.add(tuple(farm_key(x).removesuffix('.0') for x in r[2:5]))
    for kind,path in [('土壤',soil),('地下水',gw)]:
        if not path: continue
        df=pd.read_excel(path,sheet_name='總表')
        cols=['畜牧場名稱','檢測項目','鄉鎮','地段','地號','項目','背景值','115年監測值','停灌標準']
        if not set(cols)<=set(df): raise gr.Error(kind+'監測欄位不符')
        m=df.loc[df['畜牧場名稱'].map(farm_key)==farm_key(f),cols].copy()
        if kind=='土壤':
            m=m[m.apply(lambda r:tuple(farm_key(r[x]).removesuffix('.0') for x in ['鄉鎮','地段','地號']) in locations,axis=1)]
        for c in cols[-3:]:
            m[c]=pd.to_numeric(m[c],errors='coerce'); m.loc[~np.isfinite(m[c]) | (m[c]<0),c]=np.nan
        for label in ['背景值','115年監測值']:
            v=m.dropna(subset=[label])[cols[:6]+[label,'停灌標準']].copy()
            if v.empty: continue
            tables[kind+label]=v.drop(columns='停灌標準').reset_index(drop=True)
            q=v[v['停灌標準']>0].copy()
            if not q.empty:
                q['門檻使用率(%)']=q[label]/q['停灌標準']*100
                tables[kind+label+'門檻比較']=q.reset_index(drop=True)
            if kind=='地下水':
                pairs=[]
                for item,g in v.groupby('項目'):
                    u=g[g['檢測項目']=='上游']; d=g[g['檢測項目']=='下游']
                    if len(u)==len(d)==1:
                        a,b=u.iloc[0][label],d.iloc[0][label]; pairs.append([item,a,b,b-a])
                if pairs: tables[kind+label+'上下游']=pd.DataFrame(pairs,columns=['項目','上游','下游','差值'])
        q=m[(m['背景值']>0)&m['115年監測值'].notna()].copy()
        if not q.empty:
            q['背景變化率(%)']=(q['115年監測值']-q['背景值'])/q['背景值']*100
            tables[kind+'年度變化']=q[cols[:6]+['背景值','115年監測值','背景變化率(%)']].reset_index(drop=True)
    return tables

def write_monitoring_sheets(writer,tables):
    from xlsxwriter.utility import xl_col_to_name
    for name,df in tables.items():
        df.to_excel(writer,sheet_name=name,index=False); sh=writer.sheets[name]; sh.set_column(0,len(df.columns)-1,20)
        for i,r in df.iterrows():
            def cell(c): return xl_col_to_name(df.columns.get_loc(c))+str(i+2)
            for c in ['門檻使用率(%)','背景變化率(%)','差值']:
                if c not in df: continue
                if c=='門檻使用率(%)':
                    a=cell('背景值' if '背景值' in df else '115年監測值'); b=cell('停灌標準'); formula=f'IF(AND(ISNUMBER({a}),ISNUMBER({b}),{b}>0),{a}/{b}*100,"")'
                elif c=='背景變化率(%)':
                    a,b=cell('背景值'),cell('115年監測值'); formula=f'IF(AND(ISNUMBER({a}),ISNUMBER({b}),{a}>0),({b}-{a})/{a}*100,"")'
                else:
                    a,b=cell('上游'),cell('下游'); formula=f'IF(AND(ISNUMBER({a}),ISNUMBER({b})),{b}-{a},"")'
                sh.write_formula(i+1,df.columns.get_loc(c),'='+formula,None,float(r[c]))
def set_environment_word_kai(path):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    doc = Document(path)
    # Apply to styles and all existing text runs, including headers and tables.
    for root in [doc.styles.element, doc.part.element] + [part.element for part in doc.part.related_parts.values() if part.content_type.endswith(('header+xml', 'footer+xml'))]:
        for el in root.iter(qn('w:r')):
            el.get_or_add_rPr()
        for el in root.iter(qn('w:style')):
            el.get_or_add_rPr()
        for rp in root.iter(qn('w:rPr')):
            fonts = rp.find(qn('w:rFonts'))
            if fonts is None:
                fonts = OxmlElement('w:rFonts'); rp.insert(0, fonts)
            for key in list(fonts.attrib):
                if key.lower().endswith('theme'):
                    del fonts.attrib[key]
            for key in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
                fonts.set(qn('w:' + key), 'DFKai-SB')
    doc.save(path)

def append_monitoring_word(path,tables):
    doc=Document(path); doc.add_heading('監測資料分析',level=1)
    doc.add_paragraph('背景值僅供基準比較，不代表現況；停灌門檻取自原始檔，適用性須確認。')
    for name,df in tables.items():
        doc.add_heading(name,level=2); t=doc.add_table(rows=1,cols=len(df.columns)); t.style='Table Grid'
        for c,v in zip(t.rows[0].cells,df.columns): c.text=str(v)
        for row in df.itertuples(index=False,name=None):
            for c,v in zip(t.add_row().cells,row): c.text='' if pd.isna(v) else str(round(v,4) if isinstance(v,float) else v)
    doc.save(path)

def monitoring_export(plan,soil,gw):
    tables=monitoring_tables(plan,soil,gw)
    if not tables: return '無相符有效監測資料',None,None
    path=os.path.join(tempfile.mkdtemp(dir=OUTPUT_DIR),'監測分析.xlsx')
    with pd.ExcelWriter(path,engine='xlsxwriter') as w: write_monitoring_sheets(w,tables)
    preview=clean_display(pd.concat([df.assign(分析=name) for name,df in tables.items()],ignore_index=True))
    return '完成：'+ '、'.join(tables),preview,path

def filter_analysis(r):
    ms=D.get('monitoring_sources',{})
    if ms.get('plan'):
        r['monitoring_tables']=monitoring_tables(ms['plan'],ms.get('soil'),ms.get('gw'))
    if pd.isna(r['supply']['supply']):
        r['supply_table']=r['supply_table'].iloc[:0]; r['validation']=r['validation'][r['validation']['檢核項目']!='廢水供需平衡']
    r['soil_table']=r['soil_table'].dropna(subset=['門檻比值']).reset_index(drop=True)
    r['outlier_table']=r['outlier_table'].dropna(subset=['Q1','Q3']); r['outlier_table']=r['outlier_table'][r['outlier_table']['Q3']>r['outlier_table']['Q1']].reset_index(drop=True)
    omit=[]
    if r['supply_table'].empty: omit.append('年度沼液供需平衡')
    if r['soil_table'].empty: omit.append('土壤監測門檻使用率')
    r['figures']=[x for x in r['figures'] if x[1] not in omit]
    r['recommendations']=[x for x in r['recommendations'] if not (r['supply_table'].empty and ('廢水產生量' in x or '貯存' in x))]
    r['depth_table']=r['modified'].loc[r['modified']['depth_limit'].gt(0) & r['modified']['min_events'].notna() & r['modified']['event_depth'].notna()].copy()
    r['recommendations']=[x for x in r['recommendations'] if not any(t in x for t in ('資料不足','尚未設定深度上限','無法完成深度條件判讀'))]
    r['validation']=r['validation'].loc[~r['validation']['結果'].astype(str).str.contains('資料不足|缺少',regex=True)].copy()
    mask=r['validation']['檢核項目'].eq('單次施灌深度條件')
    if r['depth_table'].empty: r['validation']=r['validation'].loc[~mask]
    else:
        exceed=int(r['depth_table']['depth_status'].eq('超過設定深度').sum())
        r['validation'].loc[mask,'結果']='通過' if exceed==0 else '未通過'
        r['validation'].loc[mask,'說明']=f'有效判讀 {len(r["depth_table"])} 筆；超過設定深度 {exceed} 筆'
    return r
def import_groundwater(path,plan):
    selected_farm(plan)
    status,preview,excel=monitoring_export(plan,None,path)
    tables=monitoring_tables(plan,None,path)
    D.setdefault('monitoring_sources',{})['gw']=path
    D['invalidate_cache']()
    pairs=[v.assign(分析=k) for k,v in tables.items() if k.endswith('上下游')]
    return status,preview,gr.update(value=clean_display(pd.concat(pairs,ignore_index=True)) if pairs else None,visible=bool(pairs)),excel
D['import_groundwater']=import_groundwater
D.update({k:globals()[k] for k in ['filter_analysis','monitoring_tables','write_monitoring_sheets','append_monitoring_word']})
def export_full_environment(plan,tables):
    a=environment_full_data(plan)
    path=os.path.join(tempfile.mkdtemp(dir=OUTPUT_DIR),'完整環境監測分析.xlsx')
    with pd.ExcelWriter(path,engine='xlsxwriter') as w:
        b=w.book
        b.set_calc_mode('auto')
        header=b.add_format({'bold':True,'bg_color':'#215C49','font_color':'white','text_wrap':True})
        inp=b.add_format({'bg_color':'#FFF2CC','num_format':'0.######'})
        num=b.add_format({'num_format':'0.######'})
        def sheet(name,heads,rows):
            sh=b.add_worksheet(name); w.sheets[name]=sh
            sh.write_row(0,0,heads,header); sh.freeze_panes(1,0); sh.set_column(0,0,32); sh.set_column(1,len(heads)-1,24)
            for i,row in enumerate(rows,1):
                for j,v in enumerate(row):
                    if isinstance(v,tuple): sh.write_formula(i,j,v[0],num,v[1])
                    elif v is not None: sh.write(i,j,v,inp if isinstance(v,(int,float)) else None)
            return sh
        ref="'原始參數'!"
        f=lambda formula,value: ('='+formula,value)
        sheet('原始參數',['參數','數值','單位'],[['畜牧場',a['farm'],''],['面積',a['area'],'ha'],['年度施灌量',a['annual_tons'],'公噸'],['密度',a['density'],'公噸/m³（假設）'],['pH',a['pH'],''],['EC',a['EC'],'μS/cm'],['TN',a['TN'],'mg/L'],['TP',a['TP'],'mg/L'],['Cu',a['Cu'],'mg/L'],['Zn',a['Zn'],'mg/L'],['計畫書氮肥量',a['reported_N'],'kg'],['混合深度',a['soil_depth'],'m（假設）'],['土壤總體密度',a['soil_density'],'kg/m³（假設）'],['留存率',a['retention'],'比例（假設）'],['EC低級距界線',3400,'μS/cm'],['EC中級距界線',4445,'μS/cm'],['EC高級距界線',5908,'μS/cm']])
        R=lambda i:ref+'$B$'+str(i)
        V=R(4)+'/'+R(5); A=R(3)
        sheet('基本資料及水力負荷',['項目','結果','單位'],[['施灌面積',f(A,a['area']),'ha'],['年度施灌重量',f(R(4),a['annual_tons']),'公噸'],['年度施灌體積',f(V,a['volume']),'m³'],['農地面積',f(A+'*10000',a['area_m2']),'m²'],['平均年度施灌水深',f(V+'/('+A+'*10000)*1000',a['hydraulic_loading']),'mm/年']])
        sheet('酸鹼及導電度',['項目','結果'],[['pH',f(R(6),a['pH'])],['酸鹼性',f('IF('+R(6)+'>7,"鹼性",IF('+R(6)+'<7,"酸性","中性"))','鹼性' if a['pH']>7 else '酸性' if a['pH']<7 else '中性')],['EC (μS/cm)',f(R(7),a['EC'])],['EC (dS/m)',f(R(7)+'/1000',a['EC_ds'])],['歷史級距',f('IF('+R(7)+'>'+R(18)+',"歷史級距高",IF('+R(7)+'>'+R(17)+',"歷史級距中偏高",IF('+R(7)+'>='+R(16)+',"歷史級距中偏低","歷史級距低")))',a['ec_level'])]])
        for name,items in [('氮磷負荷',[('TN',8,1),('TP',9,1),('P2O5',9,2.291)]),('重金屬負荷',[('Cu',10,1),('Zn',11,1)])]:
            rows=[]
            for i,(key,k,m) in enumerate(items,2):
                c=a['TP'] if key=='P2O5' else a[key]; load=c*a['volume']/1000*m
                rows.append([key,f(R(k),c),f('B'+str(i)+'*('+V+')/1000*'+str(m),load),f('C'+str(i)+'/'+A,load/a['area'])])
            sh=sheet(name,['項目','來源濃度(mg/L)','年度負荷(kg/年)','面積負荷(kg/ha/年)'],rows)
            chart=b.add_chart({'type':'column'}); chart.add_series({'name':'年度負荷','categories':[name,1,0,len(rows),0],'values':[name,1,2,len(rows),2]}); chart.set_title({'name':name}); sh.insert_chart('F2',chart)
        rows=[]
        for i,r in enumerate(a['simulation_df'].itertuples(index=False,name=None),2):
            y,cu,zn,cui,zni=r; mass=A+'*10000*'+R(13)+'*'+R(14)
            rows.append([int(y),f("'重金屬負荷'!C2*A"+str(i),cu),f("'重金屬負荷'!C3*A"+str(i),zn),f('B'+str(i)+'*'+R(15)+'*1000000/('+mass+')',cui),f('C'+str(i)+'*'+R(15)+'*1000000/('+mass+')',zni)])
        sh=sheet('重金屬累積模擬',['年數','累積銅(kg)','累積鋅(kg)','銅增量(mg/kg)','鋅增量(mg/kg)'],rows)
        chart=b.add_chart({'type':'scatter','subtype':'straight_with_markers'})
        for j in [3,4]: chart.add_series({'name':['重金屬累積模擬',0,j],'categories':['重金屬累積模擬',1,0,len(rows),0],'values':['重金屬累積模擬',1,j,len(rows),j]})
        sh.insert_chart('G2',chart)
        sheet('資料合理性及驗算',['項目','結果'],[['原計畫書氮肥量',f(R(12),a['reported_N'])],['重新計算氮肥量',f("'氮磷負荷'!C2",a['N_load'])],['差異(kg)',f('B3-B2',a['N_difference'])]]+([['相對差異(%)',f('IF(B2>0,ABS(B4)/B2*100,"")',abs(a['N_difference'])/a['reported_N']*100)]] if a['reported_N']>0 else [])+[[k,f('IF(AND('+R(i)+'>=0,'+R(i)+'<=14),"數值範圍合理","數值異常")' if k=='pH' else 'IF('+R(i)+'>=0,"基本數值檢查通過","數值異常")',v)] for (k,v),i in zip(a['checks'][:6],range(6,12))])
        sheet('風險及改善建議',['項目','說明'],[['鹽化','沼液EC不等同土壤EC；須搭配排水及作物耐鹽性。'],['地下水','氮素可能淋洗；背景值不代表現況。'],['重金屬','累積模型為情境推估，不代表實測。']]+[['改善建議',v] for v in a['recommendations']])
        sheet('分析假設及限制',['項目','說明'],[['密度','假設1公噸/m³，可修改。'],['累積模型','固定年度施灌量及濃度，未考慮移除、淋洗及空間差異。'],['EC級距','歷史比較，非法律標準。'],['水力負荷','不含降雨及其他灌溉水。'],['監測','背景值與年度實測分開；資料不足不判定現況。']])
        write_monitoring_sheets(w,tables)
    return path

def environment_selected(uploaded,mode,shared,soil,gw):
    try:
        plan=select_plan(uploaded,mode,shared)
        status,loads,word=environment_report(plan)
        tables=monitoring_tables(plan,soil,gw)
        if tables: append_monitoring_word(word,tables)
        set_environment_word_kai(word)
        _,preview,_=monitoring_export(plan,soil,gw)
        excel=export_full_environment(plan,tables)
        return status,clean_display(loads),word,gr.update(value=preview,visible=preview is not None and not preview.empty),excel
    except Exception as exc:
        import traceback
        traceback.print_exc()
        return '分析未完成：'+str(exc),None,None,None,None

def clean_display(df):
    if df is None: return None
    df=pd.DataFrame(df).copy().replace(r'^\s*$',np.nan,regex=True)
    return df.replace(r'資料不足.*|未設定深度上限|缺少選用檢測值|尚未提供貯存容量',np.nan,regex=True).dropna(how='all').dropna(axis=1,how='all').fillna('')

def soil_display_data(raw):
    keys=['Cu','Zn','EC']
    v=raw.loc[raw[keys].notna().any(axis=1)].copy()
    cols=['ID','point','date','limit_source','Cu','Zn','EC','Cu_limit','Zn_limit','EC_limit']
    return clean_display(v[cols]).rename(columns={'ID':'農地編號','point':'監測點','date':'資料來源及日期','limit_source':'門檻來源','Cu':'銅 (mg/kg)','Zn':'鋅 (mg/kg)','EC':'導電度 (μS/cm)','Cu_limit':'銅停灌標準 (mg/kg)','Zn_limit':'鋅停灌標準 (mg/kg)','EC_limit':'導電度停灌標準 (μS/cm)'})

_raw_soil_import=import_soil_monitoring
def import_soil_visible(excel_path, plan_path):
    bg,_,_=_raw_soil_import(excel_path,plan_path,'背景值')
    yr,_,_=_raw_soil_import(excel_path,plan_path,'115年監測值')
    keys=['Cu','Zn','EC']
    # 決策內部只使用年度實測值；背景分析另由 monitoring_tables 輸出。
    raw=yr.copy()
    tables=monitoring_tables(plan_path,excel_path,None)
    views=[]
    for label,frame in [('背景值',bg),('115年監測值',yr)]:
        v=soil_display_data(frame)
        if not v.empty:
            v.insert(0,'數值來源',label); views.append(v)
    view=clean_display(pd.concat(views,ignore_index=True)) if views else pd.DataFrame()
    comparisons=[v.assign(分析=k) for k,v in tables.items() if k.endswith('門檻比較') or k.endswith('年度變化')]
    preview=clean_display(pd.concat(comparisons,ignore_index=True)) if comparisons else pd.DataFrame()
    count=int((bg[keys].notna().any(axis=1)|yr[keys].notna().any(axis=1)).sum())
    status=f'有效監測農地 {count}/{len(raw)} 筆；自動分別分析背景值及年度監測值。背景值不作現況判定。'
    return raw,status,gr.update(value=preview,visible=not preview.empty),gr.update(value=view,visible=not view.empty)
D['import_soil_monitoring']=import_soil_visible

_raw_analyze=D['analyze_web']
def analyze_visible(*args):
    out=list(_raw_analyze(*args))
    for i in [1,2,3,4,5,6,7]:
        if isinstance(out[i],dict):
            if isinstance(out[i].get('value'),pd.DataFrame): out[i]['value']=clean_display(out[i]['value'])
        elif isinstance(out[i],pd.DataFrame): out[i]=clean_display(out[i])
    return tuple(out)
D['analyze_web']=analyze_visible


SIMPLE_LABELS = {'申請人': '申請人姓名', '縣市': '所在縣市', '畜牧場': '畜牧場名稱', '畜種': '畜牧種類（豬／牛）', '處理方式': '處理方式（厭氧發酵／厭氧發酵後曝氣）', '檢測單位': '檢測單位', '採樣日期': '採樣日期', '歷史級距': '顯示歷史級距（是／否）', '2': '厭氧發酵天數（代碼）', '2_days': '核定發酵天數（天）', '4': '沼氣收集方式（代碼）', '4_other': '其他沼氣收集方式說明', '5': '施灌農地權屬（代碼）', '6': '施灌方式（代碼）', '7_choices': '緩衝設施（代碼，可逗號分隔）', '7_total': '總緩衝天數（天）', '7_days_1': '厭氧設施天數（天）', '7_days_2': '其他貯存天數（天）', '7_days_3': '曝氣設施天數（天）', '8_1': '全量施灌（代碼）', '8_2': '應變排放（代碼）', '8_3': '保留水污許可證（代碼）', '輸送方式': '輸送方式（代碼）', 'p_inch': '管徑（英吋）', 'p_hp': '沉水馬達（HP）', 'p_vol': '管線施灌量（公噸／分）', 't_cnt': '槽車數量（輛）', 't_max': '槽車最大載運量（公噸）', 't_tank': '槽體裝載量（公噸）', 's_cnt': '附載桶車輛數（輛）', 's_max': '附載桶最大載運量（公噸）', 's_tank': '貯水桶裝載量（公噸）', '計算載重(t)': '計算用單車載重（公噸）', '載運頻率': '載運頻率（代碼）', '上游氨氮': '上游氨氮背景值（mg/L）', '下游氨氮': '下游氨氮背景值（mg/L）'}
CHEM_LABELS = {'pH': '酸鹼值（pH）', 'temp': '水溫（℃）', 'EC': '導電度（μS/cm）', 'TN': '總氮（mg/L）', 'TP': '總磷（mg/L）', 'Cu': '銅（mg/L）', 'Zn': '鋅（mg/L）'}
LAND_LABELS = {'row_id': '序號', 'ID': '農地編號', 'crop': '作物', 'area': '面積（公頃）', 'land': '地號', 'soil': '土壤質地', 'tons': '年度施灌量（公噸）', 'period': '年度期數', 'events': '每期施灌次數', 'base_events': '每期基肥次數', 'top_events': '每期追肥次數', 'mix': '混水比例', 'depth_limit': '單次深度上限（mm）'}
MANUAL_LAND_COLUMNS = ['編號','縣市','鄉鎮','地段','地號','面積(公頃)','業者提供-土地所有權人','有無地下水井','種植作物','土壤質地','座標']

def manual_land_frame(land):
    df=pd.DataFrame(land).copy()
    if len(df.columns)!=len(MANUAL_LAND_COLUMNS): raise gr.Error('農地表格欄位不完整')
    df.columns=MANUAL_LAND_COLUMNS
    df=df.fillna('').astype(str).apply(lambda col: col.str.strip())
    df=df.loc[df.ne('').any(axis=1)].copy()
    if df.empty: raise gr.Error('請至少填寫一筆農地')
    for i,(_,row) in enumerate(df.iterrows(),1):
        for k in MANUAL_LAND_COLUMNS[:-1]:
            if not row[k]: raise gr.Error(f'農地第 {i} 筆：請填寫{k}')
        try: area=float(row['面積(公頃)'])
        except ValueError: raise gr.Error(f'農地第 {i} 筆：面積須為數字')
        if not math.isfinite(area) or area<=0: raise gr.Error(f'農地第 {i} 筆：面積須大於零')
        for crop in row['種植作物'].replace('，','、').replace(',','、').split('、'):
            if not any(crop.strip() in cfg['match_keywords'] for cfg in CROP_DB.values()): raise gr.Error(f'農地第 {i} 筆：不支援的作物 {crop}')
    if df['編號'].duplicated().any(): raise gr.Error('農地編號不得重複；輪作請在同一列以頓號分隔作物')
    df['面積(公頃)']=df['面積(公頃)'].astype(float)
    return df

def import_simple_land(path):
    import re
    import unicodedata
    if not path: raise gr.Error('請先上傳農地 Excel')
    df=pd.read_excel(path,dtype=str).fillna('')
    def norm(x):
        return re.sub(r'[\s\-_:：－]', '', unicodedata.normalize('NFKC',str(x)))
    aliases={'鄉鎮':['鄉鎮市區','鄉鎮別','鄉鎮','鄉'], '面積(公頃)':['面積(公頃)','面積'], '業者提供-土地所有權人':['土地所有權人'], '有無地下水井':['地下水井','水井'], '種植作物':['種植作物','作物'], '土壤質地':['土壤質地','質地'], '座標':['座標']}
    out=pd.DataFrame(index=df.index)
    for k in MANUAL_LAND_COLUMNS:
        matches=[c for c in df.columns if norm(c)==norm(k)]
        if not matches:
            for alias in aliases.get(k,[]):
                matches=[c for c in df.columns if norm(c)==norm(alias)]
                if matches: break
        if not matches:
            matches=[c for c in df.columns if any(norm(x) in norm(c) for x in aliases.get(k,[]))]
        if len(matches)>1: raise gr.Error(f'農地欄位不唯一：{k}；候選欄位：{matches}')
        if not matches and k!='座標': raise gr.Error('缺少農地欄位：'+k)
        out[k]=df[matches[0]] if matches else ''
    out=out.loc[out['編號'].str.strip().ne('') & ~out['編號'].str.contains('小計|總計|合計|編號',regex=True)].reset_index(drop=True)
    if out.empty: raise gr.Error('找不到農地資料')
    return out, f'已匯入 {len(out)} 筆農地，可直接修改表格。'

def import_simple_tests(path,settings):
    if not path: raise gr.Error('請先上傳檢測總表 Excel')
    settings=pd.DataFrame(settings).copy()
    d=dict(settings.values)
    farm=str(d.get(SIMPLE_LABELS['畜牧場'],'')).strip()
    if not farm or farm.lower()=='nan': raise gr.Error('請先在基本資料填寫畜牧場名稱')
    df=pd.read_excel(path,sheet_name=3,dtype=object)
    if df.shape[1]<22: raise gr.Error('檢測總表第4分頁欄位不足')
    def norm(x): return ''.join(str(x).split()).replace('畜牧場','').replace('牧場','')
    match=df[df.iloc[:,1].map(norm)==norm(farm)]
    if len(match)!=1: raise gr.Error('找不到唯一場名配對，請核對名稱或手動填寫')
    r=match.iloc[0]; ph=str(r.iloc[13]).split('/')
    raw=[ph[0],ph[1] if len(ph)>1 else '',r.iloc[14],r.iloc[18],r.iloc[19],r.iloc[20],r.iloc[21]]
    values=pd.DataFrame([[label,'' if pd.isna(v) else str(v)] for label,v in zip(CHEM_LABELS.values(),raw)],columns=['檢測項目','數值'])
    if pd.notna(r.iloc[12]): settings.loc[settings.iloc[:,0]==SIMPLE_LABELS['採樣日期'],settings.columns[1]]=str(r.iloc[12]).split()[0]
    return values,settings,'已匯入檢測值及可用採樣日期；請核對並修改，缺值或未檢出不會自動補零。'

def make_simple_plan(land,settings,values):
    settings=pd.DataFrame(settings).copy()
    values=pd.DataFrame(values).copy()
    settings.iloc[:,0]=settings.iloc[:,0].map({v:k for k,v in SIMPLE_LABELS.items()})
    values.iloc[:,0]=values.iloc[:,0].map({v:k for k,v in CHEM_LABELS.items()})
    df=manual_land_frame(land)
    with tempfile.TemporaryDirectory() as folder:
        land_file=os.path.join(folder,'manual_land.xlsx')
        df.to_excel(land_file,index=False)
        status,word,excel,path=make_plan(land_file,None,settings,values)
    d=dict(settings.values)
    return status,word,excel,{'path':path,'metadata':(str(d['縣市']),str(d['畜種']),str(d['處理方式']))}

def chinese_upload(*args):
    r=list(upload_selected_plan(*args))
    r[2]=r[2].rename(columns=LAND_LABELS)
    return tuple(r)

def chinese_input(fn):
    def wrapped(land,*args):
        return fn(pd.DataFrame(land).rename(columns={v:k for k,v in LAND_LABELS.items()}),*args)
    return wrapped


def clear_soil_monitoring():
    D.setdefault('monitoring_sources',{})['soil']=None
    D['invalidate_cache']()
    return D['prepare_web_soil'](), '', gr.update(value=None,visible=False), gr.update(value=None,visible=False)

def analyze_with_monitoring(*args):
    out=list(analyze_visible(*args))
    r=D['WEB_CACHE']['result']
    tables=r.get('monitoring_tables',{})
    views=[]
    for name,frame in tables.items():
        if name.startswith('土壤') and (name.endswith('門檻比較') or name.endswith('年度變化')):
            views.append(frame.assign(分析=name))
    if views:
        v=clean_display(pd.concat(views,ignore_index=True))
        out[4]=gr.update(value=v,visible=True)
    else:
        v=r['soil_table']
    def has_result(value):
        if isinstance(value, dict): value=value.get('value')
        if isinstance(value, pd.DataFrame): return not value.dropna(how='all').empty
        if isinstance(value, str): return bool(value.strip())
        return bool(value) if value is not None else False
    out[5]=gr.update(value=out[5],visible=has_result(out[5]))
    return (*out,gr.update(visible=has_result(out[4])),gr.update(visible=has_result(out[6])),
            *(gr.update(visible=has_result(out[i])) for i in (1,2,3,5,7,8,9)))

D.update({k:globals()[k] for k in ['clear_soil_monitoring','analyze_with_monitoring']})

# ==========================================
# 批次多份申請書生成模組
# ==========================================
def _guess_farm_from_filename(filepath):
    base = os.path.splitext(os.path.basename(str(filepath)))[0].strip()
    # 移除開頭可能的流水編號（例如 01_、1.、02-）
    base = re.sub(r'^\d+[\s._\-－、]+', '', base).strip()
    # 1. 優先解析常見檔名：「XX土地不變-O座標O地籍」、「XX土地變更...」、「XX土地...」
    m_land = re.match(r'^(.+?)(?:[\s_\-－–—]*(?:土地不變|土地變更|土地異動|土地新增|土地減少|土地資料|土地))', base)
    if m_land and m_land.group(1).strip():
        return m_land.group(1).strip()
    # 2. 若檔名含「-O座標O地籍」等後綴，取分隔符前段
    m_coord = re.match(r'^(.+?)[\s_\-－–—]+[^\-－–—]*(?:座標|地籍)', base)
    if m_coord and m_coord.group(1).strip():
        return m_coord.group(1).strip()
    # 3. 若檔名包含「XX畜牧場」或「XX牧場」
    m_farm = re.search(r'([\u4e00-\u9fffA-Za-z0-9()（）]+?(?:畜牧場|牧場))', base)
    if m_farm:
        return m_farm.group(1).strip()
    # 4. 最後備援：移除常見雜訊詞
    cleaned = re.sub(r'(土地不變|土地變更|農地|土地|座標|地籍|資料|清冊|明細|測試|_|－|-|\s)+', '', base)
    return cleaned or base


def _batch_default_record(filepath, default_agency='台宇環境科技股份有限公司', default_cap=14.0, default_sample_date=''):
    fname = os.path.basename(str(filepath))
    farm_guess = _guess_farm_from_filename(filepath)
    county_guess = ''
    owner_guess = ''
    land_cnt = 0
    total_area = 0.0
    try:
        df_l = pd.read_excel(filepath)
        area_cols = [c for c in df_l.columns if '面積' in str(c)]
        owner_cols = [c for c in df_l.columns if '業者提供' in str(c) or '所有權人' in str(c)]
        valid_rows = df_l[df_l['編號'].notna()] if '編號' in df_l.columns else df_l
        valid_rows = valid_rows[~valid_rows['編號'].astype(str).str.contains('小計|總計|合計|編號', na=False)] if '編號' in valid_rows.columns else valid_rows
        land_cnt = len(valid_rows)
        if '縣市' in valid_rows.columns and not valid_rows['縣市'].dropna().empty:
            county_guess = str(valid_rows['縣市'].dropna().iloc[0]).strip()
        if owner_cols and not valid_rows[owner_cols[0]].dropna().empty:
            owner_guess = str(valid_rows[owner_cols[0]].dropna().iloc[0]).replace('，', '、').split('、')[0].strip()
        if area_cols:
            total_area = float(pd.to_numeric(valid_rows[area_cols[0]], errors='coerce').fillna(0).sum())
    except Exception:
        pass

    return {
        'land_file': filepath,
        'filename': fname,
        'land_cnt': land_cnt,
        'total_area': total_area,
        'applicant': owner_guess,
        'county': county_guess,
        'farm': farm_guess,
        'sample_date': str(default_sample_date or '').strip(),
        'agency': str(default_agency or '台宇環境科技股份有限公司').strip(),
        'include_hist': True,
        'p4_1': '非草食性動物（養豬／沼液）',
        'p4_2': '十天',
        'p4_2_days': '',
        'p4_3': '經厭氧發酵後',
        'p4_4': '紅泥沼氣收集袋',
        'p4_4_other': '',
        'p4_5': '共同執行合約或出具同意書',
        'p4_6': '以灌溉水混合溝灌或漫灌',
        'p4_7_total': '',
        'p4_7_choices': ['不勾選'],
        'p4_7_d1': '',
        'p4_7_d2': '',
        'p4_7_d3': '',
        'p4_8_1': '否',
        'p4_8_2': '不勾選',
        'p4_8_3': '不勾選',
        'ph': None, 'temp': None, 'ec': None, 'tn': None, 'tp': '', 'cu': '', 'zn': '',
        'transport': '不填寫',
        'p_inch': '', 'p_hp': '', 'p_vol': '',
        't_cnt': '', 't_max': '', 't_tank': '',
        's_cnt': '', 's_max': '', 's_tank': '',
        'calc_cap': float(default_cap) if default_cap else 14.0,
        'freq': '每週（÷52週）',
        'gw_up': '', 'gw_down': '',
        'match_status': '待配對／手填',
    }


def _match_test_row_for_record(rec, test_df):
    if test_df is None or test_df.shape[1] < 22 or not str(rec.get('farm', '')).strip():
        return
    def _norm(x):
        return ''.join(str(x).split()).replace('畜牧場', '').replace('牧場', '')
    target = _norm(rec['farm'])
    if not target:
        return
    match = test_df[test_df.iloc[:, 1].map(_norm) == target]
    if len(match) != 1:
        match = test_df[test_df.iloc[:, 1].astype(str).str.contains(target, regex=False, na=False)]
    if len(match) != 1:
        rec['match_status'] = f'未唯一配對（找到 {len(match)} 筆，請修改場名或手填）'
        return
    r = match.iloc[0]
    ph_parts = str(r.iloc[13]).split('/')
    def _num(x):
        try:
            v = float(str(x).replace(',', '').strip())
            return v if math.isfinite(v) else None
        except Exception:
            return None
    rec['ph'] = _num(ph_parts[0])
    rec['temp'] = _num(ph_parts[1]) if len(ph_parts) > 1 else None
    rec['ec'] = _num(r.iloc[14])
    rec['tn'] = _num(r.iloc[18])
    rec['tp'] = format_chem_input_cell(r.iloc[19])
    rec['cu'] = format_chem_input_cell(r.iloc[20])
    rec['zn'] = format_chem_input_cell(r.iloc[21])
    matched_official_name = str(r.iloc[1]).strip() if pd.notna(r.iloc[1]) else ''
    if matched_official_name and ('牧場' not in str(rec['farm'])):
        rec['farm'] = matched_official_name
    if pd.notna(r.iloc[12]) and not str(rec.get('sample_date', '')).strip():
        rec['sample_date'] = FertilizerPlanGenerator()._parse_date_input(r.iloc[12])
    if len(r) > 23 and pd.notna(r.iloc[23]):
        rec['gw_up'] = format_chem_input_cell(r.iloc[23])
    if len(r) > 26 and pd.notna(r.iloc[26]):
        rec['gw_down'] = format_chem_input_cell(r.iloc[26])
    missing = [k for k in ('ph', 'temp', 'ec', 'tn') if rec[k] is None]
    missing += [k for k in ('tp', 'cu', 'zn') if not str(rec[k] or '').strip()]
    nd_cols = [k.upper() for k in ('tp', 'cu', 'zn') if is_nd_text(rec[k])]
    if missing:
        rec['match_status'] = '⚠️ 部分缺值／多筆斜線：' + ','.join(missing)
    elif nd_cols:
        rec['match_status'] = '✅ 已自動配對（含 ND 保留原文：' + '/'.join(nd_cols) + '）'
    else:
        rec['match_status'] = '✅ 已自動配對'


def _batch_summary_df(records):
    rows = []
    for idx, rec in enumerate(records, 1):
        est_vol, est_trips = '', ''
        if rec.get('tn') and rec.get('land_file'):
            try:
                g = FertilizerPlanGenerator()
                g.web_capacity = float(rec.get('calc_cap') or 14.0)
                g.pdf_data = {'TN': float(rec['tn']), 'TN_str': str(rec['tn'])}
                if g.load_excel_and_calculate(rec['land_file']):
                    est_vol = fmt_num(g.table9_summary['total_vol'], 1, comma=True)
                    est_trips = str(g.table9_summary['total_trips'])
            except Exception:
                pass
        rows.append({
            '序號': idx,
            '農地檔名': rec['filename'],
            '畜牧場名稱': rec['farm'],
            '申請人': rec['applicant'],
            '縣市': rec['county'],
            '採樣日期': rec['sample_date'],
            '農地筆數': rec['land_cnt'],
            '總面積(ha)': round(rec['total_area'], 4),
            'TN(mg/L)': '' if rec['tn'] is None else rec['tn'],
            '預估年施灌量(t)': est_vol,
            '預估年車次': est_trips,
            '呈現頻率': rec['freq'],
            '檢測配對狀態': rec['match_status'],
        })
    return pd.DataFrame(rows)


def _batch_record_to_form(rec):
    preview = preview_transport_frequency(rec['land_file'], rec['tn'], rec['calc_cap'], rec['freq'], rec['p4_1'])
    t = rec['transport']
    ch7 = rec['p4_7_choices'] or ['不勾選']
    f7 = [ch7 != ['不勾選'], '厭氧發酵設施' in ch7, '其他貯存設施' in ch7, '曝氣處理設施' in ch7]
    return (
        rec['applicant'], rec['county'], rec['farm'], rec['sample_date'], rec['agency'], rec['include_hist'],
        rec['p4_1'], rec['p4_2'], rec['p4_2_days'], rec['p4_3'], rec['p4_4'], rec['p4_4_other'], rec['p4_5'], rec['p4_6'],
        gr.update(value=ch7),
        gr.update(value=rec['p4_7_total'], visible=f7[0]),
        gr.update(value=rec['p4_7_d1'], visible=f7[1]),
        gr.update(value=rec['p4_7_d2'], visible=f7[2]),
        gr.update(value=rec['p4_7_d3'], visible=f7[3]),
        rec['p4_8_1'], rec['p4_8_2'], rec['p4_8_3'],
        rec['ph'], rec['temp'], rec['ec'], rec['tn'], rec['tp'], rec['cu'], rec['zn'],
        t,
        gr.update(visible=t == '管線'), rec['p_inch'], rec['p_hp'], rec['p_vol'],
        gr.update(visible=t == '密閉式槽車'), rec['t_cnt'], rec['t_max'], rec['t_tank'],
        gr.update(visible=t == '施灌車附載貯水桶'), rec['s_cnt'], rec['s_max'], rec['s_tank'],
        rec['calc_cap'], rec['freq'], rec['gw_up'], rec['gw_down'],
        preview,
    )


def batch_load_files(land_files, test_file, default_agency, default_cap, default_sample_date):
    if not land_files:
        raise gr.Error('請先上傳至少一個農地資料 Excel（.xlsx）')
    test_df = None
    if test_file:
        xls = pd.ExcelFile(test_file)
        if len(xls.sheet_names) < 4:
            raise gr.Error('檢測總表 Excel 分頁數不足 4 頁，無法讀取第 4 分頁')
        test_df = pd.read_excel(test_file, sheet_name=3, dtype=object)

    records = []
    for raw_fp in land_files:
        fp = raw_fp.get('path') if isinstance(raw_fp, dict) else getattr(raw_fp, 'name', raw_fp)
        rec = _batch_default_record(fp, default_agency=default_agency, default_cap=default_cap, default_sample_date=default_sample_date)
        if test_df is not None:
            _match_test_row_for_record(rec, test_df)
        records.append(rec)

    choices = [f"{i+1}. {r['farm']} ({r['filename']})" for i, r in enumerate(records)]
    summary_df = _batch_summary_df(records)
    msg = f"✅ 已載入 {len(records)} 筆農地資料。請從下方下拉選單切換各場次，個別確認或勾選設定後再按下「批次生成」。"
    return (
        records,
        msg,
        summary_df,
        gr.update(choices=choices, value=choices[0]),
        *_batch_record_to_form(records[0]),
    )


def batch_select_farm(selected_label, records):
    if not records or not selected_label:
        return tuple(gr.skip() for _ in range(47))
    try:
        idx = int(str(selected_label).split('.')[0]) - 1
    except Exception:
        idx = 0
    idx = max(0, min(idx, len(records) - 1))
    return _batch_record_to_form(records[idx])


def batch_rematch_current(selected_label, records, test_file, farm_name):
    if not records or not selected_label:
        raise gr.Error('請先載入農地資料檔')
    if not test_file:
        raise gr.Error('請先上傳統整檢測總表 Excel')
    idx = int(str(selected_label).split('.')[0]) - 1
    rec = records[idx]
    rec['farm'] = str(farm_name or '').strip()
    test_df = pd.read_excel(test_file, sheet_name=3, dtype=object)
    _match_test_row_for_record(rec, test_df)
    choices = [f"{i+1}. {r['farm']} ({r['filename']})" for i, r in enumerate(records)]
    return (
        records,
        f"已重新比對第 {idx+1} 場【{rec['farm']}】：{rec['match_status']}",
        _batch_summary_df(records),
        gr.update(choices=choices, value=choices[idx]),
        *_batch_record_to_form(rec),
    )


def batch_save_current(
    selected_label, records,
    applicant, county, farm, sample_date, agency, include_hist,
    p4_1, p4_2, p4_2_days, p4_3, p4_4, p4_4_other, p4_5, p4_6,
    p4_7_total, p4_7_choices, p4_7_d1, p4_7_d2, p4_7_d3,
    p4_8_1, p4_8_2, p4_8_3,
    ph_in, temp_in, ec_in, tn_in, tp_in, cu_in, zn_in,
    transport_mode_ui, p_inch, p_hp, p_vol, t_cnt, t_max, t_tank, s_cnt, s_max, s_tank,
    calc_capacity, freq_ui, gw_up, gw_down
):
    if not records or not selected_label:
        raise gr.Error('請先載入農地資料檔')
    idx = int(str(selected_label).split('.')[0]) - 1
    rec = records[idx]
    rec.update({
        'applicant': str(applicant or '').strip(),
        'county': str(county or '').strip(),
        'farm': str(farm or '').strip(),
        'sample_date': str(sample_date or '').strip(),
        'agency': str(agency or '').strip(),
        'include_hist': bool(include_hist),
        'p4_1': p4_1, 'p4_2': p4_2, 'p4_2_days': str(p4_2_days or '').strip(),
        'p4_3': p4_3, 'p4_4': p4_4, 'p4_4_other': str(p4_4_other or '').strip(),
        'p4_5': p4_5, 'p4_6': p4_6,
        'p4_7_total': str(p4_7_total or '').strip(),
        'p4_7_choices': list(p4_7_choices or ['不勾選']),
        'p4_7_d1': str(p4_7_d1 or '').strip(),
        'p4_7_d2': str(p4_7_d2 or '').strip(),
        'p4_7_d3': str(p4_7_d3 or '').strip(),
        'p4_8_1': p4_8_1, 'p4_8_2': p4_8_2, 'p4_8_3': p4_8_3,
        'ph': ph_in, 'temp': temp_in, 'ec': ec_in, 'tn': tn_in, 'tp': str(tp_in or '').strip(), 'cu': str(cu_in or '').strip(), 'zn': str(zn_in or '').strip(),
        'transport': transport_mode_ui,
        'p_inch': str(p_inch or '').strip(), 'p_hp': str(p_hp or '').strip(), 'p_vol': str(p_vol or '').strip(),
        't_cnt': str(t_cnt or '').strip(), 't_max': str(t_max or '').strip(), 't_tank': str(t_tank or '').strip(),
        's_cnt': str(s_cnt or '').strip(), 's_max': str(s_max or '').strip(), 's_tank': str(s_tank or '').strip(),
        'calc_cap': float(calc_capacity) if (calc_capacity is not None and str(calc_capacity).strip() != '') else 14.0,
        'freq': freq_ui,
        'gw_up': str(gw_up or '').strip(), 'gw_down': str(gw_down or '').strip(),
    })
    choices = [f"{i+1}. {r['farm']} ({r['filename']})" for i, r in enumerate(records)]
    preview = preview_transport_frequency(rec['land_file'], rec['tn'], rec['calc_cap'], rec['freq'], rec['p4_1'])
    return (
        records,
        f"💾 已儲存第 {idx+1} 場【{rec['farm']}】的個別設定。",
        _batch_summary_df(records),
        gr.update(choices=choices, value=choices[idx]),
        preview,
    )


def batch_apply_checks_all(
    records, agency, include_hist,
    p4_1, p4_2, p4_2_days, p4_3, p4_4, p4_4_other, p4_5, p4_6,
    p4_7_total, p4_7_choices, p4_7_d1, p4_7_d2, p4_7_d3,
    p4_8_1, p4_8_2, p4_8_3,
    transport_mode_ui, p_inch, p_hp, p_vol, t_cnt, t_max, t_tank, s_cnt, s_max, s_tank,
    calc_capacity, freq_ui
):
    if not records:
        raise gr.Error('請先載入農地資料檔')
    cap_val = float(calc_capacity) if (calc_capacity is not None and str(calc_capacity).strip() != '') else 14.0
    for rec in records:
        rec.update({
            'agency': str(agency or '').strip(),
            'include_hist': bool(include_hist),
            'p4_1': p4_1, 'p4_2': p4_2, 'p4_2_days': str(p4_2_days or '').strip(),
            'p4_3': p4_3, 'p4_4': p4_4, 'p4_4_other': str(p4_4_other or '').strip(),
            'p4_5': p4_5, 'p4_6': p4_6,
            'p4_7_total': str(p4_7_total or '').strip(),
            'p4_7_choices': list(p4_7_choices or ['不勾選']),
            'p4_7_d1': str(p4_7_d1 or '').strip(),
            'p4_7_d2': str(p4_7_d2 or '').strip(),
            'p4_7_d3': str(p4_7_d3 or '').strip(),
            'p4_8_1': p4_8_1, 'p4_8_2': p4_8_2, 'p4_8_3': p4_8_3,
            'transport': transport_mode_ui,
            'p_inch': str(p_inch or '').strip(), 'p_hp': str(p_hp or '').strip(), 'p_vol': str(p_vol or '').strip(),
            't_cnt': str(t_cnt or '').strip(), 't_max': str(t_max or '').strip(), 't_tank': str(t_tank or '').strip(),
            's_cnt': str(s_cnt or '').strip(), 's_max': str(s_max or '').strip(), 's_tank': str(s_tank or '').strip(),
            'calc_cap': cap_val,
            'freq': freq_ui,
        })
    return records, f"✅ 已將目前畫面的勾選條件、輸送與載重/頻率設定套用至全部 {len(records)} 場！", _batch_summary_df(records)


def batch_generate_all(
    selected_label, records,
    applicant, county, farm, sample_date, agency, include_hist,
    p4_1, p4_2, p4_2_days, p4_3, p4_4, p4_4_other, p4_5, p4_6,
    p4_7_total, p4_7_choices, p4_7_d1, p4_7_d2, p4_7_d3,
    p4_8_1, p4_8_2, p4_8_3,
    ph_in, temp_in, ec_in, tn_in, tp_in, cu_in, zn_in,
    transport_mode_ui, p_inch, p_hp, p_vol, t_cnt, t_max, t_tank, s_cnt, s_max, s_tank,
    calc_capacity, freq_ui, gw_up, gw_down
):
    if not records:
        raise gr.Error('請先上傳並載入農地資料檔')
    # 生成前自動先儲存目前畫面上正在編輯的場次（避免忘記按「儲存此場設定」導致採樣日期或勾選未套用）
    if selected_label:
        records, _, _, _, _ = batch_save_current(
            selected_label, records,
            applicant, county, farm, sample_date, agency, include_hist,
            p4_1, p4_2, p4_2_days, p4_3, p4_4, p4_4_other, p4_5, p4_6,
            p4_7_total, p4_7_choices, p4_7_d1, p4_7_d2, p4_7_d3,
            p4_8_1, p4_8_2, p4_8_3,
            ph_in, temp_in, ec_in, tn_in, tp_in, cu_in, zn_in,
            transport_mode_ui, p_inch, p_hp, p_vol, t_cnt, t_max, t_tank, s_cnt, s_max, s_tank,
            calc_capacity, freq_ui, gw_up, gw_down
        )
    out_dir = tempfile.mkdtemp(dir=OUTPUT_DIR)
    zip_path = os.path.join(out_dir, '批次肥分申請書_完整成果.zip')
    logs = []
    generated_files = []
    success_cnt = 0

    for idx, rec in enumerate(records, 1):
        try:
            msg, w_path, e_path, _ = make_plan_web(
                rec['land_file'], None,
                rec['applicant'], rec['county'], rec['farm'], rec['sample_date'], rec['agency'], rec['include_hist'],
                rec['p4_1'], rec['p4_2'], rec['p4_2_days'], rec['p4_3'], rec['p4_4'], rec['p4_4_other'], rec['p4_5'], rec['p4_6'],
                rec['p4_7_total'], rec['p4_7_choices'], rec['p4_7_d1'], rec['p4_7_d2'], rec['p4_7_d3'],
                rec['p4_8_1'], rec['p4_8_2'], rec['p4_8_3'],
                rec['ph'], rec['temp'], rec['ec'], rec['tn'], rec['tp'], rec['cu'], rec['zn'],
                rec['transport'], rec['p_inch'], rec['p_hp'], rec['p_vol'],
                rec['t_cnt'], rec['t_max'], rec['t_tank'],
                rec['s_cnt'], rec['s_max'], rec['s_tank'],
                rec['calc_cap'], rec['freq'], rec['gw_up'], rec['gw_down']
            )
            folder_name = re.sub(r'[\\/:*?"<>|]', '_', f"{idx:02d}_{rec['farm']}")
            generated_files.append((w_path, f"{folder_name}/{os.path.basename(w_path)}"))
            generated_files.append((e_path, f"{folder_name}/{os.path.basename(e_path)}"))
            success_cnt += 1
            logs.append(f"[{idx}/{len(records)}] {msg}")
        except Exception as exc:
            logs.append(f"[{idx}/{len(records)}] ❌ 【{rec['farm']}】生成失敗：{exc}")

    if success_cnt == 0:
        raise gr.Error("全部場次皆生成失敗，請檢查各場必填資料與檢測數值：\n" + "\n".join(logs))

    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for src_p, arc_name in generated_files:
            zf.write(src_p, arc_name)

    header = f"🎉 批次生成完成！成功 {success_cnt}/{len(records)} 份（每份皆含 Word 計畫書 + Excel 計算表）。"
    return records, _batch_summary_df(records), header + "\n" + "\n".join(logs), zip_path

# ==========================================
# 智慧沼液沼渣肥分管理平台 - UI/UX 終極完美版（整合修改與批次生成）
# ==========================================
CSS = """
.gradio-container {
    max-width: 1400px !important;
    margin: auto !important;
    background-color: #f4f7f6 !important;
}

#system-header {
    background: linear-gradient(135deg, #286B57, #3E9B7F) !important;
    color: white !important;
    padding: 30px;
    border-radius: 15px;
    margin-bottom: 20px;
    box-shadow: 0 6px 12px rgba(0,0,0,0.15);
    text-align: center;
}
#system-header h1 { color: white !important; margin: 0; font-size: 2.2em; }
#system-header p { color: #e0e0e0 !important; font-size: 1.1em; margin-top: 10px;}

.primary-btn {
    background: linear-gradient(90deg, #286B57, #3E9B7F) !important;
    color: white !important;
    font-size: 1.15em !important;
    font-weight: bold !important;
    border-radius: 8px !important;
}

.prose, .prose *,
.prose h1, .prose h2, .prose h3, .prose h4, .prose h5, .prose h6,
.prose p, .prose span, .prose div, .prose strong, .prose li {
    color: #111111 !important;
}

.prose code {
    background-color: #e0e0e0 !important;
    color: #111111 !important;
    padding: 2px 4px;
    border-radius: 4px;
}

button[role="tab"] {
    color: #333333 !important;
    font-weight: bold !important;
    opacity: 1 !important;
}
button[role="tab"][aria-selected="true"] {
    color: #286B57 !important;
    border-bottom-color: #286B57 !important;
}

footer { display: none !important; }
"""


# 批次分析：沿用單筆核心，逐場重新載入，立即封存成果。
BATCH_DEC_COLS = ['序號','畜牧場','縣市','畜牧種類','處理方式','密度','混水比例','單次深度上限(mm，空白沿用)','載運方式','單車載重','車輛數','作業天數','統計期間']
def batch_dec_prepare(paths):
    rows=[]; records=[]; errors=[]
    for i,path in enumerate(paths or [],1):
        try:
            farm=D['parse'](Document(path))[0]
            county,animal,treatment=plan_metadata(path)
            rows.append([str(i),farm,county or '',animal,treatment,1,1,'','不進行車輛載運分析',14,1,120,'每月'])
            records.append((str(i),str(path),farm))
        except Exception as e: errors.append(f'{os.path.basename(path)}：{e}')
    return records,pd.DataFrame(rows,columns=BATCH_DEC_COLS),f'成功讀取 {len(records)} 份。'+'\n'+'\n'.join(errors),None

def batch_pack(records, runner, title):
    if not records: raise gr.Error('請先上傳計畫書')
    root=tempfile.mkdtemp(prefix='batch_analysis_')
    target=os.path.join(root,title+'.zip'); results=[]
    with zipfile.ZipFile(target,'w',zipfile.ZIP_DEFLATED) as z:
        for idx,path,farm in records:
            try:
                files,note=runner(idx,path,farm)
                if len(files)!=2 or not all(x and os.path.isfile(x) for x in files): raise ValueError('Word 或 Excel 未成功生成')
                folder=str(idx)+'_'+re.sub(r'[^\w\-]+','_',str(farm))
                for f,name in zip(files,['分析報告.docx','分析計算表.xlsx']): z.write(f,folder+'/'+name)
                results.append([idx,farm,'完成',note])
            except Exception as e: results.append([idx,farm,'失敗',str(e)])
        df=pd.DataFrame(results,columns=['序號','畜牧場','狀態','說明'])
        z.writestr('批次結果.csv',df.to_csv(index=False).encode('utf-8-sig'))
    return df,target

def batch_file_choices(paths):
    return gr.update(choices=[(f'{i}｜{os.path.basename(p)}',str(i)) for i,p in enumerate(paths or [],1)],value=None),{},None,None,None,'請選擇計畫書'

def batch_file_select(idx, mapping):
    return tuple((mapping or {}).get(str(idx),[None,None,None]))

def batch_file_save(idx,mapping,soil,gw,supply):
    if not idx: raise gr.Error('請先選擇計畫書')
    mapping=dict(mapping or {})
    mapping[str(idx)]=[soil,gw,supply]
    return mapping,f'已儲存第 {idx} 份計畫書的個別資料'

def batch_sources(idx,mode,mapping,soil,gw,supply=None):
    if mode=='各場個別上傳': return (mapping or {}).get(str(idx),[None,None,None])
    return soil,gw,supply

def batch_environment(paths,soil,gw,mode,mapping):
    records=[]
    for i,path in enumerate(paths or [],1):
        try: farm=D['parse'](Document(path))[0]
        except Exception: farm=os.path.basename(path)
        records.append((str(i),str(path),farm))
    def run(i,path,farm):
        local_soil,local_gw,_=batch_sources(i,mode,mapping,soil,gw)
        status,_,word,_,excel=environment_selected(path,'自行上傳肥分計畫書',None,local_soil,local_gw)
        if not word or not excel: raise ValueError(status)
        return [word,excel],status
    return batch_pack(records,run,'環境監測批次成果')

def batch_dec_run(records,table,soil,gw,supply,source_mode,mapping):
    df=pd.DataFrame(table,columns=BATCH_DEC_COLS).fillna('')
    if len(df)!=len(records or []) or df['序號'].astype(str).tolist()!=[r[0] for r in records]: raise gr.Error('請勿修改序號或新增刪除列')
    def run(i,path,farm):
        r=df.loc[df['序號'].astype(str)==i].iloc[0]
        if r['畜牧場']!=farm: raise ValueError('請勿修改畜牧場名稱')
        u=upload_selected_plan(path,'自行上傳肥分計畫書',None)
        land=u[2].copy(); st=u[3]; notes=[]
        local_soil,local_gw,local_supply=batch_sources(i,source_mode,mapping,soil,gw,supply)
        land['mix']=float(r['混水比例'])
        if str(r['單次深度上限(mm，空白沿用)']).strip(): land['depth_limit']=float(r['單次深度上限(mm，空白沿用)'])
        if local_soil:
            try: st=D['import_soil_monitoring'](local_soil,path)[0]
            except Exception as e: notes.append('土壤：'+str(e)); D['monitoring_sources']['soil']=None
        if local_gw:
            try: import_groundwater(local_gw,path)
            except Exception as e: notes.append('地下水：'+str(e)); D['monitoring_sources']['gw']=None
        sp=['尚無資料',None,None,365,100,None,None]
        if local_supply:
            try: sp=list(import_supply(local_supply,path)[:7])
            except Exception as e: notes.append('廢水：'+str(e))
        mode=str(r['載運方式']); period=str(r['統計期間'])
        if mode not in ['不進行車輛載運分析','僅載運沼液','載運混水後液體']: raise ValueError('載運方式不符')
        if period not in ['每日','每週','每月','每年']: raise ValueError('統計期間不符')
        args=[land,st,str(r['縣市']),str(r['畜牧種類']),str(r['處理方式']),float(r['密度']),*u[4:10],*sp,float(r['單車載重'] or 14),float(r['車輛數'] or 1),float(r['作業天數'] or 120),period,mode,True]
        status,word,excel,*_=D['export_web'](*args)
        return [word,excel], '；'.join(notes) or status
    return batch_pack(records,run,'施灌決策批次成果')

# Independent extension; original modules are not modified.
EXT_FIELDS={
'環境':['密度(t/m³)','土壤容重(kg/m³)','耕作深度(m)','目前Cu(mg/kg)','目前Zn(mg/kg)','Cu基準(mg/kg)','Zn基準(mg/kg)','作物年產量(kg/ha)','作物Cu(mg/kg)','作物Zn(mg/kg)','發酵天數','住宅距離(m)','採收前天數'],
'決策':['密度(t/m³)','N推薦(kg/ha/年)','P2O5推薦(kg/ha/年)','K2O推薦(kg/ha/年)','K(mg/L)','肥效(%)','飼養頭數','每頭年廢水(t)','每頭年氮(kg)','資源化比例(%)','播種日期','採收日期','基肥比例(%)','情境施灌量(t/年)','情境TN(mg/L)','情境次數(年)'],
'效益':['密度(t/m³)','年度廢水量(t)','一期水田比例(%)','二期水田比例(%)','旱田比例(%)','處理方案(0-5)','基線係數(選填)','方案係數(選填)','肥效(%)','化肥N(%)','每包重量(kg)','每包價格(元)','單車載重(t)','往返距離(km)','油耗(L/km)','油價(元/L)','每趟人力(元)','基線處理費(元/t)','方案處理費(元/t)','管線建置費(元)','年維護費(元)','補助(元/年)']}
EXT_FACTORS=[[24.5,29.5,25.3],[20.8,25.4,21.2],[20.6,25.3,21],[3.9,8.8,5.2],[3.6,8.3,4],[3.4,8.1,3.8]]
EXT_MODES=['三段式','農地再利用','管線再利用','三段式+發電','槽車+發電','管線+發電']
def ext_num(x):
    try:
        v=float(x); return v if math.isfinite(v) and v>=0 else None
    except (ValueError,TypeError): return None

def ext_load(paths,kind):
    rows=[]; errors=[]
    for i,p in enumerate(paths or [],1):
        try:
            farm,chem,lands,base,*_=D['parse'](Document(p)); r={'序號':str(i),'畜牧場':farm}
            r.update({k:'' for k in EXT_FIELDS[kind]}); r['密度(t/m³)']=1
            if kind=='決策':
                area=sum(float(x['面積']) for x in lands.values())
                # Plan nitrogen allocation, not an independently verified agronomic recommendation.
                if area and ext_num(chem.get('TN')) is not None:
                    r['N推薦(kg/ha/年)']=round(float(base.tons.sum())*float(chem['TN'])/1000/area,4)
                r['情境施灌量(t/年)']=float(base.tons.sum())
                r['情境TN(mg/L)']=chem.get('TN','')
                text='\n'.join(p.text for p in Document(p).paragraphs)
                m=re.search(r'登記飼養[^\n]{0,25}?([0-9,]+)\s*頭',text)
                if m: r['飼養頭數']=m.group(1).replace(',','')
            if kind=='效益': r.update({'肥效(%)':80,'化肥N(%)':16,'每包重量(kg)':40})
            rows.append(r)
        except Exception as e: errors.append(f'{i}: {e}')
    return pd.DataFrame(rows,columns=['序號','畜牧場']+EXT_FIELDS[kind]),'\n'.join(errors) or f'讀取 {len(rows)} 場；請確認參數；N預填為計畫施入氮量／實體農地面積，非獨立推薦值；磷鉀缺資料留白。'

def ext_calculate(path,r,kind,history=None):
    farm,chem,lands,base,*_=D['parse'](Document(path)); area=sum(float(x['面積']) for x in lands.values()); tons=float(base.tons.sum()); out=[]
    def n(k): return ext_num(r.get(k))
    def add(label,val,unit='',formula=None):
        if val is not None: out.append((label,val,unit,formula))
    density=n('密度(t/m³)'); vol=tons/density if density else None
    def load(k):
        c=ext_num(chem.get(k)); return c*vol/1000 if c is not None and vol is not None else None
    add('農地面積',area,'ha'); add('計畫年度施灌量',tons,'t'); add('年度體積',vol,'m³')
    if kind=='環境':
        bd=n('土壤容重(kg/m³)'); depth=n('耕作深度(m)'); yield_=n('作物年產量(kg/ha)')
        for metal in ['Cu','Zn']:
            initial=n(f'目前{metal}(mg/kg)'); limit=n(f'{metal}基準(mg/kg)'); uptake=n(f'作物{metal}(mg/kg)'); L=load(metal)
            if all(x is not None for x in [initial,limit,uptake,L,yield_]) and bd and depth and area:
                mass=area*10000*depth*bd; removal=yield_*area*uptake/1e6; delta=(L-removal)*1e6/mass
                add(metal+'年濃度變化',delta,'mg/kg/年')
                if initial>=limit: add(metal+'達基準年限',0,'年')
                elif delta>0: add(metal+'達基準年限',(limit-initial)/delta,'年')
                c=ext_num(chem.get(metal))
                if c and density:
                    for y in [10,20,30]: add(f'{metal} {y}年情境年施灌上限',max(0,((limit-initial)*mass/1e6/y+removal)*1000*density/c) if initial<limit else 0,'t/年')
        days=n('發酵天數'); dist=n('住宅距離(m)'); harvest=n('採收前天數')
        if days is not None and days<10: add('異味提醒','發酵少於10天；'+('住宅距離不足200m' if dist is not None and dist<200 else '建議確認住宅距離至少200m'))
        if harvest is not None and harvest<30: add('採收提醒','採收前一個月建議避免施用沼肥')
        if history:
            h=pd.read_excel(history); h.columns=[str(c).strip() for c in h.columns]
            if not {'日期','畜牧場'}.issubset(h.columns): raise ValueError('歷史檔需有日期、畜牧場欄')
            h=h[h['畜牧場'].astype(str).str.strip()==farm]; h['日期']=pd.to_datetime(h['日期'],errors='coerce'); h=h.dropna(subset=['日期'])
            for k in ['TN','TP','EC','Cu','Zn']:
                if k not in h: continue
                v=pd.to_numeric(h[k],errors='coerce'); v=v[v>=0].dropna()
                if len(v):
                    for label,value in [('平均',v.mean()),('最低',v.min()),('最高',v.max())]: add(k+label,float(value))
                    if len(v)>1 and v.mean()>0: add(k+'變異係數',float(v.std()/v.mean()*100),'%')
                    for m,g in h.groupby(h['日期'].dt.month):
                        a=pd.to_numeric(g[k],errors='coerce'); a=a[a>=0].dropna()
                        if len(a): add(f'{k} {m}月平均',float(a.mean()))
    elif kind=='決策':
        eff=n('肥效(%)'); eff=eff/100 if eff is not None and eff<=100 else None
        for k,amount in [('N',load('TN')),('P2O5',None if load('TP') is None else load('TP')*2.291),('K2O',None if n('K(mg/L)') is None or vol is None else n('K(mg/L)')*vol/1000*1.205)]:
            demand=n(k+'推薦(kg/ha/年)')
            if amount is not None: add(k+'年投入',amount,'kg')
            if demand is not None and amount is not None and eff is not None: add(k+'等效肥分缺口',max(0,demand*area-amount*eff),'kg')
        heads=n('飼養頭數'); w=n('每頭年廢水(t)'); nitrogen=n('每頭年氮(kg)'); ratio=n('資源化比例(%)'); demand=n('N推薦(kg/ha/年)')
        if ratio is not None and 0<ratio<=100 and nitrogen and demand:
            per=nitrogen*ratio/100; add('氮限制可消納頭數',math.floor(area*demand/per),'頭')
            if heads is not None:
                required=heads*per/demand; add('氮限制所需面積',required,'ha'); add('面積缺口',max(0,required-area),'ha')
        if heads is not None and w is not None and ratio is not None and ratio<=100: add('目標資源化廢水',heads*w*ratio/100,'t'); add('超出計畫量',max(0,heads*w*ratio/100-tons),'t')
        for crop in base.crop.unique():
            c=str(crop); add(c+'施灌建議','水田追肥隨水漫灌；插秧一個月後不宜施用' if '稻' in c else '果樹可灑施、溝灌或水帶；坡地注意逕流' if '果' in c else '基肥可注入或灑施；作畦旱作可溝灌')
        start=pd.to_datetime(r.get('播種日期'),errors='coerce'); end=pd.to_datetime(r.get('採收日期'),errors='coerce'); frac=n('基肥比例(%)')
        if pd.notna(start) and pd.notna(end) and end-start>=pd.Timedelta(days=30) and frac is not None and frac<=100:
            cutoff=end-pd.Timedelta(days=30); add('基肥日期',str(start.date())); add('基肥量',tons*frac/100,'t'); add('追肥候選期間',f'{start.date()} 至 {cutoff.date()}'); add('追肥量',tons*(1-frac/100),'t'); add('停施起日',str(cutoff.date()))
        st=n('情境施灌量(t/年)'); sc=n('情境TN(mg/L)'); se=n('情境次數(年)')
        if st is not None and sc is not None and density: add('情境年氮負荷',st/density*sc/1000,'kg'); add('情境施灌量差',st-tons,'t')
        if st is not None and se: add('情境單次施灌量',st/se,'t')
    else:
        w=n('年度廢水量(t)'); shares=[n(k) for k in ['一期水田比例(%)','二期水田比例(%)','旱田比例(%)']]; mode=n('處理方案(0-5)'); b=n('基線係數(選填)'); f=n('方案係數(選填)')
        if mode is not None and mode in range(6) and all(x is not None for x in shares) and abs(sum(shares)-100)<1e-6:
            b=sum(x*y/100 for x,y in zip(shares,EXT_FACTORS[0])) if b is None else b; f=sum(x*y/100 for x,y in zip(shares,EXT_FACTORS[int(mode)])) if f is None else f
        if w is not None and b is not None and f is not None:
            add('基線碳排',w*b/1000,'t CO₂e'); add('方案碳排',w*f/1000,'t CO₂e'); add('減碳潛量',w*(b-f)/1000,'t CO₂e')
        eff=n('肥效(%)'); fn=n('化肥N(%)'); bag=n('每包重量(kg)'); price=n('每包價格(元)'); L=load('TN'); saving=None
        if L is not None and eff is not None and eff<=100 and fn and fn<=100 and bag:
            bags=L*eff/fn/bag; add('等效氮肥包數',bags,'包'); add('等效化肥重量',bags*bag,'kg')
            if price is not None: saving=bags*price; add('潛在化肥節省',saving,'元')
        cap=n('單車載重(t)'); distance=n('往返距離(km)'); fuel=n('油耗(L/km)'); fp=n('油價(元/L)'); labor=n('每趟人力(元)'); transport=None
        if cap and w is not None:
            trips=math.ceil(w/cap); add('年度載運車次',trips,'趟')
            if all(x is not None for x in [distance,fuel,fp,labor]): transport=trips*(distance*fuel*fp+labor); add('運輸成本',transport,'元')
        bc=n('基線處理費(元/t)'); pc=n('方案處理費(元/t)'); maint=n('年維護費(元)'); subsidy=n('補助(元/年)'); investment=n('管線建置費(元)')
        if w is not None and bc is not None and pc is not None:
            diff=w*(bc-pc); add('處理成本節省',diff,'元')
            if all(x is not None for x in [saving,transport,maint,subsidy]):
                net=diff+saving-transport-maint+subsidy; add('年度淨效益',net,'元')
                if investment is not None and net>0: add('簡單投資回收期',investment/net,'年')
    return farm,out

def ext_run(paths,table,kind,history):
    if not paths: raise gr.Error('請上傳計畫書')
    root=tempfile.mkdtemp(); summary=[]; zpath=os.path.join(root,kind+'新增分析.zip')
    with zipfile.ZipFile(zpath,'w',zipfile.ZIP_DEFLATED) as z:
        for _,r in pd.DataFrame(table).iterrows():
            try:
                i=int(r['序號']); assert 1<=i<=len(paths); farm,rows=ext_calculate(paths[i-1],r,kind,history); assert farm==r['畜牧場'],'場名不符'
                d=Document(); style=d.styles['Normal']; style.font.name='DFKai-SB'; style.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'標楷體'); d.add_heading(farm+'｜'+kind+'新增分析',0); d.add_paragraph('情境估算；參考公司簡報第23、27–30、52–57、61頁。非合規或碳權認證。')
                t=d.add_table(rows=1,cols=3); t.rows[0].cells[0].text='項目'; t.rows[0].cells[1].text='結果'; t.rows[0].cells[2].text='單位'
                wb=openpyxl.Workbook(); ws=wb.active; ws.title='分析結果'; ws.append(['項目','結果','單位']); inp=wb.create_sheet('輸入參數'); inp.append(['參數','值']);
                for k in EXT_FIELDS[kind]: inp.append([k,str(r.get(k,'')) if pd.notna(r.get(k,'')) else ''])
                for label,v,u,_ in rows:
                    vals=[label,round(v,6) if isinstance(v,(float,np.floating)) else v,u]; ws.append(vals); cells=t.add_row().cells
                    for c,val in zip(cells,vals): c.text=str(val)
                    summary.append([farm,label,vals[1],u])
                for sheet in wb:
                    for rr in sheet:
                        for c in rr: c.font=Font(name='標楷體')
                    sheet.column_dimensions['A'].width=40; sheet.column_dimensions['B'].width=45; sheet.column_dimensions['C'].width=20
                a=os.path.join(root,f'{i}.docx'); b=os.path.join(root,f'{i}.xlsx'); d.save(a); wb.save(b); z.write(a,f'{i}/分析報告.docx'); z.write(b,f'{i}/分析結果.xlsx')
            except Exception as e: summary.append([str(r.get('畜牧場','')),'執行錯誤',str(e),''])
        df=pd.DataFrame(summary,columns=['畜牧場','項目','結果','單位']); z.writestr('總表.csv',df.to_csv(index=False).encode('utf-8-sig'))
    return df,zpath

def ext_ui(kind, files=None):
    gr.Markdown('上傳一份或多份計畫書，讀取後逐場填寫參數。空白不視為零；研究情境非正式法規判定。')
    if files is None: files=gr.File(file_count='multiple',file_types=['.docx'],type='filepath',label='肥分計畫書')
    load=gr.Button('讀取計畫書'); status=gr.Textbox(interactive=False); table=gr.Dataframe(headers=['序號','畜牧場']+EXT_FIELDS[kind],datatype='str',type='pandas',interactive=True)
    history=gr.File(file_types=['.xlsx'],type='filepath',label='歷史檢測總表（日期、畜牧場、TN、TP、EC、Cu、Zn）',visible=kind=='環境'); run=gr.Button('執行新增分析',variant='primary'); result=gr.Dataframe(interactive=False); download=gr.File(label='Word、Excel 批次 ZIP')
    if kind=='效益': gr.Markdown('方案代碼：'+ '；'.join(f'{i}={v}' for i,v in enumerate(EXT_MODES))+'。無運輸或維護成本時請明確填0。')
    load.click(lambda p:ext_load(p,kind),files,[table,status]); files.change(lambda: (None,'請重新讀取計畫書'),[],[table,status]); run.click(lambda p,t,h:ext_run(p,t,kind,h),[files,table,history],[result,download],concurrency_id='system',concurrency_limit=1)

with gr.Blocks(title='智慧沼液沼渣肥分管理平台', css=CSS, theme=gr.themes.Base()) as demo:

    gr.HTML("""
    <div id="system-header">
        <h1>🌿 智慧沼液沼渣肥分管理平台</h1>
        <p>自動生成計畫書（單筆／批次多份） → 環境監測分析 → 施灌決策輔助</p>
    </div>
    """)

    # ==========================================
    # 模組 01：肥分計畫書生成（單筆 + 批次多份）
    # ==========================================
    with gr.Tab('📄 01｜肥分計畫書生成'):
        shared_plan = gr.State(None)

        with gr.Tabs():
            # ---------- 子分頁 1：單筆生成 ----------
            with gr.Tab('📝 單筆申請書生成'):
                gr.Markdown("""
                ### 📘 模組簡介
                本模組可依據畜牧場基本資料、沼液檢測報告與農地清冊，**自動生成依原計畫書格式的 Word 申請計畫書**（含封面、展延對照、頁尾「申請書1、2…」自動編號、1～8 項勾選表、各作物施灌量與深度計算、停灌標準與監測頻率），並同步產出**內建連動公式的 Excel 計算表**（支援 10 種常見作物與多作物智慧輪作期數分配）。

                **📌 執行前請先準備以下資料與檔案：**
                1. **【必備】農地資料 Excel 檔（`.xlsx`）**：需包含編號、縣市、鄉鎮、地段、地號、面積(公頃)、業者提供-土地所有權人、有無地下水井、種植作物、土壤質地、座標與監測點。
                2. **【二擇一】沼液檢測數據**：可直接於下方手動輸入 7 項檢測值，或上傳**多廠商檢測總表 Excel**（系統將自動讀取第 4 分頁比對場名）。
                3. **【選填】基本設定與背景值**：畜牧場基本資訊、第四頁 1～8 項勾選條件、輸送方式規格、地下水上下游氨氮背景值（用於自動計算停灌標準）。
                """)

                with gr.Row():
                    with gr.Column(scale=1):
                        gr.Markdown("### 📂 檔案上傳與基本資料")
                        detail_land_file = gr.File(label='1. 農地資料 Excel（必備，.xlsx）', file_types=['.xlsx'], type='filepath')
                        detail_test_file = gr.File(label='2. 多廠商檢測總表 Excel（選填，自動讀取第 4 分頁）', file_types=['.xlsx'], type='filepath')

                        in_applicant = gr.Textbox(label='申請人 / 採樣人姓名', placeholder='例：鍾德利')
                        in_county = gr.Textbox(label='所在縣市', placeholder='例：雲林縣')
                        in_farm = gr.Textbox(label='畜牧場名稱', placeholder='例：佑紋')
                        in_sample_date = gr.Textbox(label='採樣日期（如 1150707 或 115/7/7，將帶入表1下方）', placeholder='例：1150707')
                        in_agency = gr.Textbox(label='檢測單位', value='台宇環境科技股份有限公司')
                        in_include_hist = gr.Checkbox(label='顯示「歷年數值級距表」', value=True)

                    with gr.Column(scale=2):
                        gr.Markdown("### 📝 申請表勾選與檢測數據")

                        with gr.Accordion('二、第四頁申請表 1～8 項勾選', open=True):
                            with gr.Row():
                                p4_1 = gr.Radio(['不勾選', '非草食性動物（養豬／沼液）', '草食性動物（養牛／沼液沼渣）'], value='非草食性動物（養豬／沼液）', label='1. 畜牧業種類')
                                p4_3 = gr.Radio(['不勾選', '經厭氧發酵後', '經厭氧發酵後再經曝氣處理後'], value='經厭氧發酵後', label='3. 沼液、沼渣')
                            with gr.Row():
                                p4_2 = gr.Radio(['不勾選', '五天', '十天', '個別計畫審查結果核定'], value='十天', label='2. 厭氧發酵天數')
                                p4_2_days = gr.Textbox(label='↳ 核定天數')
                            with gr.Row():
                                p4_4 = gr.Radio(['不勾選', '紅泥沼氣收集袋', '其他'], value='紅泥沼氣收集袋', label='4. 沼氣收集方式')
                                p4_4_other = gr.Textbox(label='↳ 其他說明')
                            with gr.Row():
                                p4_5 = gr.Radio(['不勾選', '為申請之使用者所有', '共同執行合約或出具同意書'], value='共同執行合約或出具同意書', label='5. 施灌農地')
                                p4_6 = gr.Radio(['不勾選', '溝灌', '漫灌', '以灌溉水混合溝灌或漫灌'], value='以灌溉水混合溝灌或漫灌', label='6. 施灌方式')
                            with gr.Row():
                                p4_7_choices = gr.CheckboxGroup(['不勾選', '厭氧發酵設施', '其他貯存設施', '曝氣處理設施'], value=['不勾選'], label='7. 應變緩衝設施')
                                p4_7_total = gr.Textbox(label='總緩衝天數', visible=False)
                                p4_7_d1 = gr.Textbox(label='厭氧設施天數', visible=False)
                                p4_7_d2 = gr.Textbox(label='其他貯存天數', visible=False)
                                p4_7_d3 = gr.Textbox(label='曝氣設施天數', visible=False)
                            with gr.Row():
                                p4_8_1 = gr.Radio(['不勾選', '是', '否'], value='否', label='8-(1) 全量施灌')
                                p4_8_2 = gr.Radio(['不勾選', '是', '否'], value='不勾選', label='8-(2) 排放於地面水體')
                                p4_8_3 = gr.Radio(['不勾選', '願意保留', '無須保留'], value='不勾選', label='8-(3) 水污許可證')

                        with gr.Accordion('三、沼液檢測數據（可手動填寫或匯入）', open=True):
                            detail_import = gr.Button('依畜牧場名稱匯入檢測數據')
                            detail_import_status = gr.Textbox(label='檢測匯入狀態', interactive=False)
                            with gr.Row():
                                in_ph = gr.Number(label='pH')
                                in_temp = gr.Number(label='水溫 (℃)')
                                in_ec = gr.Number(label='EC (µS/cm)')
                                in_tn = gr.Number(label='TN (mg/L)')
                            with gr.Row():
                                in_tp = gr.Textbox(label='TP (mg/L，可填 ND)', placeholder='例：13.8 或 ND<0.05')
                                in_cu = gr.Textbox(label='Cu (mg/L，可填 ND)', placeholder='例：0.06 或 ND<0.023')
                                in_zn = gr.Textbox(label='Zn (mg/L，可填 ND)', placeholder='例：0.36 或 ND<0.024')

                        with gr.Accordion('四、輸送方式、載運頻率即時試算與地下水背景值', open=True):
                            in_transport = gr.Radio(['不填寫', '管線', '密閉式槽車', '施灌車附載貯水桶'], value='不填寫', label='3-1 輸(運)送方式（選填；即使不填寫，施灌作業仍會預設以每車 14 噸計算）')
                            with gr.Row(visible=False) as pipe_row:
                                in_p_inch = gr.Textbox(label='管徑(英吋)')
                                in_p_hp = gr.Textbox(label='沉水馬達(HP)')
                                in_p_vol = gr.Textbox(label='施灌量(公噸/分)')
                            with gr.Row(visible=False) as truck_row:
                                in_t_cnt = gr.Textbox(label='車輛數(輛)')
                                in_t_max = gr.Textbox(label='最大載運(公噸)')
                                in_t_tank = gr.Textbox(label='槽體裝載量(公噸)')
                            with gr.Row(visible=False) as tank_row:
                                in_s_cnt = gr.Textbox(label='車輛數(輛)')
                                in_s_max = gr.Textbox(label='最大載運量(公噸)')
                                in_s_tank = gr.Textbox(label='貯水桶裝載量(公噸)')
                            with gr.Row():
                                in_calc_cap = gr.Number(label='計算車次用單車載重（公噸/車次，未填預設 14）', value=14)
                                in_freq = gr.Radio(['每週（÷52週）', '每月（÷12月）', '每日（÷365天）', '每年（總車次）'], value='每週（÷52週）', label='(3) 施灌方式呈現之載運頻率')
                            freq_preview_md = gr.Markdown("ℹ️ 上傳「農地資料 Excel」並輸入「總氮 TN」後，此處將即時試算載運車次與四種頻率說明。")
                            with gr.Row():
                                in_gw_up = gr.Textbox(label='上游氨氮背景值（mg/L，選填，可填 ND）', placeholder='例：0.12 或 ND<0.024')
                                in_gw_down = gr.Textbox(label='下游氨氮背景值（mg/L，選填，可填 ND）', placeholder='例：0.18 或 <0.04')

                gr.Markdown("---")
                pbutton = gr.Button('🚀 生成肥分計畫書（Word + Excel）', variant='primary', elem_classes="primary-btn")
                pstatus = gr.Textbox(label='執行狀態與摘要', interactive=False)
                with gr.Row():
                    pword = gr.File(label='⬇️ 下載 Word 計畫書')
                    pexcel = gr.File(label='⬇️ 下載 Excel 計算表')

            # ---------- 子分頁 2：批次多份生成 ----------
            with gr.Tab('📦 批次多份申請書生成'):
                batch_state = gr.State([])
                gr.Markdown("""
                ### 📦 批次生成說明
                1. 一次上傳 **多個農地資料 Excel（`.xlsx`）**，並上傳 **同一份統整檢測總表 Excel（選填）**。
                2. 按下 **「📥 讀取所有農地檔並自動配對檢測數據」**，系統會自動依檔名辨識畜牧場並帶入各場檢測數據與預估車次。
                3. 從下拉選單切換每一場，**個別勾選**需要的第四頁項目、修改檢測值或選擇呈現頻率（亦可一鍵將勾選套用至全部場次）。
                4. 按下 **「🚀 批次生成全部申請書」**，一次產出所有畜牧場的 Word + Excel 並打包成 ZIP 下載。
                """)

                with gr.Row():
                    with gr.Column(scale=1):
                        b_land_files = gr.File(label='1. 上傳多個農地資料 Excel（可複選，.xlsx）', file_count='multiple', file_types=['.xlsx'], type='filepath')
                        b_test_file = gr.File(label='2. 統整檢測總表 Excel（選填，共用第 4 分頁）', file_types=['.xlsx'], type='filepath')
                        with gr.Row():
                            b_default_agency = gr.Textbox(label='預設檢測單位', value='台宇環境科技股份有限公司')
                            b_default_cap = gr.Number(label='預設單車載重（公噸）', value=14)
                        b_default_sample_date = gr.Textbox(label='預設採樣日期（選填，如 1150707 或 115/7/7；有輸入則優先帶入表1下方）', placeholder='留白則自動從統整檢測總表帶入')
                        b_load_btn = gr.Button('📥 讀取所有農地檔並自動配對檢測數據', variant='primary', elem_classes="primary-btn")
                        b_status = gr.Textbox(label='批次讀取／編輯狀態', interactive=False)

                    with gr.Column(scale=2):
                        gr.Markdown("### 📋 已載入場次總覽")
                        b_summary_table = gr.Dataframe(interactive=False)

                gr.Markdown("---")
                gr.Markdown("### ✏️ 個別場次勾選與細部設定")
                with gr.Row():
                    b_selector = gr.Dropdown(label='選擇要編輯的畜牧場場次', choices=[], value=None, scale=2)
                    b_rematch_btn = gr.Button('🔄 依目前場名重新配對檢測總表', scale=1)

                with gr.Row():
                    with gr.Column(scale=1):
                        b_applicant = gr.Textbox(label='申請人 / 採樣人姓名')
                        b_county = gr.Textbox(label='所在縣市')
                        b_farm = gr.Textbox(label='畜牧場名稱')
                        b_sample_date = gr.Textbox(label='採樣日期（如 1150707 或 115/7/7，將帶入表1下方）', placeholder='例：1150707')
                        b_agency = gr.Textbox(label='檢測單位', value='台宇環境科技股份有限公司')
                        b_include_hist = gr.Checkbox(label='顯示「歷年數值級距表」', value=True)

                    with gr.Column(scale=2):
                        with gr.Accordion('第四頁申請表 1～8 項勾選（此場個別設定）', open=True):
                            with gr.Row():
                                bp4_1 = gr.Radio(['不勾選', '非草食性動物（養豬／沼液）', '草食性動物（養牛／沼液沼渣）'], value='非草食性動物（養豬／沼液）', label='1. 畜牧業種類')
                                bp4_3 = gr.Radio(['不勾選', '經厭氧發酵後', '經厭氧發酵後再經曝氣處理後'], value='經厭氧發酵後', label='3. 沼液、沼渣')
                            with gr.Row():
                                bp4_2 = gr.Radio(['不勾選', '五天', '十天', '個別計畫審查結果核定'], value='十天', label='2. 厭氧發酵天數')
                                bp4_2_days = gr.Textbox(label='↳ 核定天數')
                            with gr.Row():
                                bp4_4 = gr.Radio(['不勾選', '紅泥沼氣收集袋', '其他'], value='紅泥沼氣收集袋', label='4. 沼氣收集方式')
                                bp4_4_other = gr.Textbox(label='↳ 其他說明')
                            with gr.Row():
                                bp4_5 = gr.Radio(['不勾選', '為申請之使用者所有', '共同執行合約或出具同意書'], value='共同執行合約或出具同意書', label='5. 施灌農地')
                                bp4_6 = gr.Radio(['不勾選', '溝灌', '漫灌', '以灌溉水混合溝灌或漫灌'], value='以灌溉水混合溝灌或漫灌', label='6. 施灌方式')
                            with gr.Row():
                                bp4_7_choices = gr.CheckboxGroup(['不勾選', '厭氧發酵設施', '其他貯存設施', '曝氣處理設施'], value=['不勾選'], label='7. 應變緩衝設施')
                                bp4_7_total = gr.Textbox(label='總緩衝天數', visible=False)
                                bp4_7_d1 = gr.Textbox(label='厭氧設施天數', visible=False)
                                bp4_7_d2 = gr.Textbox(label='其他貯存天數', visible=False)
                                bp4_7_d3 = gr.Textbox(label='曝氣設施天數', visible=False)
                            with gr.Row():
                                bp4_8_1 = gr.Radio(['不勾選', '是', '否'], value='否', label='8-(1) 全量施灌')
                                bp4_8_2 = gr.Radio(['不勾選', '是', '否'], value='不勾選', label='8-(2) 排放於地面水體')
                                bp4_8_3 = gr.Radio(['不勾選', '願意保留', '無須保留'], value='不勾選', label='8-(3) 水污許可證')

                        with gr.Accordion('沼液檢測數據（此場數值，可修改）', open=True):
                            with gr.Row():
                                b_ph = gr.Number(label='pH')
                                b_temp = gr.Number(label='水溫 (℃)')
                                b_ec = gr.Number(label='EC (µS/cm)')
                                b_tn = gr.Number(label='TN (mg/L)')
                            with gr.Row():
                                b_tp = gr.Textbox(label='TP (mg/L，可填 ND)', placeholder='例：13.8 或 ND<0.05')
                                b_cu = gr.Textbox(label='Cu (mg/L，可填 ND)', placeholder='例：0.06 或 ND<0.023')
                                b_zn = gr.Textbox(label='Zn (mg/L，可填 ND)', placeholder='例：0.36 或 ND<0.024')

                        with gr.Accordion('輸送方式、載運頻率與地下水背景值（此場設定）', open=True):
                            b_transport = gr.Radio(['不填寫', '管線', '密閉式槽車', '施灌車附載貯水桶'], value='不填寫', label='3-1 輸(運)送方式')
                            with gr.Row(visible=False) as b_pipe_row:
                                b_p_inch = gr.Textbox(label='管徑(英吋)')
                                b_p_hp = gr.Textbox(label='沉水馬達(HP)')
                                b_p_vol = gr.Textbox(label='施灌量(公噸/分)')
                            with gr.Row(visible=False) as b_truck_row:
                                b_t_cnt = gr.Textbox(label='車輛數(輛)')
                                b_t_max = gr.Textbox(label='最大載運(公噸)')
                                b_t_tank = gr.Textbox(label='槽體裝載量(公噸)')
                            with gr.Row(visible=False) as b_tank_row:
                                b_s_cnt = gr.Textbox(label='車輛數(輛)')
                                b_s_max = gr.Textbox(label='最大載運量(公噸)')
                                b_s_tank = gr.Textbox(label='貯水桶裝載量(公噸)')
                            with gr.Row():
                                b_calc_cap = gr.Number(label='計算車次用單車載重（公噸/車次，預設 14）', value=14)
                                b_freq = gr.Radio(['每週（÷52週）', '每月（÷12月）', '每日（÷365天）', '每年（總車次）'], value='每週（÷52週）', label='(3) 施灌方式呈現之載運頻率')
                            b_freq_preview = gr.Markdown("ℹ️ 載入並選擇場次後，將顯示該場即時載運車次試算。")
                            with gr.Row():
                                b_gw_up = gr.Textbox(label='上游氨氮背景值（可填 ND）')
                                b_gw_down = gr.Textbox(label='下游氨氮背景值（可填 ND）')

                with gr.Row():
                    b_save_btn = gr.Button('💾 儲存此場設定', variant='secondary')
                    b_apply_all_btn = gr.Button('📋 將目前勾選／輸送／頻率套用至全部場次', variant='secondary')
                gr.Markdown("---")
                b_gen_btn = gr.Button('🚀 批次生成全部申請書（打包 ZIP 下載）', variant='primary', elem_classes="primary-btn")
                b_gen_status = gr.Textbox(label='批次生成結果明細', lines=6, interactive=False)
                b_zip_out = gr.File(label='⬇️ 下載全部申請書壓縮檔（.zip，內含各場 Word + Excel）')

    # ==========================================
    # 模組 02：環境監測分析
    # ==========================================
    with gr.Tab('🔬 02｜環境監測分析'):
        eb_files=gr.File(label='肥分計畫書',file_count='multiple',file_types=['.docx'],type='filepath')
        eb_mode=gr.Radio(['共用資料','各場個別上傳'],value='共用資料',label='監測資料上傳方式')
        eb_mapping=gr.State({})
        with gr.Column() as eb_shared:
            eb_soil=gr.File(label='共用土壤監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
            eb_gw=gr.File(label='共用地下水監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
        with gr.Column(visible=False) as eb_individual:
            eb_pick=gr.Dropdown(choices=[],label='選擇計畫書（依上傳序號）')
            eb_is=gr.File(label='個別土壤監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
            eb_ig=gr.File(label='個別地下水監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
            eb_iw=gr.File(label='個別廢水資料 Excel（選填）',file_types=['.xlsx'],type='filepath',visible=False)
            eb_save=gr.Button('儲存此場監測資料')
            eb_note=gr.Textbox(label='個別資料儲存狀態',interactive=False)
        eb_mode.change(lambda m:(gr.update(visible=m=='共用資料'),gr.update(visible=m=='各場個別上傳')),eb_mode,[eb_shared,eb_individual])
        eb_files.change(batch_file_choices,eb_files,[eb_pick,eb_mapping,eb_is,eb_ig,eb_iw,eb_note])
        eb_pick.change(batch_file_select,[eb_pick,eb_mapping],[eb_is,eb_ig,eb_iw])
        eb_save.click(batch_file_save,[eb_pick,eb_mapping,eb_is,eb_ig,eb_iw],[eb_mapping,eb_note])
        eb_run=gr.Button('執行所有計畫書環境分析',variant='primary')
        eb_result=gr.Dataframe(interactive=False)
        eb_zip=gr.File(label='下載批次成果 ZIP')
        eb_run.click(batch_environment,[eb_files,eb_soil,eb_gw,eb_mode,eb_mapping],[eb_result,eb_zip],concurrency_id='system',concurrency_limit=1)

        with gr.Accordion('個別計畫書詳細結果與下載',open=False):
            with gr.Row():
                with gr.Column(scale=1):
                    gr.Markdown("### 📂 上傳設定")
                    efile = gr.Dropdown(label='選擇已上傳計畫書',choices=[])
                    euse = gr.Radio(['自行上傳肥分計畫書', '沿用第一部分生成的肥分計畫書'], value='自行上傳肥分計畫書', label='肥分計畫書來源')
                    esoil = gr.File(label='土壤監測 Excel（選填）', file_types=['.xlsx'], type='filepath')
                    egw = gr.File(label='地下水監測 Excel（選填）', file_types=['.xlsx'], type='filepath')
                    ebutton = gr.Button('🔬 執行環境分析', variant='primary', elem_classes="primary-btn")
                    estatus = gr.Textbox(label='狀態', interactive=False)

                with gr.Column(scale=2):
                    gr.Markdown("### 📊 分析結果")
                    gr.Markdown("### 污染物負荷")
                    etable = gr.Dataframe(interactive=False)
                    emonitor = gr.Dataframe(label='有效監測分析', interactive=False, visible=False)
                    with gr.Row():
                        eword = gr.File(label='⬇️ 下載環境監測報告 Word')
                        emexcel = gr.File(label='⬇️ 下載完整環境監測分析 Excel')

        eb_files.change(lambda p: gr.update(choices=[(os.path.basename(x),x) for x in (p or [])],value=(p or [None])[0]),eb_files,efile)
        with gr.Accordion('進階環境分析',open=False):
            ext_ui('環境',eb_files)

    # ==========================================

    # 模組 03：施灌決策輔助
    # ==========================================
    with gr.Tab("📊 03｜施灌決策輔助"):
        db_files=gr.File(label='肥分計畫書',file_count='multiple',file_types=['.docx'],type='filepath')
        db_state=gr.State([])
        db_load=gr.Button('讀取所有計畫書')
        db_status=gr.Textbox(label='讀取狀態',interactive=False)
        db_table=gr.Dataframe(headers=BATCH_DEC_COLS,datatype='str',type='pandas',interactive=True,row_count=(0,'dynamic'),col_count=(len(BATCH_DEC_COLS),'fixed'),label='各場參數（可編輯；序號及場名不可修改）')
        db_mode=gr.Radio(['共用資料','各場個別上傳'],value='共用資料',label='監測資料上傳方式')
        db_mapping=gr.State({})
        with gr.Column() as db_shared:
            db_soil=gr.File(label='共用土壤監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
            db_gw=gr.File(label='共用地下水監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
            db_supply=gr.File(label='共用廢水資料 Excel（選填）',file_types=['.xlsx'],type='filepath')
        with gr.Column(visible=False) as db_individual:
            db_pick=gr.Dropdown(choices=[],label='選擇計畫書（依上傳序號）')
            db_is=gr.File(label='個別土壤監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
            db_ig=gr.File(label='個別地下水監測 Excel（選填）',file_types=['.xlsx'],type='filepath')
            db_iw=gr.File(label='個別廢水資料 Excel（選填）',file_types=['.xlsx'],type='filepath',visible=True)
            db_save=gr.Button('儲存此場監測資料')
            db_note=gr.Textbox(label='個別資料儲存狀態',interactive=False)
        db_mode.change(lambda m:(gr.update(visible=m=='共用資料'),gr.update(visible=m=='各場個別上傳')),db_mode,[db_shared,db_individual])
        db_files.change(batch_file_choices,db_files,[db_pick,db_mapping,db_is,db_ig,db_iw,db_note])
        db_pick.change(batch_file_select,[db_pick,db_mapping],[db_is,db_ig,db_iw])
        db_save.click(batch_file_save,[db_pick,db_mapping,db_is,db_ig,db_iw],[db_mapping,db_note])
        db_run=gr.Button('執行所有計畫書決策分析及生成報告',variant='primary')
        db_result=gr.Dataframe(interactive=False)
        db_zip=gr.File(label='下載批次成果 ZIP')
        db_load.click(batch_dec_prepare,db_files,[db_state,db_table,db_status,db_zip],concurrency_id='system',concurrency_limit=1)
        db_files.change(lambda: ([],None,'請重新讀取計畫書',None),[],[db_state,db_table,db_status,db_zip])
        db_run.click(batch_dec_run,[db_state,db_table,db_soil,db_gw,db_supply,db_mode,db_mapping],[db_result,db_zip],concurrency_id='system',concurrency_limit=1)

        with gr.Accordion('進階施灌決策',open=False):
            ext_ui('決策',db_files)
        with gr.Accordion('個別計畫書詳細設定及成果',open=False):
            with gr.Tabs():
                with gr.Tab('01｜資料上傳'):
                    with gr.Row():
                        with gr.Column(scale=1):
                            gr.Markdown("### 📂 計畫書來源設定")
                            plan_source = gr.Radio(['自行上傳肥分計畫書','沿用第一部分生成的肥分計畫書'], value='自行上傳肥分計畫書', label='肥分計畫書來源')
                            plan_file = gr.Dropdown(label='選擇已上傳計畫書',choices=[])
                            upload_button = gr.Button('📥 讀取肥分計畫書', variant='primary', elem_classes="primary-btn")
                            active_plan = gr.State(None)

                        with gr.Column(scale=2):
                            gr.Markdown("### 📋 讀取結果")
                            upload_status = gr.Textbox(label='資料讀取狀態', interactive=False)
                            gr.Markdown("### 畜牧場基本資料")
                            summary_table = gr.Dataframe(interactive=False)

                with gr.Tab('02｜參數設定'):
                    with gr.Row():
                        with gr.Column(scale=1):
                            with gr.Accordion('畜牧場基本資料', open=True):
                                with gr.Row():
                                    county = gr.Dropdown(COUNTY_CHOICES, value=None, allow_custom_value=True, label='縣市')
                                    animal = gr.Dropdown(['未確認', '豬', '牛', '其他'], value='未確認', label='畜牧種類')
                                    treatment = gr.Dropdown(['未確認', '厭氧發酵（未曝氣）', '厭氧發酵後曝氣', '曝氣處理', '其他'], value='未確認', label='處理方式')
                                density = gr.Number(value=1, label='沼液密度(t/m³)')
                                show_ranges = gr.Checkbox(value=True, label='呈現歷年沼液數值級距')

                            with gr.Accordion('沼液檢測資料', open=True):
                                with gr.Row():
                                    ph = gr.Number(label='酸鹼值（pH）')
                                    ec = gr.Number(label='導電度（μS/cm）')
                                with gr.Row():
                                    tn = gr.Number(label='總氮（mg/L）')
                                    tp = gr.Number(label='總磷（mg/L）')
                                with gr.Row():
                                    cu = gr.Number(label='銅（mg/L）')
                                    zn = gr.Number(label='鋅（mg/L）')

                        with gr.Column(scale=1):
                            with gr.Accordion('農地施灌參數', open=False):
                                land_table = gr.Dataframe(label='農地施灌設定', type='pandas', datatype='str', interactive=True)

                            with gr.Accordion('土壤污染監測', open=False):
                                soil_excel_file = gr.File(label='歷年土壤監測 Excel', file_types=['.xlsx'], type='filepath')
                                soil_import_button = gr.Button('自動配對並匯入土壤資料', variant='primary')
                                soil_import_status = gr.Textbox(label='匯入結果', interactive=False)
                                soil_preview = gr.Dataframe(label='背景值及年度監測比較', interactive=False, visible=False)
                                soil_table = gr.State(None)
                                soil_display = gr.Dataframe(label='決策參考資料', interactive=False, visible=False)

                            with gr.Accordion('地下水污染監測', open=False):
                                gw_file = gr.File(label='歷年地下水監測 Excel', file_types=['.xlsx'], type='filepath')
                                gw_button = gr.Button('自動匯入及分析地下水')
                                gw_status = gr.Textbox(label='匯入狀態', interactive=False)
                                gw_table = gr.Dataframe(label='地下水監測判讀', interactive=False)
                                gw_compare = gr.Dataframe(label='上下游比較', interactive=False)
                                gw_download = gr.File(label='地下水公式分析 Excel')

                        with gr.Column(scale=1):
                            with gr.Accordion('廢水供需平衡設定', open=False):
                                supply_template = gr.File(value=make_supply_template(), label='下載廢水資料範本', interactive=False)
                                supply_file = gr.File(label='上傳廢水資料 Excel', file_types=['.xlsx'], type='filepath')
                                supply_import = gr.Button('自動匯入廢水資料')
                                supply_status = gr.Textbox(label='匯入狀態', interactive=False)
                                supply_mode = gr.Dropdown(['尚無資料', '每日廢水產生量', '年度廢水產生量'], value='尚無資料', label='廢水資料輸入方式')
                                with gr.Row():
                                    daily_wastewater = gr.Number(label='每日廢水量(m³／日)')
                                    annual_wastewater = gr.Number(label='年度廢水量(m³／年)')
                                with gr.Row():
                                    operation_days = gr.Number(value=365, label='年度運作天數')
                                    available_ratio = gr.Slider(0, 100, value=100, label='可供施灌比例(%)')
                                with gr.Row():
                                    storage_capacity = gr.Number(label='貯存容量(m³)')
                                    initial_storage = gr.Number(label='期初存量(m³)')

                            with gr.Accordion('車輛載運設定', open=False):
                                transport_mode = gr.Dropdown(['不進行車輛載運分析', '僅載運沼液', '載運混水後液體'], value='不進行車輛載運分析', label='載運方式')
                                with gr.Row(visible=False) as transport_fields:
                                    truck_capacity = gr.Number(value=14, label='單車載重(t)')
                                    truck_count = gr.Number(value=1, label='車輛數量')
                                    work_days = gr.Number(value=120, label='年度作業天數')
                                transport_period = gr.Dropdown(['每日', '每週', '每月', '每年'], value='每月', label='載運統計期間', visible=False)

                    gr.Markdown("---")
                    save_button = gr.Button('💾 儲存所有參數', variant='primary', elem_classes="primary-btn")
                    save_status = gr.Textbox(label='設定狀態', interactive=False)

                with gr.Tab('03｜決策分析'):
                    with gr.Row():
                        with gr.Column(scale=1):
                            gr.Markdown("### ⚙️ 執行分析")
                            analysis_button = gr.Button('執行完整環境工程分析', variant='primary', elem_classes="primary-btn")
                            analysis_status = gr.Textbox(label='分析狀態', interactive=False)
                            with gr.Accordion('工程改善建議', visible=False) as recommendation_section:
                                recommendation_output = gr.Textbox(lines=12, interactive=False)
                            with gr.Accordion('完整分析圖表', visible=False) as charts_section:
                                chart_gallery = gr.Gallery(label='環境工程分析圖表', columns=1, height='auto')

                        with gr.Column(scale=2):
                            gr.Markdown("### 📊 分析結果")
                            with gr.Accordion('方案比較', visible=False) as comparison_section:
                                comparison_output = gr.Dataframe(interactive=False)
                            with gr.Accordion('廢水供需平衡', visible=False) as supply_section:
                                supply_output = gr.Dataframe(interactive=False)
                            with gr.Accordion('農地污染物負荷', visible=False) as land_section:
                                land_output = gr.Dataframe(interactive=False)
                            with gr.Accordion('土壤污染判讀', visible=False) as soil_section:
                                soil_output = gr.Dataframe(interactive=False)
                            with gr.Accordion('載運需求', visible=False) as transport_section:
                                transport_output = gr.Dataframe(interactive=False)
                            with gr.Accordion('歷史異常值檢核', visible=False) as history_section:
                                outlier_output = gr.Dataframe(interactive=False)
                            with gr.Accordion('數值檢核', visible=False) as validation_section:
                                validation_output = gr.Dataframe(interactive=False)

                with gr.Tab('04｜成果下載'):
                    gr.Markdown("### 📥 下載完整報告")
                    report_button = gr.Button('生成完整分析報告', variant='primary', elem_classes="primary-btn")
                    report_status = gr.Textbox(label='報告生成狀態', interactive=False)
                    with gr.Row():
                        word_download = gr.File(label='Word施灌決策分析報告書')
                        excel_download = gr.File(label='Excel施灌決策計算表')
                        zip_download = gr.File(label='ZIP完整分析成果')
                    gr.Markdown("### 輸出數值一致性檢核")
                    export_check = gr.Dataframe(interactive=False)

        db_files.change(lambda p: gr.update(choices=[(os.path.basename(x),x) for x in (p or [])],value=(p or [None])[0]),db_files,plan_file)
        parameter_inputs = [
            land_table, soil_table, county, animal, treatment, density,
            ph, ec, tn, tp, cu, zn,
            supply_mode, daily_wastewater, annual_wastewater, operation_days, available_ratio, storage_capacity, initial_storage,
            truck_capacity, truck_count, work_days, transport_period, transport_mode, show_ranges
        ]

        transport_mode.change(lambda m: (gr.update(visible=m!='不進行車輛載運分析'), gr.update(visible=m!='不進行車輛載運分析')), transport_mode, [transport_fields, transport_period])

        load_event = upload_button.click(chinese_upload, [plan_file, plan_source, shared_plan], [upload_status, summary_table, land_table, soil_table, ph, ec, tn, tp, cu, zn, save_status, word_download, excel_download, zip_download, active_plan, county, animal, treatment], concurrency_id='system', concurrency_limit=1)
        load_event.success(lambda: tuple(gr.update(visible=False) for _ in range(9)), [], [soil_section, history_section, comparison_section, supply_section, land_section, transport_section, validation_section, recommendation_section, charts_section], concurrency_id='system', concurrency_limit=1)
        load_event.success(lambda: (gr.update(value=None, visible=False), gr.update(value=None, visible=False), None, '', None, '', None, None, None, None, '尚無資料', None, None, 365, 100, None, None, ''), [], [soil_display, soil_preview, soil_excel_file, soil_import_status, gw_file, gw_status, gw_table, gw_compare, gw_download, supply_file, supply_mode, daily_wastewater, annual_wastewater, operation_days, available_ratio, storage_capacity, initial_storage, supply_status], concurrency_id='system', concurrency_limit=1)

        save_button.click(chinese_input(D['save_parameters']), parameter_inputs, [save_status, word_download, excel_download, zip_download], concurrency_id='system', concurrency_limit=1)
        analysis_button.click(chinese_input(analyze_with_monitoring), parameter_inputs, [analysis_status, comparison_output, supply_output, land_output, soil_output, transport_output, outlier_output, validation_output, recommendation_output, chart_gallery, word_download, excel_download, zip_download, soil_section, history_section, comparison_section, supply_section, land_section, transport_section, validation_section, recommendation_section, charts_section], concurrency_id='system', concurrency_limit=1)
        report_button.click(chinese_input(D['export_web']), parameter_inputs, [report_status, word_download, excel_download, zip_download, export_check], concurrency_id='system', concurrency_limit=1)

        soil_import_button.click(D['import_soil_monitoring'], [soil_excel_file, active_plan], [soil_table, soil_import_status, soil_preview, soil_display], concurrency_id='system', concurrency_limit=1)
        soil_excel_file.upload(D['import_soil_monitoring'], [soil_excel_file, active_plan], [soil_table, soil_import_status, soil_preview, soil_display], concurrency_id='system', concurrency_limit=1)
        soil_excel_file.clear(clear_soil_monitoring, [], [soil_table, soil_import_status, soil_preview, soil_display], concurrency_id='system', concurrency_limit=1)
        gw_button.click(import_groundwater, [gw_file, active_plan], [gw_status, gw_table, gw_compare, gw_download], concurrency_id='system', concurrency_limit=1)
        supply_import.click(import_supply, [supply_file, active_plan], [supply_mode, daily_wastewater, annual_wastewater, operation_days, available_ratio, storage_capacity, initial_storage, supply_status], concurrency_id='system', concurrency_limit=1)
        supply_file.upload(import_supply, [supply_file, active_plan], [supply_mode, daily_wastewater, annual_wastewater, operation_days, available_ratio, storage_capacity, initial_storage, supply_status], concurrency_id='system', concurrency_limit=1)
        plan_source.change(lambda mode: gr.update(visible=mode=='自行上傳肥分計畫書'), plan_source, plan_file)

    # ==========================================
    with gr.Tab('04｜資源化經濟與減碳效益分析'):
        ext_ui('效益')

    # ==========================================
    # 模組 05：政府公開地下水環境資料查詢
    # ==========================================
    with gr.Tab('05｜政府環境資料查詢'):
        gr.Markdown("""
        ### 政府公開地下水監測資料整合
        可依農地座標搜尋附近環境部地下水監測站，檢視測站距離、採樣日期、測項及歷史監測趨勢。

        **資料使用提醒：** 附近監測井資料僅作為區域環境背景參考，不可直接取代個別農地依法應辦理的土壤或地下水背景檢測。
        """)
        with gr.Row():
            with gr.Column(scale=1):
                gw_farm_lat = gr.Number(label='農地緯度（WGS84）', value=None, precision=6)
                gw_farm_lon = gr.Number(label='農地經度（WGS84）', value=None, precision=6)
                gw_radius = gr.Slider(1, 50, value=10, step=1, label='附近測站搜尋半徑（公里）')
                gw_item_keyword = gr.Textbox(label='測項篩選（選填）', placeholder='例如：氨氮、導電度、pH')
                gw_public_file = gr.File(
                    label='政府公開資料 CSV / Excel（選填；無 API Key 時可上傳）',
                    file_types=['.csv', '.xlsx', '.xls'],
                    type='filepath'
                )
                gw_query_button = gr.Button('🔎 查詢附近地下水監測資料', variant='primary')
                gw_query_status = gr.Textbox(label='查詢狀態', lines=4, interactive=False)
            with gr.Column(scale=2):
                gr.Markdown("### 附近監測站")
                gw_station_result = gr.Dataframe(interactive=False, wrap=True)
                gr.Markdown("### 監測紀錄")
                gw_record_result = gr.Dataframe(interactive=False, wrap=True)
                gw_trend_chart = gr.Plot(label='地下水監測趨勢')

        gw_query_button.click(
            run_groundwater_query,
            [gw_public_file, gw_farm_lat, gw_farm_lon, gw_radius, gw_item_keyword],
            [gw_query_status, gw_station_result, gw_record_result, gw_trend_chart],
            concurrency_id='system',
            concurrency_limit=1
        )


    # 綁定模組 01（單筆 & 批次）與模組 02 事件
    # ==========================================
    def update_buffer_selection(selected, previous, total, d1, d2, d3):
        selected = list(selected or [])
        previous = previous or ['不勾選']
        if '不勾選' in selected and '不勾選' not in previous:
            selected = ['不勾選']
        elif len(selected) > 1 and '不勾選' in selected:
            selected.remove('不勾選')
        if not selected:
            selected = ['不勾選']
        flags = [selected != ['不勾選'], '厭氧發酵設施' in selected, '其他貯存設施' in selected, '曝氣處理設施' in selected]
        return (gr.update(value=selected), selected, *(gr.update(visible=flag, value=val if flag else '') for flag, val in zip(flags, [total, d1, d2, d3])))

    buffer_previous = gr.State(['不勾選'])
    p4_7_choices.input(update_buffer_selection, [p4_7_choices, buffer_previous, p4_7_total, p4_7_d1, p4_7_d2, p4_7_d3], [p4_7_choices, buffer_previous, p4_7_total, p4_7_d1, p4_7_d2, p4_7_d3])
    in_transport.change(lambda m: tuple(gr.update(visible=v) for v in (m=='管線', m=='密閉式槽車', m=='施灌車附載貯水桶')), in_transport, [pipe_row, truck_row, tank_row])

    # 即時試算載運車次與頻率說明（單筆）
    freq_preview_inputs = [detail_land_file, in_tn, in_calc_cap, in_freq, p4_1]
    for _comp in (detail_land_file, in_tn, in_calc_cap, in_freq, p4_1):
        _comp.change(preview_transport_frequency, freq_preview_inputs, freq_preview_md)

    detail_import_inputs = [detail_test_file, in_farm, in_sample_date, in_gw_up, in_gw_down]
    detail_import_outputs = [in_ph, in_temp, in_ec, in_tn, in_tp, in_cu, in_zn, in_sample_date, in_gw_up, in_gw_down, detail_import_status]
    detail_import.click(import_detail_tests, detail_import_inputs, detail_import_outputs, concurrency_id='system', concurrency_limit=1)
    detail_test_file.upload(import_detail_tests, detail_import_inputs, detail_import_outputs, concurrency_id='system', concurrency_limit=1)

    plan_inputs = [
        detail_land_file, detail_test_file,
        in_applicant, in_county, in_farm, in_sample_date, in_agency, in_include_hist,
        p4_1, p4_2, p4_2_days, p4_3, p4_4, p4_4_other, p4_5, p4_6,
        p4_7_total, p4_7_choices, p4_7_d1, p4_7_d2, p4_7_d3,
        p4_8_1, p4_8_2, p4_8_3,
        in_ph, in_temp, in_ec, in_tn, in_tp, in_cu, in_zn,
        in_transport, in_p_inch, in_p_hp, in_p_vol, in_t_cnt, in_t_max, in_t_tank,
        in_s_cnt, in_s_max, in_s_tank,
        in_calc_cap, in_freq, in_gw_up, in_gw_down
    ]
    pbutton.click(make_plan_with_metadata, plan_inputs, [pstatus, pword, pexcel, shared_plan], concurrency_id='system', concurrency_limit=1)

    # 批次多份事件綁定
    b_buffer_previous = gr.State(['不勾選'])
    bp4_7_choices.input(update_buffer_selection, [bp4_7_choices, b_buffer_previous, bp4_7_total, bp4_7_d1, bp4_7_d2, bp4_7_d3], [bp4_7_choices, b_buffer_previous, bp4_7_total, bp4_7_d1, bp4_7_d2, bp4_7_d3])
    b_transport.change(lambda m: tuple(gr.update(visible=v) for v in (m=='管線', m=='密閉式槽車', m=='施灌車附載貯水桶')), b_transport, [b_pipe_row, b_truck_row, b_tank_row])

    b_form_outputs = [
        b_applicant, b_county, b_farm, b_sample_date, b_agency, b_include_hist,
        bp4_1, bp4_2, bp4_2_days, bp4_3, bp4_4, bp4_4_other, bp4_5, bp4_6,
        bp4_7_choices, bp4_7_total, bp4_7_d1, bp4_7_d2, bp4_7_d3,
        bp4_8_1, bp4_8_2, bp4_8_3,
        b_ph, b_temp, b_ec, b_tn, b_tp, b_cu, b_zn,
        b_transport,
        b_pipe_row, b_p_inch, b_p_hp, b_p_vol,
        b_truck_row, b_t_cnt, b_t_max, b_t_tank,
        b_tank_row, b_s_cnt, b_s_max, b_s_tank,
        b_calc_cap, b_freq, b_gw_up, b_gw_down,
        b_freq_preview,
    ]
    b_load_btn.click(batch_load_files, [b_land_files, b_test_file, b_default_agency, b_default_cap, b_default_sample_date], [batch_state, b_status, b_summary_table, b_selector, *b_form_outputs], concurrency_id='system', concurrency_limit=1)
    b_selector.change(batch_select_farm, [b_selector, batch_state], b_form_outputs, concurrency_id='system', concurrency_limit=1)
    b_rematch_btn.click(batch_rematch_current, [b_selector, batch_state, b_test_file, b_farm], [batch_state, b_status, b_summary_table, b_selector, *b_form_outputs], concurrency_id='system', concurrency_limit=1)

    b_save_inputs = [
        b_selector, batch_state,
        b_applicant, b_county, b_farm, b_sample_date, b_agency, b_include_hist,
        bp4_1, bp4_2, bp4_2_days, bp4_3, bp4_4, bp4_4_other, bp4_5, bp4_6,
        bp4_7_total, bp4_7_choices, bp4_7_d1, bp4_7_d2, bp4_7_d3,
        bp4_8_1, bp4_8_2, bp4_8_3,
        b_ph, b_temp, b_ec, b_tn, b_tp, b_cu, b_zn,
        b_transport, b_p_inch, b_p_hp, b_p_vol, b_t_cnt, b_t_max, b_t_tank, b_s_cnt, b_s_max, b_s_tank,
        b_calc_cap, b_freq, b_gw_up, b_gw_down
    ]
    b_save_btn.click(batch_save_current, b_save_inputs, [batch_state, b_status, b_summary_table, b_selector, b_freq_preview], concurrency_id='system', concurrency_limit=1)

    def _batch_live_preview(selected_label, records, tn_val, cap_val, freq_val, p4_1_val):
        if not records or not selected_label:
            return "ℹ️ 載入並選擇場次後，將顯示該場即時載運車次試算。"
        try:
            idx = int(str(selected_label).split('.')[0]) - 1
            return preview_transport_frequency(records[idx]['land_file'], tn_val, cap_val, freq_val, p4_1_val)
        except Exception:
            return "ℹ️ 請確認場次與數值。"

    def _batch_sync_sample_date(selected_label, records, sample_date_val):
        if not records or not selected_label:
            return records, gr.skip()
        try:
            idx = int(str(selected_label).split('.')[0]) - 1
            if 0 <= idx < len(records):
                records[idx]['sample_date'] = str(sample_date_val or '').strip()
                return records, _batch_summary_df(records)
        except Exception:
            pass
        return records, gr.skip()

    b_sample_date.input(_batch_sync_sample_date, [b_selector, batch_state, b_sample_date], [batch_state, b_summary_table])

    for _bc in (b_tn, b_calc_cap, b_freq, bp4_1):
        _bc.change(_batch_live_preview, [b_selector, batch_state, b_tn, b_calc_cap, b_freq, bp4_1], b_freq_preview)

    b_apply_inputs = [
        batch_state, b_agency, b_include_hist,
        bp4_1, bp4_2, bp4_2_days, bp4_3, bp4_4, bp4_4_other, bp4_5, bp4_6,
        bp4_7_total, bp4_7_choices, bp4_7_d1, bp4_7_d2, bp4_7_d3,
        bp4_8_1, bp4_8_2, bp4_8_3,
        b_transport, b_p_inch, b_p_hp, b_p_vol, b_t_cnt, b_t_max, b_t_tank, b_s_cnt, b_s_max, b_s_tank,
        b_calc_cap, b_freq
    ]
    b_apply_all_btn.click(batch_apply_checks_all, b_apply_inputs, [batch_state, b_status, b_summary_table], concurrency_id='system', concurrency_limit=1)
    b_gen_btn.click(batch_generate_all, b_save_inputs, [batch_state, b_summary_table, b_gen_status, b_zip_out], concurrency_id='system', concurrency_limit=1)

    # 模組 02 綁定
    ebutton.click(environment_selected, [efile, euse, shared_plan, esoil, egw], [estatus, etable, eword, emonitor, emexcel], concurrency_id='system', concurrency_limit=1)
    euse.change(lambda mode: gr.update(visible=mode=='自行上傳肥分計畫書'), euse, efile)

import os
demo.queue(default_concurrency_limit=1).launch(
    server_name="0.0.0.0",
    server_port=int(os.environ.get("PORT", 7860)),
    show_error=True,
    inline=False,
    allowed_paths=[OUTPUT_DIR]
)