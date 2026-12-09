import io
import os
import requests
import pandas as pd
from datetime import datetime
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.pdfmetrics import registerFontFamily

# ==========================================
# ページ基本設定
# ==========================================
st.set_page_config(page_title="製本帳票ツール（進行カード・面掛表）", layout="centered")
st.title("🖨️ 製本帳票（進行カード・面掛表）")

# ==========================================
# DBpocket認証設定 (Secretsから取得)
# ==========================================
if "pocket" in st.secrets:
    POCKET_API_KEY = st.secrets["pocket"].get("api_key", "XZtsg3OrDFOh0VayOI83j84Oc3YIzm7oujbI0T08")
    POCKET_BASE_URL = st.secrets["pocket"].get("base_url", "https://app070.at-pocket.com/arkf05_bb")
else:
    POCKET_API_KEY = "XZtsg3OrDFOh0VayOI83j84Oc3YIzm7oujbI0T08"
    POCKET_BASE_URL = "https://app070.at-pocket.com/arkf05_bb"

APP_ID = 34

# ==========================================
# 日本語フォント登録 (PDF用・Bold確実適用)
# ==========================================
FONT_PATH = "NotoSansJP-Regular.ttf"
BOLD_FONT_PATH = "NotoSansJP-Bold.ttf"
WIN_MEIRYO_BOLD = r"C:\Windows\Fonts\meiryob.ttc"

if os.path.exists(FONT_PATH):
    pdfmetrics.registerFont(TTFont('Japanese', FONT_PATH))
    if os.path.exists(BOLD_FONT_PATH):
        pdfmetrics.registerFont(TTFont('Japanese-Bold', BOLD_FONT_PATH))
        registerFontFamily('Japanese', normal='Japanese', bold='Japanese-Bold')
        BOLD_FONT = 'Japanese-Bold'
    elif os.path.exists(WIN_MEIRYO_BOLD):
        pdfmetrics.registerFont(TTFont('Japanese-Bold', WIN_MEIRYO_BOLD, subfontIndex=0))
        registerFontFamily('Japanese', normal='Japanese', bold='Japanese-Bold')
        BOLD_FONT = 'Japanese-Bold'
    else:
        registerFontFamily('Japanese', normal='Japanese', bold='Japanese')
        BOLD_FONT = 'Japanese'
    DEFAULT_FONT = 'Japanese'
else:
    DEFAULT_FONT = 'Helvetica'
    BOLD_FONT = 'Helvetica-Bold'

# ==========================================
# 共通データ定義（台割内訳・2頁目チェックリスト・日付フォーマット）
# ==========================================
CHECKLIST_SECTIONS = [
    (
        "【丁合】",
        [
            "・背丁、ページの確認",
            "・書名、台数、本数 の確認",
            "・作業終了後 余り丁 表紙の整理",
        ],
    ),
    (
        "【無線】",
        [
            "・表紙(書名、巻数、天グル防止)の確認",
            "・見返し・扉・口絵等の確認",
            "・カット・アジロ・小口糊の確認",
        ],
    ),
    (
        "【三方】",
        [
            "・寸法・落としの確認",
            "・アメ・カブリ・字切れ・トンボ残りの確認",
            "・折込・汚れの確認",
        ],
    ),
    (
        "【仕上げ】",
        [
            "・背丁・ページの確認 /",
            "・付物等書名・ISBN・定価等の確認",
            "・付物の印刷ヤレ確認",
            "・梱包の糊の具合・判子の状態の確認",
            "・作業後の片付けの確認",
            "・製品の最終チェック",
        ],
    ),
]

SP4 = "\u3000" * 4
SP3 = "\u3000" * 3
# 2頁目チェックリスト用（4か所）：全角4文字空け
DATE_LABEL_4CHAR = f"日付：{SP4}年{SP4}月{SP4}日"
# 1頁目表②用（5か所）：「年」の1文字分を3文字にしてはみ出し防止
DATE_LABEL_P1 = f"日付：{SP4}年{SP3}月{SP4}日"


def _safe_str(val, default=""):
    if val is None:
        return default
    return str(val)


def _is_checked(val):
    """@pocketのチェックボックス値（配列・真偽値・文字列など）にチェックがあるか判定"""
    if isinstance(val, list):
        return len(val) > 0
    if isinstance(val, bool):
        return val
    if val is None:
        return False
    s = str(val).strip().lower()
    return s not in ("", "false", "0", "none", "[]")


def _get_progress_card_title(data):
    """field-21にチェックがある場合はタイトルに「新定価」を付与"""
    if _is_checked(data.get("field-21")):
        return "製本進行カード (1/2) 【新定価】"
    return "製本進行カード (1/2)"


def _get_fold_items(data):
    return [
        f"32P:{_safe_str(data.get('field-30'), '-')}",
        f"16P:{_safe_str(data.get('field-31'), '-')}",
        f"8P:{_safe_str(data.get('field-32'), '-')}",
        f"4P:{_safe_str(data.get('field-33'), '-')}",
        f"2P:{_safe_str(data.get('field-34'), '-')}",
    ]


def _fit_one_line_paragraph(text, font_name, base_size, max_chars_for_base, min_size=5.8, align=0, bold=False):
    """長文時に文字数を判定して段階的に縮小し、1行収まりを維持するParagraphを生成"""
    s = _safe_str(text)
    char_len = len(s)
    if char_len <= max_chars_for_base:
        font_size = base_size
    else:
        ratio = max_chars_for_base / max(char_len, 1)
        font_size = max(min_size, round(base_size * ratio, 2))
    leading = round(font_size + 1.5, 2)
    style = ParagraphStyle(
        name=f"Fit_{font_name}_{font_size}_{align}_{int(bold)}",
        fontName=font_name,
        fontSize=font_size,
        leading=leading,
        alignment=align,
    )
    content = f"<b>{s}</b>" if bold and font_name != BOLD_FONT else s
    return Paragraph(content, style)


def _pdf_space_mm(mm_width, font_name, font_size):
    """指定mm幅相当の空白（HTMLノーブレークスペース）を生成"""
    pt_width = mm_width * mm
    nbsp_w = pdfmetrics.stringWidth("\u00a0", font_name, font_size)
    if nbsp_w <= 0:
        return "&nbsp;" * 10
    count = max(1, int(round(pt_width / nbsp_w)))
    return "&nbsp;" * count


# ==========================================
# Excelスタイル定義 (openpyxl)
# ==========================================
EXCEL_FONT_NAME = "Meiryo UI"

FONT_TITLE_14 = Font(name=EXCEL_FONT_NAME, size=14, bold=True, color="111827")
FONT_MK_HDR_BOLD = Font(name=EXCEL_FONT_NAME, size=11, bold=True, color="111827")
FONT_BOLD = Font(name=EXCEL_FONT_NAME, size=9, bold=True, color="111827")
FONT_NORMAL = Font(name=EXCEL_FONT_NAME, size=9, bold=False, color="111827")
FONT_SMALL_BOLD = Font(name=EXCEL_FONT_NAME, size=8, bold=True, color="111827")
FONT_SMALL = Font(name=EXCEL_FONT_NAME, size=8, bold=False, color="111827")
FONT_CHK = Font(name=EXCEL_FONT_NAME, size=8.5, bold=False, color="111827")

FILL_HEADER_GRAY = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
FILL_LABEL_BG = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")
FILL_WHITE = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

THIN_SIDE = Side(style="thin", color="6B7280")
MED_SIDE = Side(style="medium", color="111827")
DOUBLE_SIDE = Side(style="double", color="111827")

BORDER_GRID = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_TOP_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)


def _configure_a4_portrait_print(ws, fit_h=2, margin_lr=0.2, margin_tb=0.15):
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_h
    ws.page_margins.left = margin_lr
    ws.page_margins.right = margin_lr
    ws.page_margins.top = margin_tb
    ws.page_margins.bottom = margin_tb


def _apply_box_border(ws, min_col, min_row, max_col, max_row, double_bottom_row=None):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            top = MED_SIDE if r == min_row else THIN_SIDE
            if double_bottom_row is not None and r == double_bottom_row:
                bottom = DOUBLE_SIDE
            elif r == max_row:
                bottom = MED_SIDE
            else:
                bottom = THIN_SIDE
            left = MED_SIDE if c == min_col else THIN_SIDE
            right = MED_SIDE if c == max_col else THIN_SIDE
            cell.border = Border(top=top, bottom=bottom, left=left, right=right)


# ==========================================
# APIからデータ取得関数
# ==========================================
def fetch_record_by_order(order_no):
    url = f"{POCKET_BASE_URL}/api/apps/{APP_ID}/records"
    headers = {"X-At-Pocket-API-Key": POCKET_API_KEY, "Accept": "application/json"}
    params = {"query": f'field-2 = "{order_no}"'}

    try:
        response = requests.get(url, headers=headers, params=params, timeout=15)
        if response.status_code == 200:
            result = response.json()
            records = result.get("records", result.get("Data", result.get("Records", [])))
            for item in records:
                rec_body = item.get("record", {})
                merged = {**item, **rec_body}
                if str(merged.get("field-2", "")) == str(order_no):
                    return merged
    except Exception as e:
        st.error(f"API通信エラー: {e}")
    return None


# ==========================================
# 1-A. 製本進行カード Excel生成 (1シート内改ページ・全2頁構成)
# ==========================================
def generate_progress_card_excel(data):
    wb = Workbook()
    ws = wb.active
    ws.title = "製本進行カード"
    _configure_a4_portrait_print(ws, fit_h=2, margin_lr=0.22, margin_tb=0.16)

    # 2〜4行目: 1列目(A-B)=22mm相当, 2列目(C-K)=100mm相当, 3列目(L-M)=22mm相当, 4列目(N-R)=50mm相当
    col_widths_18 = [
        4.25, 21.3,                                            # 1列目相当 (A-B)
        12.9, 12.9, 12.9, 12.9, 12.9, 12.9, 12.9, 12.9, 12.9,  # 2列目相当 (C-K: 100mm比率)
        12.75, 12.75,                                          # 3列目相当 (L-M)
        11.6, 11.6, 11.6, 11.6, 11.6,                          # 4列目相当 (N-R: 50mm比率)
    ]
    for idx, w in enumerate(col_widths_18, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    # --- 1頁目: ヘッダー (1行目・14pt太字) ---
    ws.row_dimensions[1].height = 23
    ws.merge_cells("A1:C1")
    ws.merge_cells("D1:F1")
    ws.merge_cells("G1:I1")
    ws.merge_cells("J1:O1")
    ws.merge_cells("P1:R1")

    ws["A1"] = f"納期: {_safe_str(data.get('field-52'))}"
    ws["D1"] = f"見本: {_safe_str(data.get('field-54'))}"
    ws["G1"] = f"配本: {_safe_str(data.get('field-56'))}"
    ws["J1"] = _get_progress_card_title(data)
    ws["P1"] = f"受注番号: {_safe_str(data.get('field-2'))}"

    for c in range(1, 19):
        cell = ws.cell(row=1, column=c)
        cell.font = FONT_TITLE_14 if 10 <= c <= 15 else FONT_BOLD
        cell.fill = FILL_HEADER_GRAY if 10 <= c <= 15 else FILL_LABEL_BG
        cell.alignment = ALIGN_CENTER if 10 <= c <= 15 else ALIGN_LEFT
    _apply_box_border(ws, 1, 1, 18, 1)

    # --- 2〜4行目: 基本情報（2列目=100mm相当[C-K]、4列目=50mm相当[N-R]、書名太字） ---
    info_rows = [
        (2, "書名", _safe_str(data.get("field-13")), "出版社", _safe_str(data.get("field-8")), True),
        (3, "ISBN", _safe_str(data.get("field-93")), "印刷所", _safe_str(data.get("field-14")), False),
        (
            4,
            "種別/刷数",
            f"{_safe_str(data.get('field-19'))} / {_safe_str(data.get('field-28'))}刷 (回:{_safe_str(data.get('field-29'))})",
            "定価",
            f"¥{_safe_str(data.get('field-20'))}",
            False,
        ),
    ]

    for r, l_lbl, l_val, r_lbl, r_val, is_l_val_bold in info_rows:
        ws.row_dimensions[r].height = 17.5
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=11)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
        ws.merge_cells(start_row=r, start_column=14, end_row=r, end_column=18)

        ws.cell(row=r, column=1, value=l_lbl)
        ws.cell(row=r, column=3, value=l_val)
        ws.cell(row=r, column=12, value=r_lbl)
        ws.cell(row=r, column=14, value=r_val)

        for c in range(1, 19):
            cell = ws.cell(row=r, column=c)
            is_label = (1 <= c <= 2) or (12 <= c <= 13)
            if is_label:
                cell.font = FONT_BOLD
                cell.fill = FILL_LABEL_BG
            else:
                is_val_bold = is_l_val_bold and (3 <= c <= 11)
                cell.font = FONT_BOLD if is_val_bold else FONT_NORMAL
                cell.fill = FILL_WHITE
            cell.alignment = ALIGN_LEFT
            cell.border = BORDER_GRID

    # --- 5行目: 台割（総頁数 + 32P/16P/8P/4P/2P セル分割等間隔） + 合計台数 ---
    ws.row_dimensions[5].height = 18.0
    ws.merge_cells("A5:B5")
    ws.merge_cells("C5:D5")
    ws.merge_cells("E5:F5")
    ws.merge_cells("G5:H5")
    ws.merge_cells("I5:J5")
    ws.merge_cells("K5:L5")
    ws.merge_cells("M5:N5")
    ws.merge_cells("O5:P5")
    ws.merge_cells("Q5:R5")

    fold_items = _get_fold_items(data)
    ws["A5"] = "総頁数"
    ws["C5"] = _safe_str(data.get("field-82"))
    ws["E5"] = fold_items[0]
    ws["G5"] = fold_items[1]
    ws["I5"] = fold_items[2]
    ws["K5"] = fold_items[3]
    ws["M5"] = fold_items[4]
    ws["O5"] = "合計台数"
    ws["Q5"] = _safe_str(data.get("field-35"))

    for c in range(1, 19):
        cell = ws.cell(row=5, column=c)
        is_label = (1 <= c <= 2) or (15 <= c <= 16)
        cell.font = FONT_SMALL_BOLD if is_label else FONT_SMALL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID

    # --- 6〜7行目: 印刷/製本数・合計台数・仕上寸法・付物 ---
    spec_rows = [
        (
            6,
            "印刷/製本数",
            f"印:{_safe_str(data.get('field-3'))}部 / 製:{_safe_str(data.get('field-4'))}部",
            "合計台数",
            _safe_str(data.get("field-35")),
        ),
        (
            7,
            "仕上寸法",
            f"天地:{_safe_str(data.get('field-24'))} / 左右:{_safe_str(data.get('field-25'))} ({_safe_str(data.get('field-44'))})",
            "付物/見返し",
            f"付:{_safe_str(data.get('field-49'))} / 見:{_safe_str(data.get('field-48'))}",
        ),
    ]
    for r, l_lbl, l_val, r_lbl, r_val in spec_rows:
        ws.row_dimensions[r].height = 17.5
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
        ws.merge_cells(start_row=r, start_column=13, end_row=r, end_column=18)

        ws.cell(row=r, column=1, value=l_lbl)
        ws.cell(row=r, column=4, value=l_val)
        ws.cell(row=r, column=10, value=r_lbl)
        ws.cell(row=r, column=13, value=r_val)

        for c in range(1, 19):
            cell = ws.cell(row=r, column=c)
            is_label = (1 <= c <= 3) or (10 <= c <= 12)
            cell.font = FONT_BOLD if is_label else FONT_NORMAL
            cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
            cell.alignment = ALIGN_LEFT
            cell.border = BORDER_GRID

    # --- 8〜9行目: 仕上/背固・口絵/折図・袋払い・半製品預かり ---
    ws.row_dimensions[8].height = 17.5
    ws.merge_cells("A8:C8")
    ws.merge_cells("D8:I8")
    ws.merge_cells("J8:L8")
    ws.merge_cells("M8:R8")
    ws["A8"] = "仕上/背固"
    ws["D8"] = f"{_safe_str(data.get('field-41'))} / {_safe_str(data.get('field-42'))} / {_safe_str(data.get('field-43'))}"
    ws["J8"] = "口絵 / 折図"
    ws["M8"] = f"口絵:{_safe_str(data.get('field-65'))}(丁:{_safe_str(data.get('field-66'))}) / 折図:{_safe_str(data.get('field-69'))}"
    for c in range(1, 19):
        cell = ws.cell(row=8, column=c)
        is_label = (1 <= c <= 3) or (10 <= c <= 12)
        cell.font = FONT_BOLD if is_label else FONT_NORMAL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_LEFT
        cell.border = BORDER_GRID

    ws.row_dimensions[9].height = 17.5
    ws.merge_cells("A9:C9")
    ws.merge_cells("D9:I9")
    ws.merge_cells("J9:L9")
    ws.merge_cells("M9:R9")
    ws["A9"] = "袋払い"
    ws["D9"] = f"袋払い: {_safe_str(data.get('field-71'))}"
    ws["J9"] = "半製品預かり"
    ws["M9"] = _safe_str(data.get("field-81"))
    for c in range(1, 19):
        cell = ws.cell(row=9, column=c)
        is_label = (1 <= c <= 3) or (10 <= c <= 12)
        cell.font = FONT_BOLD if is_label else FONT_NORMAL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_LEFT
        cell.border = BORDER_GRID

    # --- 10行目: 余白 ---
    ws.row_dimensions[10].height = 4

    # --- 11〜16行目: 表①（1〜54 数字マス目） ---
    num_ranges = [range(1, 19), range(19, 37), range(37, 55)]
    curr_t1_r = 11
    for rng in num_ranges:
        r_num = curr_t1_r
        r_memo = curr_t1_r + 1
        ws.row_dimensions[r_num].height = 14.2   # 5.0mm
        ws.row_dimensions[r_memo].height = 21.3  # 7.5mm

        for col_offset, num in enumerate(rng):
            c = 1 + col_offset
            c_top = ws.cell(row=r_num, column=c, value=num)
            c_top.font = FONT_SMALL_BOLD
            c_top.fill = FILL_LABEL_BG
            c_top.alignment = ALIGN_CENTER
            c_top.border = BORDER_GRID

            c_bot = ws.cell(row=r_memo, column=c, value="")
            c_bot.font = FONT_SMALL
            c_bot.fill = FILL_WHITE
            c_bot.alignment = ALIGN_CENTER
            c_bot.border = BORDER_GRID

        curr_t1_r += 2

    # --- 17行目: 余白 ---
    ws.row_dimensions[17].height = 4

    # --- 18〜27行目: 表②（1P目5か所：「年」の1文字減らした日付スペース・中央寄せ／「見本」下段は担当を上左寄せ・部／□原本を2行右寄せ） ---
    memo_labels = ["丁合", "無線", "化粧", "仕上", "見本"]
    curr_t2_r = 18
    for lbl in memo_labels:
        r_top = curr_t2_r
        r_bot = curr_t2_r + 1
        ws.row_dimensions[r_top].height = 35.4  # 12.5mm
        ws.row_dimensions[r_bot].height = 35.4  # 12.5mm

        ws.merge_cells(start_row=r_top, start_column=1, end_row=r_bot, end_column=2)
        ws.merge_cells(start_row=r_top, start_column=8, end_row=r_bot, end_column=18)

        ws.merge_cells(start_row=r_top, start_column=3, end_row=r_top, end_column=7)
        ws.cell(row=r_top, column=1, value=lbl)
        ws.cell(row=r_top, column=3, value=DATE_LABEL_P1)
        ws.cell(row=r_top, column=8, value="申送り")

        if lbl == "見本":
            ws.merge_cells(start_row=r_bot, start_column=3, end_row=r_bot, end_column=4)
            ws.merge_cells(start_row=r_bot, start_column=5, end_row=r_bot, end_column=7)
            ws.cell(row=r_bot, column=3, value="担当：")
            ws.cell(row=r_bot, column=5, value="部\n□原本")
        else:
            ws.merge_cells(start_row=r_bot, start_column=3, end_row=r_bot, end_column=7)
            ws.cell(row=r_bot, column=3, value="部")

        for r_cur in (r_top, r_bot):
            for c in range(1, 19):
                cell = ws.cell(row=r_cur, column=c)
                if 1 <= c <= 2:
                    cell.font = FONT_BOLD
                    cell.fill = FILL_LABEL_BG
                    cell.alignment = ALIGN_CENTER
                elif 3 <= c <= 7:
                    if r_cur == r_top:
                        cell.font = FONT_SMALL
                        cell.alignment = ALIGN_CENTER
                    elif lbl == "見本":
                        if 3 <= c <= 4:
                            cell.font = FONT_SMALL
                            cell.alignment = ALIGN_TOP_LEFT
                        else:
                            cell.font = FONT_BOLD
                            cell.alignment = ALIGN_RIGHT
                    else:
                        cell.font = FONT_BOLD
                        cell.alignment = ALIGN_RIGHT
                    cell.fill = FILL_WHITE
                else:
                    cell.font = FONT_SMALL
                    cell.fill = FILL_WHITE
                    cell.alignment = ALIGN_TOP_LEFT
                cell.border = BORDER_GRID

        curr_t2_r += 2

    # --- 28行目: 余白 ---
    ws.row_dimensions[28].height = 4

    # --- 29行目: 表②の下 特記事項(field-45) 高さ2cm (= 56.7pt) ---
    ws.row_dimensions[29].height = 56.7
    ws.merge_cells("A29:B29")
    ws.merge_cells("C29:R29")
    ws["A29"] = "特記事項"
    ws["C29"] = _safe_str(data.get("field-45"), "")

    for c in range(1, 19):
        cell = ws.cell(row=29, column=c)
        is_label = 1 <= c <= 2
        cell.font = FONT_BOLD if is_label else FONT_NORMAL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_TOP_LEFT
        cell.border = BORDER_GRID

    # --- 30行目: 枠線外側のフッター余白（右寄せ：作成者 ㈱中永製本） ---
    ws.row_dimensions[30].height = 14
    ws.merge_cells("A30:R30")
    ws["A30"] = "作成者 ㈱中永製本"
    ws["A30"].font = FONT_SMALL
    ws["A30"].alignment = ALIGN_RIGHT

    # 1シート内改ページ（30行目の後）
    ws.row_breaks.append(Break(id=30))

    # ==========================================
    # 2頁目 (31行目〜)
    # ==========================================
    ws.row_dimensions[31].height = 17
    ws.merge_cells("A31:R31")
    ws["A31"] = "特記事項 / 申し送り欄（フリー手書きスペース）"
    for c in range(1, 19):
        cell = ws.cell(row=31, column=c)
        cell.font = FONT_BOLD
        cell.fill = FILL_LABEL_BG
        cell.alignment = ALIGN_LEFT
        cell.border = BORDER_GRID

    ws.row_dimensions[32].height = 38
    ws.merge_cells("A32:R32")
    ws["A32"] = _safe_str(data.get("field-45"), "特記事項なし")
    for c in range(1, 19):
        cell = ws.cell(row=32, column=c)
        cell.font = FONT_NORMAL
        cell.fill = FILL_WHITE
        cell.alignment = ALIGN_TOP_LEFT
        cell.border = BORDER_GRID

    ws.row_dimensions[33].height = 8

    # 2頁目チェックリスト（4項目を独立枠として描画・各枠間に8mm=22.7pt間隔・各枠外周太線）
    curr_r = 34
    for sec_idx, (sec_title, items) in enumerate(CHECKLIST_SECTIONS):
        start_r = curr_r
        end_r = curr_r + len(items)

        ws.merge_cells(start_row=start_r, start_column=1, end_row=end_r, end_column=3)
        ws.cell(row=start_r, column=1, value=sec_title)

        ws.row_dimensions[start_r].height = 26.5
        ws.merge_cells(start_row=start_r, start_column=4, end_row=start_r, end_column=18)
        ws.cell(
            row=start_r,
            column=4,
            value=f"{DATE_LABEL_4CHAR}\n担当者印：",
        )

        for c in range(1, 19):
            cell = ws.cell(row=start_r, column=c)
            cell.font = FONT_BOLD if 1 <= c <= 3 else FONT_CHK
            cell.fill = FILL_LABEL_BG if 1 <= c <= 3 else FILL_WHITE
            cell.alignment = ALIGN_CENTER

        for idx, item_text in enumerate(items):
            r = start_r + 1 + idx
            ws.row_dimensions[r].height = 22.0
            ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=13)
            ws.merge_cells(start_row=r, start_column=14, end_row=r, end_column=18)

            ws.cell(row=r, column=4, value=item_text)
            ws.cell(row=r, column=14, value="")

            for c in range(1, 19):
                cell = ws.cell(row=r, column=c)
                if 1 <= c <= 3:
                    cell.font = FONT_BOLD
                    cell.fill = FILL_LABEL_BG
                    cell.alignment = ALIGN_CENTER
                else:
                    cell.font = FONT_CHK
                    cell.fill = FILL_WHITE
                    cell.alignment = ALIGN_LEFT

        # 各独立枠の外周を太線で囲む（ヘッダー下線は二重線）
        _apply_box_border(ws, 1, start_r, 18, end_r, double_bottom_row=start_r)

        curr_r = end_r + 1
        # 4枠の間に8mm（=22.7pt）間隔を空ける
        if sec_idx < len(CHECKLIST_SECTIONS) - 1:
            ws.row_dimensions[curr_r].height = 22.7
            curr_r += 1

    # --- 2頁目 下部 注意事項 ---
    ws.row_dimensions[curr_r].height = 8
    note_r = curr_r + 1
    ws.row_dimensions[note_r].height = 68.0
    ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=3)
    ws.merge_cells(start_row=note_r, start_column=4, end_row=note_r, end_column=18)
    ws.cell(row=note_r, column=1, value="注意事項")
    ws.cell(row=note_r, column=4, value="")
    for c in range(1, 19):
        cell = ws.cell(row=note_r, column=c)
        is_label = 1 <= c <= 3
        cell.font = FONT_BOLD if is_label else FONT_NORMAL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_TOP_LEFT
        cell.border = BORDER_GRID

    # --- 2頁目 枠線外側のフッター余白（右寄せ：作成者 ㈱中永製本） ---
    ftr_r = note_r + 1
    ws.row_dimensions[ftr_r].height = 14
    ws.merge_cells(start_row=ftr_r, start_column=1, end_row=ftr_r, end_column=18)
    ws.cell(row=ftr_r, column=1, value="作成者 ㈱中永製本")
    ws.cell(row=ftr_r, column=1).font = FONT_SMALL
    ws.cell(row=ftr_r, column=1).alignment = ALIGN_RIGHT

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# 1-B. 製本進行カード PDF生成 (全2頁構成・1頁目ブロック1〜3高さ/文字サイズ/1行維持A案反映)
# ==========================================
def generate_progress_card_pdf(data):
    pdf_path = "temp_progress_card.pdf"
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        rightMargin=8 * mm, leftMargin=8 * mm,
        topMargin=4.0 * mm, bottomMargin=4.0 * mm
    )

    title_style = ParagraphStyle('CardTitle14', fontName=BOLD_FONT, fontSize=14, leading=16, alignment=1)
    normal_style = ParagraphStyle('CardNormal', fontName=DEFAULT_FONT, fontSize=7.5, leading=9.0)
    bold_style = ParagraphStyle('CardBold', fontName=BOLD_FONT, fontSize=7.5, leading=9.0)
    center_style = ParagraphStyle('CardCenter', fontName=DEFAULT_FONT, fontSize=7, leading=8.5, alignment=1)
    bold_center_style = ParagraphStyle('CardBoldCenter', fontName=BOLD_FONT, fontSize=7, leading=8.5, alignment=1)
    right_bold_style = ParagraphStyle('CardRightBold', fontName=BOLD_FONT, fontSize=7.5, leading=9.0, alignment=2)
    sample_left_style = ParagraphStyle('SampleLeft', fontName=DEFAULT_FONT, fontSize=7.0, leading=8.5, alignment=0)
    sample_right_2line_style = ParagraphStyle('SampleRight2Line', fontName=BOLD_FONT, fontSize=7.0, leading=8.8, alignment=2)
    footer_right_style = ParagraphStyle('FooterRight', fontName=DEFAULT_FONT, fontSize=7.5, leading=9.0, alignment=2)
    chk_style = ParagraphStyle('ChkItem', fontName=DEFAULT_FONT, fontSize=7.2, leading=8.8)

    # ブロック2〜3用（+1ptベース：8.5pt / 8.0pt）
    b2_label_style = ParagraphStyle('B2Label85', fontName=BOLD_FONT, fontSize=8.5, leading=10.0)
    b3_label_style = ParagraphStyle('B3Label80', fontName=BOLD_FONT, fontSize=8.0, leading=9.5, alignment=1)

    story = []

    # --- 1頁目 ---
    # ブロック1（ヘッダー）：高さ 10.0mm
    header_data = [
        [
            _fit_one_line_paragraph(f"納期: {_safe_str(data.get('field-52'))}", BOLD_FONT, 7.5, 16, min_size=6.0, align=0),
            _fit_one_line_paragraph(f"見本: {_safe_str(data.get('field-54'))}", BOLD_FONT, 7.5, 12, min_size=6.0, align=0),
            _fit_one_line_paragraph(f"配本: {_safe_str(data.get('field-56'))}", BOLD_FONT, 7.5, 12, min_size=6.0, align=0),
            _fit_one_line_paragraph(_get_progress_card_title(data), BOLD_FONT, 14.0, 18, min_size=10.0, align=1),
            _fit_one_line_paragraph(f"受注番号: {_safe_str(data.get('field-2'))}", BOLD_FONT, 7.5, 16, min_size=6.0, align=0),
        ]
    ]
    header_table = Table(header_data, colWidths=[34*mm, 26*mm, 26*mm, 72*mm, 36*mm], rowHeights=[10.0*mm])
    header_table.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('BOX', (0,0), (-1,-1), 1, colors.black),
        ('INNERGRID', (0,0), (-1,-1), 0.5, colors.grey),
        ('BACKGROUND', (3,0), (3,0), colors.lightgrey),
        ('PADDING', (0,0), (-1,-1), 1.8),
    ]))
    story.append(header_table)
    story.append(Spacer(1, 0.8 * mm))

    # ブロック2（基本情報）：高さ 6.5mm × 3行、文字サイズ 8.5pt（長文時自動縮小で1行維持）
    info_top_data = [
        [
            Paragraph("書名", b2_label_style),
            _fit_one_line_paragraph(_safe_str(data.get('field-13')), BOLD_FONT, 8.5, 36, min_size=6.2, align=0, bold=True),
            Paragraph("出版社", b2_label_style),
            _fit_one_line_paragraph(_safe_str(data.get('field-8')), DEFAULT_FONT, 8.5, 18, min_size=6.2, align=0),
        ],
        [
            Paragraph("ISBN", b2_label_style),
            _fit_one_line_paragraph(_safe_str(data.get('field-93')), DEFAULT_FONT, 8.5, 36, min_size=6.2, align=0),
            Paragraph("印刷所", b2_label_style),
            _fit_one_line_paragraph(_safe_str(data.get('field-14')), DEFAULT_FONT, 8.5, 18, min_size=6.2, align=0),
        ],
        [
            Paragraph("種別/刷数", b2_label_style),
            _fit_one_line_paragraph(
                f"{_safe_str(data.get('field-19'))} / {_safe_str(data.get('field-28'))}刷 (回:{_safe_str(data.get('field-29'))})",
                DEFAULT_FONT, 8.5, 36, min_size=6.2, align=0
            ),
            Paragraph("定価", b2_label_style),
            _fit_one_line_paragraph(f"¥{_safe_str(data.get('field-20'))}", DEFAULT_FONT, 8.5, 18, min_size=6.2, align=0),
        ],
    ]
    info_top_table = Table(info_top_data, colWidths=[22*mm, 100*mm, 22*mm, 50*mm], rowHeights=[6.5*mm] * 3)
    info_top_table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('BACKGROUND', (0,0), (0,-1), colors.whitesmoke),
        ('BACKGROUND', (2,0), (2,-1), colors.whitesmoke),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('PADDING', (0,0), (-1,-1), 1.5),
    ]))
    story.append(info_top_table)
    story.append(Spacer(1, 0.7 * mm))

    # ブロック3（台割行）：高さ 6.5mm、文字サイズ 8.0pt（長文時自動縮小で1行維持）
    fold_items = _get_fold_items(data)
    fold_row_data = [
        [
            Paragraph("総頁数", b3_label_style),
            _fit_one_line_paragraph(_safe_str(data.get('field-82')), BOLD_FONT, 8.0, 6, min_size=6.0, align=1, bold=True),
            _fit_one_line_paragraph(fold_items[0], BOLD_FONT, 8.0, 8, min_size=5.8, align=1, bold=True),
            _fit_one_line_paragraph(fold_items[1], BOLD_FONT, 8.0, 8, min_size=5.8, align=1, bold=True),
            _fit_one_line_paragraph(fold_items[2], BOLD_FONT, 8.0, 8, min_size=5.8, align=1, bold=True),
            _fit_one_line_paragraph(fold_items[3], BOLD_FONT, 8.0, 8, min_size=5.8, align=1, bold=True),
            _fit_one_line_paragraph(fold_items[4], BOLD_FONT, 8.0, 8, min_size=5.8, align=1, bold=True),
            _fit_one_line_paragraph(f"合計台数: {_safe_str(data.get('field-35'))}", BOLD_FONT, 8.0, 14, min_size=5.8, align=1, bold=True),
        ]
    ]
    fold_row_table = Table(
        fold_row_data,
        colWidths=[18*mm, 14*mm, 24*mm, 24*mm, 24*mm, 24*mm, 24*mm, 42*mm],
        rowHeights=[6.5 * mm]
    )
    fold_row_table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('BACKGROUND', (0,0), (0,0), colors.whitesmoke),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('PADDING', (0,0), (-1,-1), 1.2),
    ]))
    story.append(fold_row_table)
    story.append(Spacer(1, 0.7 * mm))

    # --- ブロック4: 仕様詳細テーブル（現状維持） ---
    info_bot_data = [
        [
            Paragraph("印刷/製本数", bold_style),
            Paragraph(f"印:{_safe_str(data.get('field-3'))}部 / 製:{_safe_str(data.get('field-4'))}部", normal_style),
            Paragraph("合計台数", bold_style),
            Paragraph(_safe_str(data.get('field-35')), bold_style),
        ],
        [
            Paragraph("仕上寸法", bold_style),
            Paragraph(f"天地:{_safe_str(data.get('field-24'))} / 左右:{_safe_str(data.get('field-25'))} ({_safe_str(data.get('field-44'))})", normal_style),
            Paragraph("付物/見返し", bold_style),
            Paragraph(f"付:{_safe_str(data.get('field-49'))} / 見:{_safe_str(data.get('field-48'))}", normal_style),
        ],
        [
            Paragraph("仕上/背固", bold_style),
            Paragraph(f"{_safe_str(data.get('field-41'))} / {_safe_str(data.get('field-42'))} / {_safe_str(data.get('field-43'))}", normal_style),
            Paragraph("口絵 / 折図", bold_style),
            Paragraph(f"口絵:{_safe_str(data.get('field-65'))}(丁:{_safe_str(data.get('field-66'))}) / 折図:{_safe_str(data.get('field-69'))}", normal_style),
        ],
        [
            Paragraph("袋払い", bold_style),
            Paragraph(f"袋払い: {_safe_str(data.get('field-71'))}", normal_style),
            Paragraph("半製品預かり", bold_style),
            Paragraph(_safe_str(data.get('field-81')), normal_style),
        ],
    ]
    info_bot_table = Table(info_bot_data, colWidths=[22*mm, 72*mm, 22*mm, 78*mm], rowHeights=[5.5*mm] * 4)
    info_bot_table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('BACKGROUND', (0,0), (0,-1), colors.whitesmoke),
        ('BACKGROUND', (2,0), (2,-1), colors.whitesmoke),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('PADDING', (0,0), (-1,-1), 1.5),
    ]))
    story.append(info_bot_table)
    story.append(Spacer(1, 1.0 * mm))

    # --- ブロック5: 表①（1〜54 数字マス目・現状維持） ---
    num_ranges = [range(1, 19), range(19, 37), range(37, 55)]
    t1_rows = []
    t1_heights = []
    t1_style_cmds = [
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('PADDING', (0,0), (-1,-1), 1.0),
    ]
    r_idx = 0
    for rng in num_ranges:
        t1_rows.append([Paragraph(str(i), bold_center_style) for i in rng])
        t1_heights.append(5.0 * mm)
        t1_style_cmds.append(('BACKGROUND', (0, r_idx), (-1, r_idx), colors.whitesmoke))
        r_idx += 1

        t1_rows.append([Paragraph("", normal_style) for _ in rng])
        t1_heights.append(7.5 * mm)
        t1_style_cmds.append(('BACKGROUND', (0, r_idx), (-1, r_idx), colors.white))
        r_idx += 1

    num_grid_table = Table(t1_rows, colWidths=[10.77 * mm] * 18, rowHeights=t1_heights)
    num_grid_table.setStyle(TableStyle(t1_style_cmds))
    story.append(num_grid_table)
    story.append(Spacer(1, 1.0 * mm))

    # --- ブロック6: 表②（現状維持） ---
    memo_labels = ["丁合", "無線", "化粧", "仕上", "見本"]
    t2_rows = []
    t2_heights = []
    t2_style_cmds = [
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('PADDING', (0,0), (-1,-1), 1.2),
    ]
    cur_t2 = 0
    for lbl in memo_labels:
        t2_rows.append([
            Paragraph(f"<b>{lbl}</b>", bold_center_style),
            DATE_LABEL_P1,
            "",
            Paragraph("申送り", normal_style),
        ])
        t2_heights.append(12.5 * mm)
        t2_style_cmds.append(('BACKGROUND', (0, cur_t2), (0, cur_t2), colors.whitesmoke))
        t2_style_cmds.append(('VALIGN', (0, cur_t2), (0, cur_t2), 'MIDDLE'))
        t2_style_cmds.append(('SPAN', (1, cur_t2), (2, cur_t2)))
        t2_style_cmds.append(('FONTNAME', (1, cur_t2), (2, cur_t2), DEFAULT_FONT))
        t2_style_cmds.append(('FONTSIZE', (1, cur_t2), (2, cur_t2), 6.2))
        t2_style_cmds.append(('VALIGN', (1, cur_t2), (2, cur_t2), 'MIDDLE'))
        t2_style_cmds.append(('ALIGN', (1, cur_t2), (2, cur_t2), 'CENTER'))
        t2_style_cmds.append(('VALIGN', (3, cur_t2), (3, cur_t2), 'TOP'))
        t2_style_cmds.append(('ALIGN', (3, cur_t2), (3, cur_t2), 'LEFT'))
        cur_t2 += 1

        if lbl == "見本":
            t2_rows.append([
                Paragraph("", bold_center_style),
                Paragraph("担当：", sample_left_style),
                Paragraph("部<br/>□原本", sample_right_2line_style),
                Paragraph("", normal_style),
            ])
            t2_style_cmds.append(('VALIGN', (1, cur_t2), (1, cur_t2), 'TOP'))
            t2_style_cmds.append(('ALIGN', (1, cur_t2), (1, cur_t2), 'LEFT'))
            t2_style_cmds.append(('VALIGN', (2, cur_t2), (2, cur_t2), 'MIDDLE'))
            t2_style_cmds.append(('ALIGN', (2, cur_t2), (2, cur_t2), 'RIGHT'))
        else:
            t2_rows.append([
                Paragraph("", bold_center_style),
                Paragraph("部", right_bold_style),
                Paragraph("", right_bold_style),
                Paragraph("", normal_style),
            ])
            t2_style_cmds.append(('SPAN', (1, cur_t2), (2, cur_t2)))
            t2_style_cmds.append(('VALIGN', (1, cur_t2), (2, cur_t2), 'MIDDLE'))
            t2_style_cmds.append(('ALIGN', (1, cur_t2), (2, cur_t2), 'RIGHT'))

        t2_heights.append(12.5 * mm)
        t2_style_cmds.append(('BACKGROUND', (0, cur_t2), (0, cur_t2), colors.whitesmoke))
        cur_t2 += 1

        t2_style_cmds.append(('SPAN', (0, cur_t2 - 2), (0, cur_t2 - 1)))
        t2_style_cmds.append(('SPAN', (3, cur_t2 - 2), (3, cur_t2 - 1)))
        t2_style_cmds.append(('LINEBELOW', (1, cur_t2 - 2), (2, cur_t2 - 2), 0.5, colors.grey))
        if lbl == "見本":
            t2_style_cmds.append(('LINEBEFORE', (2, cur_t2 - 1), (2, cur_t2 - 1), 0.5, colors.grey))

    handwriting_table = Table(t2_rows, colWidths=[18*mm, 18*mm, 20*mm, 138*mm], rowHeights=t2_heights)
    handwriting_table.setStyle(TableStyle(t2_style_cmds))
    story.append(handwriting_table)
    story.append(Spacer(1, 1.0 * mm))

    # --- ブロック7: 特記事項 & フッター（現状維持） ---
    p1_note_table = Table(
        [
            [
                Paragraph("<b>特記事項</b>", bold_center_style),
                Paragraph(_safe_str(data.get('field-45'), ''), normal_style),
            ]
        ],
        colWidths=[18*mm, 176*mm],
        rowHeights=[20.0 * mm]
    )
    p1_note_table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('BACKGROUND', (0,0), (0,0), colors.whitesmoke),
        ('VALIGN', (0,0), (0,0), 'MIDDLE'),
        ('VALIGN', (1,0), (1,0), 'TOP'),
        ('PADDING', (0,0), (-1,-1), 1.8),
    ]))
    story.append(p1_note_table)
    story.append(Spacer(1, 0.8 * mm))

    story.append(Paragraph("作成者 ㈱中永製本", footer_right_style))

    # --- 2頁目 ---
    story.append(PageBreak())

    note_data = [
        [Paragraph("特記事項 / 申し送り欄（フリー手書きスペース）", bold_style)],
        [Paragraph(_safe_str(data.get('field-45'), '特記事項なし'), normal_style)]
    ]
    note_table = Table(note_data, colWidths=[194*mm], rowHeights=[5.0*mm, 12.0*mm])
    note_table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('BACKGROUND', (0,0), (0,0), colors.whitesmoke),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ('PADDING', (0,0), (-1,-1), 1.5),
    ]))
    story.append(note_table)
    story.append(Spacer(1, 2.0 * mm))

    # 2頁目チェックリスト（4項目を独立枠として描画・各枠間に8mm間隔・各枠外周太線）
    work_date_block = f"{DATE_LABEL_4CHAR}\n担当者印："
    for sec_idx, (sec_title, items) in enumerate(CHECKLIST_SECTIONS):
        sec_rows = [
            [
                Paragraph(f"<b>{sec_title}</b>", bold_style),
                work_date_block,
                "",
            ]
        ]
        sec_heights = [9.2 * mm]
        sec_style_cmds = [
            ('BOX', (0, 0), (-1, -1), 1.6, colors.black),
            ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.black),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('PADDING', (0, 0), (-1, -1), 1.3),
            ('BACKGROUND', (0, 0), (0, -1), colors.whitesmoke),
            ('ALIGN', (0, 0), (0, -1), 'CENTER'),
            ('SPAN', (1, 0), (2, 0)),
            ('FONTNAME', (1, 0), (2, 0), DEFAULT_FONT),
            ('FONTSIZE', (1, 0), (2, 0), 7.2),
            ('LEADING', (1, 0), (2, 0), 9.5),
            ('ALIGN', (1, 0), (2, 0), 'CENTER'),
            ('LINEBELOW', (1, 0), (2, 0), 1.0, colors.black),
        ]

        for item_text in items:
            sec_rows.append([
                Paragraph("", bold_style),
                Paragraph(item_text, chk_style),
                Paragraph("", chk_style),
            ])
            sec_heights.append(8.0 * mm)

        sec_style_cmds.append(('SPAN', (0, 0), (0, len(items))))

        sec_table = Table(sec_rows, colWidths=[24*mm, 118*mm, 52*mm], rowHeights=sec_heights)
        sec_table.setStyle(TableStyle(sec_style_cmds))
        story.append(sec_table)

        # 各独立枠の間に8mm間隔を空ける
        if sec_idx < len(CHECKLIST_SECTIONS) - 1:
            story.append(Spacer(1, 8.0 * mm))

    story.append(Spacer(1, 2.0 * mm))

    p2_note_table = Table(
        [[Paragraph("<b>注意事項:</b>", bold_style)]],
        colWidths=[194 * mm],
        rowHeights=[22.0 * mm]
    )
    p2_note_table.setStyle(TableStyle([
        ('BOX', (0,0), (-1,-1), 0.5, colors.black),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ('PADDING', (0,0), (-1,-1), 2.0),
    ]))
    story.append(p2_note_table)
    story.append(Spacer(1, 0.8 * mm))

    story.append(Paragraph("作成者 ㈱中永製本", footer_right_style))

    doc.build(story)
    with open(pdf_path, "rb") as f:
        return f.read()


# ==========================================
# 2-A. 面掛表・貼り込み表 Excel生成 (1シート内改ページ・全2頁構成)
# ==========================================
def generate_menkake_excel(data):
    wb = Workbook()
    ws = wb.active
    ws.title = "面掛表_貼り込み表"
    _configure_a4_portrait_print(ws, fit_h=2, margin_lr=0.2, margin_tb=0.15)

    block_widths = [3.5, 6.2, 8.8, 4.3]
    for block_idx in range(4):
        for offset, w in enumerate(block_widths):
            col_idx = block_idx * 4 + offset + 1
            ws.column_dimensions[get_column_letter(col_idx)].width = w

    # --- 1行目: タイトル（14pt・太字） ---
    ws.row_dimensions[1].height = 24
    ws.merge_cells("A1:P1")
    ws["A1"] = "面 掛 表"
    for c in range(1, 17):
        cell = ws.cell(row=1, column=c)
        cell.font = FONT_TITLE_14
        cell.fill = FILL_HEADER_GRAY
        cell.alignment = ALIGN_CENTER
    _apply_box_border(ws, 1, 1, 16, 1)

    # --- 2〜4行目: ヘッダー部 3行（11pt・太字） ---
    ws.row_dimensions[2].height = 20
    ws.merge_cells("A2:B2")
    ws.merge_cells("C2:H2")
    ws.merge_cells("I2:J2")
    ws.merge_cells("K2:P2")

    ws["A2"] = "受注番号"
    ws["C2"] = _safe_str(data.get("field-2"))
    ws["I2"] = "出版社名"
    ws["K2"] = _safe_str(data.get("field-8"))

    for c in range(1, 17):
        cell = ws.cell(row=2, column=c)
        is_label = c in (1, 2, 9, 10)
        cell.font = FONT_MK_HDR_BOLD
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_LEFT
        cell.border = BORDER_GRID

    ws.row_dimensions[3].height = 20
    ws.merge_cells("A3:B3")
    ws.merge_cells("C3:P3")
    ws["A3"] = "書名"
    ws["C3"] = _safe_str(data.get("field-13"))
    for c in range(1, 17):
        cell = ws.cell(row=3, column=c)
        is_label = c in (1, 2)
        cell.font = FONT_MK_HDR_BOLD
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_LEFT
        cell.border = BORDER_GRID

    ws.row_dimensions[4].height = 20
    ws.merge_cells("A4:B4")
    ws.merge_cells("C4:D4")
    ws.merge_cells("E4:F4")
    ws.merge_cells("G4:H4")
    ws.merge_cells("I4:J4")
    ws.merge_cells("K4:L4")
    ws.merge_cells("N4:O4")

    fold_items = _get_fold_items(data)
    ws["A4"] = "総頁数"
    ws["C4"] = _safe_str(data.get("field-82"))
    ws["E4"] = fold_items[0]
    ws["G4"] = fold_items[1]
    ws["I4"] = fold_items[2]
    ws["K4"] = fold_items[3]
    ws["M4"] = fold_items[4]
    ws["N4"] = "合計台数"
    ws["P4"] = _safe_str(data.get("field-35"))

    for c in range(1, 17):
        cell = ws.cell(row=4, column=c)
        is_label = c in (1, 2, 14, 15)
        cell.font = FONT_MK_HDR_BOLD
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID

    # --- 5行目: 表組① ヘッダー ---
    ws.row_dimensions[5].height = 15
    ws.merge_cells("A5:D5")
    ws.merge_cells("E5:H5")
    ws.merge_cells("I5:L5")
    ws.merge_cells("M5:P5")

    ws["A5"] = "面掛"
    ws["E5"] = "備考"
    ws["I5"] = "面掛"
    ws["M5"] = "備考"

    for c in range(1, 17):
        cell = ws.cell(row=5, column=c)
        cell.font = FONT_SMALL_BOLD
        cell.fill = FILL_LABEL_BG
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID

    # --- 6〜15行目: 表組①（高さ 0.8cm = 22.7pt・面掛空欄すべてに「×」中央寄せ） ---
    for i in range(10):
        r = 6 + i
        ws.row_dimensions[r].height = 22.7
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=12)
        ws.merge_cells(start_row=r, start_column=13, end_row=r, end_column=16)

        ws.cell(row=r, column=1, value="×")
        ws.cell(row=r, column=5, value="")
        ws.cell(row=r, column=9, value="×")
        ws.cell(row=r, column=13, value="")

        for c in range(1, 17):
            cell = ws.cell(row=r, column=c)
            cell.font = FONT_BOLD if c in (1, 9) else FONT_SMALL
            cell.fill = FILL_WHITE
            cell.alignment = ALIGN_CENTER if c in (1, 2, 3, 4, 9, 10, 11, 12) else ALIGN_LEFT
            cell.border = BORDER_GRID

    # --- 16行目: 注意事項（高さ 1.3cm = 36.9pt） ---
    ws.row_dimensions[16].height = 36.9
    ws.merge_cells("A16:B16")
    ws.merge_cells("C16:P16")
    ws["A16"] = "注意事項"
    ws["C16"] = ""
    for c in range(1, 17):
        cell = ws.cell(row=16, column=c)
        is_label = c in (1, 2)
        cell.font = FONT_SMALL_BOLD if is_label else FONT_SMALL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_TOP_LEFT
        cell.border = BORDER_GRID

    # --- 17行目: 作業日 枠 ---
    ws.row_dimensions[17].height = 16
    ws.merge_cells("A17:B17")
    ws.merge_cells("C17:P17")
    ws["A17"] = "作業日"
    ws["C17"] = "       年      月      日"
    for c in range(1, 17):
        cell = ws.cell(row=17, column=c)
        is_label = c in (1, 2)
        cell.font = FONT_SMALL_BOLD if is_label else FONT_SMALL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_LEFT
        cell.border = BORDER_GRID

    # --- 18行目: 表組② ヘッダー ---
    ws.row_dimensions[18].height = 15
    sub_headers = ["No", "担当", "折メーター", "折損"] * 4
    for idx, text in enumerate(sub_headers):
        c = idx + 1
        cell = ws.cell(row=18, column=c, value=text)
        cell.font = FONT_SMALL_BOLD
        cell.fill = FILL_LABEL_BG
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID

    # --- 19〜28行目: 表組②（高さ 1.0cm = 28.3pt） ---
    for r_offset in range(10):
        r = 19 + r_offset
        ws.row_dimensions[r].height = 28.3
        for block_idx in range(4):
            base_col = block_idx * 4 + 1
            no_val = r_offset + 1 + (block_idx * 10)

            c_no = ws.cell(row=r, column=base_col, value=no_val)
            c_no.font = FONT_SMALL_BOLD
            c_no.fill = FILL_LABEL_BG
            c_no.alignment = ALIGN_CENTER
            c_no.border = BORDER_GRID

            for sub_c in range(1, 4):
                cell = ws.cell(row=r, column=base_col + sub_c, value="")
                cell.font = FONT_SMALL
                cell.fill = FILL_WHITE
                cell.alignment = ALIGN_CENTER
                cell.border = BORDER_GRID

    # --- 29行目: 注意事項（高さ 1.3cm = 36.9pt） ---
    ws.row_dimensions[29].height = 36.9
    ws.merge_cells("A29:B29")
    ws.merge_cells("C29:P29")
    ws["A29"] = "注意事項"
    ws["C29"] = ""
    for c in range(1, 17):
        cell = ws.cell(row=29, column=c)
        is_label = c in (1, 2)
        cell.font = FONT_SMALL_BOLD if is_label else FONT_SMALL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_TOP_LEFT
        cell.border = BORDER_GRID

    ws.row_breaks.append(Break(id=29))

    # ==========================================
    # 2頁目: 貼り込み表 ＋ 注意事項(1.3cm)
    # ==========================================
    ws.row_dimensions[30].height = 24
    ws.merge_cells("A30:P30")
    ws["A30"] = "貼 り 込 み 表"
    for c in range(1, 17):
        cell = ws.cell(row=30, column=c)
        cell.font = FONT_TITLE_14
        cell.fill = FILL_HEADER_GRAY
        cell.alignment = ALIGN_CENTER
    _apply_box_border(ws, 1, 30, 16, 30)

    ws.row_dimensions[31].height = 4

    ws.row_dimensions[32].height = 19
    ws.merge_cells("A32:B32")
    ws.merge_cells("C32:G32")
    ws.merge_cells("I32:J32")
    ws.merge_cells("K32:L32")
    ws.merge_cells("M32:P32")

    ws["A32"] = "書名"
    ws["C32"] = _safe_str(data.get("field-13"))
    ws["H32"] = "部数"
    ws["I32"] = f"{_safe_str(data.get('field-4', '500'))} 部"
    ws["K32"] = "作業日"
    ws["M32"] = "     年     月     日"

    for c in range(1, 17):
        cell = ws.cell(row=32, column=c)
        is_label = c in (1, 2, 8, 11, 12)
        cell.font = FONT_SMALL_BOLD if is_label else FONT_SMALL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        if is_label:
            cell.alignment = ALIGN_CENTER
        elif c in (9, 10):
            cell.alignment = ALIGN_RIGHT
        else:
            cell.alignment = ALIGN_LEFT
        cell.border = BORDER_GRID

    ws.row_dimensions[33].height = 4

    ws.row_dimensions[34].height = 19
    ws.merge_cells("A34:E34")
    ws.merge_cells("F34:G34")
    ws.merge_cells("H34:I34")
    ws.merge_cells("J34:K34")
    ws.merge_cells("L34:P34")

    ws["A34"] = "貼り込み箇所"
    ws["F34"] = "本数"
    ws["H34"] = "半端"
    ws["J34"] = "ヤレ枚数"
    ws["L34"] = "備考"

    for c in range(1, 17):
        cell = ws.cell(row=34, column=c)
        cell.font = FONT_SMALL_BOLD
        cell.fill = FILL_LABEL_BG
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID

    # 貼り込み箇所（左25mm空白＋「折〜」＋中央22mm空白＋「折」／太字・1行収まり）
    # A-E列幅合計 = 3.5 + 6.2 + 8.8 + 4.3 + 3.5 = 26.3
    pasting_location_text = (
        "\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000"
        "折〜"
        "\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000\u3000"
        "折"
    )
    align_pasting_loc = Alignment(horizontal="left", vertical="center", wrap_text=False)

    for i in range(24):
        r = 35 + i
        ws.row_dimensions[r].height = 20.5
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=16)

        ws.cell(row=r, column=1, value=pasting_location_text)
        ws.cell(row=r, column=6, value="本")
        ws.cell(row=r, column=8, value="本")
        ws.cell(row=r, column=10, value="枚")
        ws.cell(row=r, column=12, value="")

        for c in range(1, 17):
            cell = ws.cell(row=r, column=c)
            cell.font = FONT_BOLD if 1 <= c <= 5 else FONT_NORMAL
            cell.fill = FILL_WHITE
            if 1 <= c <= 5:
                cell.alignment = align_pasting_loc
            elif 6 <= c <= 11:
                cell.alignment = ALIGN_RIGHT
            else:
                cell.alignment = ALIGN_LEFT
            cell.border = BORDER_GRID

    ws.row_dimensions[59].height = 4

    ws.row_dimensions[60].height = 36.9
    ws.merge_cells("A60:B60")
    ws.merge_cells("C60:P60")
    ws["A60"] = "注意事項"
    ws["C60"] = ""
    for c in range(1, 17):
        cell = ws.cell(row=60, column=c)
        is_label = c in (1, 2)
        cell.font = FONT_SMALL_BOLD if is_label else FONT_SMALL
        cell.fill = FILL_LABEL_BG if is_label else FILL_WHITE
        cell.alignment = ALIGN_CENTER if is_label else ALIGN_TOP_LEFT
        cell.border = BORDER_GRID

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# 2-B. 面掛表・貼り込み表 PDF生成（2ページ構成・貼り込み箇所25mm/22mm空白・太字・1行収まり反映）
# ==========================================
def generate_menkake_pdf(data):
    pdf_path = "temp_menkake.pdf"
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        rightMargin=8 * mm, leftMargin=8 * mm,
        topMargin=3.0 * mm, bottomMargin=3.0 * mm
    )

    title_style = ParagraphStyle('Title14Bold', fontName=BOLD_FONT, fontSize=14, leading=18, alignment=1)
    hdr11_style = ParagraphStyle('Hdr11Bold', fontName=BOLD_FONT, fontSize=11, leading=13)
    hdr11_center = ParagraphStyle('Hdr11Center', fontName=BOLD_FONT, fontSize=11, leading=13, alignment=1)
    normal_style = ParagraphStyle('Normal7', fontName=DEFAULT_FONT, fontSize=7, leading=8.5)
    bold_style = ParagraphStyle('Bold7', fontName=BOLD_FONT, fontSize=7, leading=8.5)
    center_style = ParagraphStyle('Center7', fontName=DEFAULT_FONT, fontSize=7, leading=8.5, alignment=1)
    bold_center_style = ParagraphStyle('BoldCenter7', fontName=BOLD_FONT, fontSize=7, leading=8.5, alignment=1)
    right_style = ParagraphStyle('Right7', fontName=DEFAULT_FONT, fontSize=7, leading=8.5, alignment=2)
    center_65pt = ParagraphStyle('Center65', fontName=DEFAULT_FONT, fontSize=6.5, leading=8, alignment=1)
    bold_center_65pt = ParagraphStyle('BoldCenter65', fontName=BOLD_FONT, fontSize=6.5, leading=8, alignment=1)

    story = []

    # --- 1頁目: 面掛表 ---
    story.append(Paragraph("面 掛 表", title_style))
    story.append(Spacer(1, 0.8 * mm))

    top_info_data = [
        [
            Paragraph(f"受注番号: {_safe_str(data.get('field-2'))}", hdr11_style),
            Paragraph(f"出版社名: {_safe_str(data.get('field-8'))}", hdr11_style),
        ]
    ]
    top_info_table = Table(top_info_data, colWidths=[97 * mm, 97 * mm], rowHeights=[6.0 * mm])
    top_info_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('PADDING', (0, 0), (-1, -1), 1.2),
    ]))
    story.append(top_info_table)
    story.append(Spacer(1, 0.5 * mm))

    book_title_data = [[Paragraph(f"書名: {_safe_str(data.get('field-13'))}", hdr11_style)]]
    book_title_table = Table(book_title_data, colWidths=[194 * mm], rowHeights=[6.0 * mm])
    book_title_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('PADDING', (0, 0), (-1, -1), 1.2),
    ]))
    story.append(book_title_table)
    story.append(Spacer(1, 0.5 * mm))

    fold_items = _get_fold_items(data)
    spec_data = [
        [
            Paragraph(f"総頁数: {_safe_str(data.get('field-82'))}", hdr11_style),
            Paragraph(fold_items[0], hdr11_center),
            Paragraph(fold_items[1], hdr11_center),
            Paragraph(fold_items[2], hdr11_center),
            Paragraph(fold_items[3], hdr11_center),
            Paragraph(fold_items[4], hdr11_center),
            Paragraph(f"合計台数: {_safe_str(data.get('field-35'))}", hdr11_style),
        ]
    ]
    spec_table = Table(
        spec_data,
        colWidths=[34 * mm, 24.8 * mm, 24.8 * mm, 24.8 * mm, 24.8 * mm, 24.8 * mm, 36 * mm],
        rowHeights=[6.0 * mm]
    )
    spec_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('LINEAFTER', (0, 0), (0, 0), 0.5, colors.grey),
        ('LINEAFTER', (5, 0), (5, 0), 0.5, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('PADDING', (0, 0), (-1, -1), 1.0),
    ]))
    story.append(spec_table)
    story.append(Spacer(1, 0.6 * mm))

    t1_headers = [
        Paragraph("面掛", bold_center_style),
        Paragraph("備考", bold_center_style),
        Paragraph("面掛", bold_center_style),
        Paragraph("備考", bold_center_style),
    ]
    t1_rows = [t1_headers]
    for _ in range(10):
        t1_rows.append([
            Paragraph("×", bold_center_style),
            Paragraph("", normal_style),
            Paragraph("×", bold_center_style),
            Paragraph("", normal_style),
        ])

    t1_table = Table(
        t1_rows,
        colWidths=[42 * mm, 55 * mm, 42 * mm, 55 * mm],
        rowHeights=[4.5 * mm] + [8.0 * mm] * 10
    )
    t1_table.setStyle(TableStyle([
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('BACKGROUND', (0, 0), (-1, 0), colors.whitesmoke),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 0), (0, -1), 'CENTER'),
        ('ALIGN', (2, 0), (2, -1), 'CENTER'),
        ('PADDING', (0, 0), (-1, -1), 1.0),
    ]))
    story.append(t1_table)
    story.append(Spacer(1, 0.6 * mm))

    note_data1 = [[Paragraph("注意事項:", bold_style)]]
    note_table1 = Table(note_data1, colWidths=[194 * mm], rowHeights=[13.0 * mm])
    note_table1.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('PADDING', (0, 0), (-1, -1), 1.5),
    ]))
    story.append(note_table1)
    story.append(Spacer(1, 0.6 * mm))

    space_ym = "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
    work_date_str = f"<b>作業日:</b>{space_ym}年{space_ym}月{space_ym}日"
    work_date_data = [[Paragraph(work_date_str, normal_style)]]
    work_date_table = Table(work_date_data, colWidths=[194 * mm], rowHeights=[4.8 * mm])
    work_date_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('PADDING', (0, 0), (-1, -1), 1.2),
    ]))
    story.append(work_date_table)
    story.append(Spacer(1, 0.6 * mm))

    sub_headers = [
        Paragraph("No", bold_center_65pt), Paragraph("担当", center_65pt), Paragraph("折メーター", center_65pt), Paragraph("折損", bold_center_65pt),
        Paragraph("No", bold_center_65pt), Paragraph("担当", center_65pt), Paragraph("折メーター", center_65pt), Paragraph("折損", bold_center_65pt),
        Paragraph("No", bold_center_65pt), Paragraph("担当", center_65pt), Paragraph("折メーター", center_65pt), Paragraph("折損", bold_center_65pt),
        Paragraph("No", bold_center_65pt), Paragraph("担当", center_65pt), Paragraph("折メーター", center_65pt), Paragraph("折損", bold_center_65pt),
    ]
    sub_rows = [sub_headers]
    for r in range(10):
        sub_rows.append([
            Paragraph(str(r + 1), center_65pt), Paragraph("", normal_style), Paragraph("", normal_style), Paragraph("", center_65pt),
            Paragraph(str(r + 11), center_65pt), Paragraph("", normal_style), Paragraph("", normal_style), Paragraph("", center_65pt),
            Paragraph(str(r + 21), center_65pt), Paragraph("", normal_style), Paragraph("", normal_style), Paragraph("", center_65pt),
            Paragraph(str(r + 31), center_65pt), Paragraph("", normal_style), Paragraph("", normal_style), Paragraph("", center_65pt),
        ])

    sub_col_widths = [
        7.5 * mm, 13 * mm, 19 * mm, 9 * mm,
        7.5 * mm, 13 * mm, 19 * mm, 9 * mm,
        7.5 * mm, 13 * mm, 19 * mm, 9 * mm,
        7.5 * mm, 13 * mm, 19 * mm, 9 * mm,
    ]
    sub_table = Table(
        sub_rows,
        colWidths=sub_col_widths,
        rowHeights=[4.5 * mm] + [10.0 * mm] * 10
    )
    sub_table.setStyle(TableStyle([
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('BACKGROUND', (0, 0), (-1, 0), colors.whitesmoke),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('PADDING', (0, 0), (-1, -1), 0.8),
    ]))
    story.append(sub_table)
    story.append(Spacer(1, 0.6 * mm))

    note_data2 = [[Paragraph("注意事項:", bold_style)]]
    note_table2 = Table(note_data2, colWidths=[194 * mm], rowHeights=[13.0 * mm])
    note_table2.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('PADDING', (0, 0), (-1, -1), 1.5),
    ]))
    story.append(note_table2)

    # --- 2頁目: 貼り込み表 ＋ 注意事項(1.3cm) ---
    story.append(PageBreak())

    story.append(Paragraph("貼 り 込 み 表", title_style))
    story.append(Spacer(1, 1.2 * mm))

    work_date_pasting = f"<b>作業日:</b>{space_ym}  年{space_ym}  月{space_ym}  日"

    pasting_info_data = [
        [
            Paragraph(f"<b>書名:</b> {_safe_str(data.get('field-13'))}", normal_style),
            Paragraph(f"<b>部数:</b> {_safe_str(data.get('field-4', '500'))} 部", normal_style),
            Paragraph(work_date_pasting, normal_style),
        ]
    ]
    pasting_info_table = Table(pasting_info_data, colWidths=[84 * mm, 45 * mm, 65 * mm], rowHeights=[5.5 * mm])
    pasting_info_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('BACKGROUND', (0, 0), (-1, -1), colors.whitesmoke),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('PADDING', (0, 0), (-1, -1), 2.0),
    ]))
    story.append(pasting_info_table)
    story.append(Spacer(1, 1.2 * mm))

    pasting_headers2 = [
        Paragraph("貼り込み箇所", bold_center_style),
        Paragraph("本数", bold_center_style),
        Paragraph("半端", bold_center_style),
        Paragraph("ヤレ枚数", bold_center_style),
        Paragraph("備考", bold_center_style),
    ]
    pasting_rows2 = [pasting_headers2]

    # 左25mm空白＋「折〜」＋中央22mm空白＋「折」（太字・1行収まり）
    pasting_font_size = 6.5
    pasting_loc_style = ParagraphStyle(
        'PastingLocBold65',
        fontName=BOLD_FONT,
        fontSize=pasting_font_size,
        leading=8.0,
        alignment=0,
    )
    sp_left_25mm = _pdf_space_mm(25.0, BOLD_FONT, pasting_font_size)
    sp_mid_22mm = _pdf_space_mm(22.0, BOLD_FONT, pasting_font_size)
    pasting_cell_text = f"{sp_left_25mm}折〜{sp_mid_22mm}折"

    for _ in range(24):
        pasting_rows2.append([
            Paragraph(pasting_cell_text, pasting_loc_style),
            Paragraph("本", right_style),
            Paragraph("本", right_style),
            Paragraph("枚", right_style),
            Paragraph("", normal_style),
        ])

    pasting_table2 = Table(
        pasting_rows2,
        colWidths=[60 * mm, 24.5 * mm, 24.5 * mm, 24.5 * mm, 60.5 * mm],
        rowHeights=[5.2 * mm] + [8.4 * mm] * 24
    )
    pasting_table2.setStyle(TableStyle([
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('BACKGROUND', (0, 0), (-1, 0), colors.whitesmoke),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 1), (0, -1), 'LEFT'),
        ('ALIGN', (1, 1), (3, -1), 'RIGHT'),
        ('PADDING', (0, 0), (-1, -1), 1.5),
    ]))
    story.append(pasting_table2)
    story.append(Spacer(1, 1.2 * mm))

    pasting_note_data = [[Paragraph("注意事項:", bold_style)]]
    pasting_note_table = Table(pasting_note_data, colWidths=[194 * mm], rowHeights=[13.0 * mm])
    pasting_note_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('PADDING', (0, 0), (-1, -1), 1.5),
    ]))
    story.append(pasting_note_table)

    doc.build(story)
    with open(pdf_path, "rb") as f:
        return f.read()


# ==========================================
# メイン画面処理 (URLパラメータ連動 ＆ ボタン選択)
# ==========================================
query_params = st.query_params
url_order_no = query_params.get("ord", None)

st.info("💡 DBpocketの受注番号から、必要な帳票（製本進行カード または 面掛表・貼り込み表）を選んでPDF・Excel出力できます。")

input_order_no = st.text_input("受注番号を入力", value=url_order_no if url_order_no else "")

if input_order_no:
    with st.spinner(f"受注番号 {input_order_no} のデータをDBpocketから取得中..."):
        record_data = fetch_record_by_order(input_order_no)

    if record_data:
        st.success(f"✨ 対象レコードが見つかりました: **{record_data.get('field-13', '')}** ({record_data.get('field-8', '')})")

        st.markdown("---")
        st.subheader("🖨️ 出力する帳票を選択してください")

        col_btn1, col_btn2 = st.columns(2)

        with col_btn1:
            st.markdown("#### 📋 製本進行カード（全2頁）")
            st.write("表②")
            progress_pdf_bytes = generate_progress_card_pdf(record_data)
            progress_xlsx_bytes = generate_progress_card_excel(record_data)

            st.download_button(
                label="📥 進行カードPDFをダウンロード",
                data=progress_pdf_bytes,
                file_name=f"製本進行カード_{input_order_no}.pdf",
                mime="application/pdf",
                type="primary",
                key="btn_progress_pdf",
                use_container_width=True,
            )
            st.download_button(
                label="📊 進行カードExcelをダウンロード",
                data=progress_xlsx_bytes,
                file_name=f"製本進行カード_{input_order_no}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="btn_progress_xlsx",
                use_container_width=True,
            )

        with col_btn2:
            st.markdown("#### 📋 面掛表・貼り込み表（全2頁）")
            st.write("面掛表・表組①")
            menkake_pdf_bytes = generate_menkake_pdf(record_data)
            menkake_xlsx_bytes = generate_menkake_excel(record_data)

            st.download_button(
                label="📥 面掛表・貼り込み表PDFをダウンロード",
                data=menkake_pdf_bytes,
                file_name=f"面掛表_貼り込み表_{input_order_no}.pdf",
                mime="application/pdf",
                type="primary",
                key="btn_menkake_pdf",
                use_container_width=True,
            )
            st.download_button(
                label="📊 面掛表・貼り込み表Excelをダウンロード",
                data=menkake_xlsx_bytes,
                file_name=f"面掛表_貼り込み表_{input_order_no}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="btn_menkake_xlsx",
                use_container_width=True,
            )
    else:
        st.error(f"❌ 受注番号「{input_order_no}」に一致するレコードが見つかりませんでした。")
else:
    st.warning("⚠️ 受注番号を入力してください（URLパラメータ `?ord=番号` からも自動読み込みされます）。")