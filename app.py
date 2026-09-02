# streamlit run /Users/hiroto/Documents/Github/auto-translation-ifplus/app.py

import streamlit as st
import pandas as pd
import unicodedata
import re
import requests as _requests
import time as _time
from datetime import datetime
from io import BytesIO
from openpyxl.styles import Alignment, Border, Side, PatternFill, Font
from openpyxl import load_workbook
import xlrd
import os

# -----------------------------
# Persistent CSV save location
# -----------------------------
SAVE_PATH = "manufacturer_map.csv"

# -----------------------------
# Default manufacturer map
# -----------------------------
manufacturer_map_default = {
    'アーケイン・ティンマン': 'arcane tinmen',
    'アルマビアンカ': 'armabianca',
    'ホビージャパン': 'HOBBY JAPAN',
    'アニプレックス': 'ANIPLEX',
    'レジェンドストーリースタジオ': 'Legend Story Studios',
    'キース': 'Key-th',
    'バンダイキャンディ': 'Bandai Candy',
    'バンダイ': 'Bandai',
    'バンダイカード': 'Bandai Card',
    'ブロッコリー': 'Broccoli',
    'ブシロード': 'Bushiroad',
    'ブシロードクリエイティブ': 'Bushiroad creative',
    'タカラトミーマー': 'Takara Tomy Marketing',
    'ウィザーズ': 'Wizards',
    'アニメイトインターナショナル': 'Animate International Inc.',
    'TBSグロウディア': 'TBS GLOWDIA, Inc.',
    'クラックス': 'CRUX',
    'キャラバン': 'Caravan',
    '大遊': 'Daiyu',
    'ドラゴンシールド': 'DRAGON SHIELD',
    'エンスカイ': 'ENSKY',
    'エポック': 'Epoc',
    'フォルテ': 'Forte',
    'ソルインターナショナル': 'SOL International',
    'リーメント': 'Rement',
    'ポケモン': 'Pokemon',
    'ムービック': 'Movic',
    'マイルストーン': 'MILESTONE',
    '松本商事': 'Matsumoto Shoji',
    'クロックワークス': 'THE KLOCKWORX',
    '川島製作所': 'Kawashima Seisakusho',
    '角川メディアファクトリー': 'KADOKAWA Media Factory',
    '角川': 'KADOKAWA',
    'ホビーストック': 'HOBBY STOCK',
    'ホビーベース': 'HOBBY BASE',
    'ホビーベースイエローサブ': 'HOBBY BASE Yellow Submarine',
    'ハセプロ': 'Hase Pro',
    'ウルトラプロ': 'Ultra Pro',
    'やのまん': 'Yanoman',
    '小学館': 'ShogakukanPS',
    'スクエアエニックス': 'Square Enix',
    'スターマイン': 'STARMINE',
    'スタイルボックス': 'Stylebox',
    'サブロール': 'SUBROLL',
    'タカラトミー': 'Takara Tomy',
    'タカラトミーアーツ': 'Takara Tomy Arts',
    'アルティメットガード': 'Ultimate Guard',
    'カプコム': 'CAPCOM',
    'マックスゲームズ': 'MAXGAMES',
    'ペンギンパレード': 'Penguin Parade',
    'プルーフ': 'PROOF',
    'ツキナギ': 'Tsukinagi',
    'シーワン': 'Xiwang',
    'シーズナルプランツ': 'Seasonal plants'
}

# -----------------------------
# Helpers
# -----------------------------
def norm_text(s: str) -> str:
    return unicodedata.normalize('NFKC', str(s)).strip()

def _hash_df(df: pd.DataFrame) -> int:
    """DataFrameの内容ハッシュを返す（変更検知用）"""
    try:
        cols = [c for c in ['Japanese', 'English'] if c in df.columns]
        return int(pd.util.hash_pandas_object(
            df[cols].fillna('').reset_index(drop=True)
        ).sum())
    except Exception:
        return 0

# 月番号 → 英語略称 / フル名
_MON_ABBR = {'1':'Jan','2':'Feb','3':'Mar','4':'Apr','5':'May','6':'Jun',
              '7':'Jul','8':'Aug','9':'Sep','10':'Oct','11':'Nov','12':'Dec'}
_MON_FULL = {'1':'January','2':'February','3':'March','4':'April','5':'May','6':'June',
             '7':'July','8':'August','9':'September','10':'October','11':'November','12':'December'}

def translate_ja_date(text: str) -> str:
    """日本語の発売日テキストをネットワーク不要で英語へ変換。
    例: '9月下旬' → 'End Sep.'  '7月中旬～下旬' → 'Mid-Jul.'  '10月上旬' → 'Early Oct.'
    """
    t = norm_text(text)
    if not t or t.lower() == 'nan':
        return ''
    if '未定' in t or '調整' in t:
        return 'TBD'
    if '年末' in t:
        return 'End of Year'
    m = re.search(r'(\d{1,2})月', t)
    if not m:
        return t  # 変換できない場合はそのまま
    mon = m.group(1)
    abbr = _MON_ABBR.get(mon, mon + 'M')
    full = _MON_FULL.get(mon, mon + 'M')
    if '上旬' in t:
        return f'Early {abbr}.'
    if '中旬' in t:          # 中旬～下旬 も Mid にまとめる
        return f'Mid-{abbr}.'
    if '下旬' in t or '末' in t:
        return f'End {abbr}.'
    return full              # "7月" だけなら "July"

# -----------------------------
# Load from CSV and MERGE with defaults
# -----------------------------
def load_map_df():
    default_df = (
        pd.DataFrame.from_dict(manufacturer_map_default, orient='index', columns=['English'])
        .reset_index().rename(columns={'index': 'Japanese'})
        .astype(str)
    )
    default_df['__key'] = default_df['Japanese'].map(norm_text)

    if os.path.exists(SAVE_PATH):
        try:
            csv_df = pd.read_csv(SAVE_PATH, dtype=str).fillna('')
        except Exception:
            csv_df = pd.DataFrame(columns=['Japanese', 'English'])
        if 'Japanese' not in csv_df or 'English' not in csv_df:
            csv_df = pd.DataFrame(columns=['Japanese', 'English'])
        csv_df['__key'] = csv_df['Japanese'].map(norm_text)

        merged = pd.merge(
            default_df[['__key', 'Japanese', 'English']].rename(columns={'English': 'English_default'}),
            csv_df[['__key', 'Japanese', 'English']].rename(columns={'Japanese': 'Japanese_csv', 'English': 'English_csv'}),
            on='__key', how='left'
        )
        merged['Japanese'] = merged['Japanese_csv'].fillna(merged['Japanese'])
        merged['English'] = merged['English_csv'].fillna(merged['English_default'])
        merged = merged[['Japanese', 'English', '__key']]

        only_csv = csv_df[~csv_df['__key'].isin(merged['__key'])][['Japanese', 'English', '__key']]
        out = pd.concat([merged, only_csv], ignore_index=True)
        out = out.drop_duplicates(subset='__key').drop(columns='__key').sort_values('Japanese').reset_index(drop=True)
        return out
    else:
        return default_df.drop(columns='__key', errors='ignore')

# -----------------------------
# Save map to CSV with guard
# -----------------------------
def save_map_df(df):
    cols = ['Japanese', 'English']
    df_out = df.copy()
    for c in cols:
        if c not in df_out:
            df_out[c] = ''
    df_out = df_out[cols]
    df_out.to_csv(SAVE_PATH, index=False)

# -----------------------------
# App UI
# -----------------------------
st.sidebar.header("メーカー名 日本語から英語")

# Load or initialize map in session
if "manufacturer_df" not in st.session_state:
    st.session_state.manufacturer_df = load_map_df()
    # 最初に読み込んだ状態を基準ハッシュとして保存
    st.session_state._mfr_hash = _hash_df(st.session_state.manufacturer_df)

# Merge button to pull new defaults into current table
if st.sidebar.button("新しく会社名を入れた時のみ押す"):
    st.session_state.manufacturer_df = load_map_df()
    save_map_df(st.session_state.manufacturer_df)
    st.session_state._mfr_hash = _hash_df(st.session_state.manufacturer_df)
    st.sidebar.success("辞書をマージして保存しました")

# Editor（key を固定してリセットを防ぐ）
edited_df = st.sidebar.data_editor(
    st.session_state.manufacturer_df,
    num_rows="dynamic",
    use_container_width=True,
    key="manufacturer_editor"
)

# データが実際に変わったときだけ CSV 保存＆ベースデータ更新
# （ベースデータを毎回変えると data_editor がリセットされ「2回入力」問題の原因になる）
_curr_hash = _hash_df(edited_df)
if _curr_hash != st.session_state.get('_mfr_hash'):
    save_map_df(edited_df)
    st.session_state._mfr_hash = _curr_hash
    st.session_state.manufacturer_df = edited_df.reset_index(drop=True)

# Dict for mapping
manufacturer_map = dict(zip(edited_df["Japanese"], edited_df["English"]))

# Month map for release text clean
month_map = {
    'January':'Jan','February':'Feb','March':'Mar',
    'April':'Apr','May':'May','June':'Jun',
    'July':'Jul','August':'Aug','September':'Sep',
    'October':'Oct','November':'Nov','December':'Dec'
}

_GTX_HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
}

def _google_translate(text: str) -> str:
    """Direct call to Google's public gtx endpoint — no HTML scraping, very stable."""
    if not text:
        return text
    url = "https://translate.googleapis.com/translate_a/single"
    params = {'client': 'gtx', 'sl': 'ja', 'tl': 'en', 'dt': 't', 'q': text}
    for attempt in range(3):
        try:
            r = _requests.get(url, params=params, headers=_GTX_HEADERS, timeout=10)
            r.raise_for_status()
            data = r.json()
            return ''.join(seg[0] for seg in data[0] if seg[0])
        except Exception:
            if attempt < 2:
                _time.sleep(1.5 ** attempt)  # 0s, 1.5s と待機してリトライ
            else:
                raise

st.title("商品案内 Excel Translator")
st.write("xls か xlsx をアップロードしてください。翻訳と整形を行います。")

uploaded = st.file_uploader("Excel を選択", type=["xls", "xlsx"])
if not uploaded:
    st.stop()

# Read bytes
data = uploaded.read()
ext = uploaded.name.split('.')[-1].lower()

# Extract hyperlinks from 商品名 column if present
hyperlinks = []
if ext == 'xls':
    try:
        book = xlrd.open_workbook(file_contents=data)
        sheet = book.sheet_by_index(0)
        headers = [str(sheet.cell_value(0, c)) for c in range(sheet.ncols)]
        try:
            name_idx = headers.index('商品名')
        except ValueError:
            name_idx = None
        if name_idx is not None:
            # xlrd hyperlink map exists only for old versions
            linkmap = getattr(sheet, "hyperlink_map", {})
            for r in range(1, sheet.nrows):
                hl = linkmap.get((r, name_idx))
                try:
                    url = hl.url_or_path if hl else None
                except Exception:
                    url = None
                hyperlinks.append(url)
        else:
            hyperlinks = [None] * (sheet.nrows - 1)
    except Exception:
        hyperlinks = []
    df = pd.read_excel(BytesIO(data), engine='xlrd')
else:
    wb = load_workbook(BytesIO(data), data_only=True)
    ws = wb.active
    name_idx = None
    for cell in ws[1]:
        if cell.value == '商品名':
            name_idx = cell.column - 1
            break
    if name_idx is not None:
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            cell = row[name_idx]
            hyperlinks.append(cell.hyperlink.target if cell.hyperlink else None)
    else:
        hyperlinks = [None] * (ws.max_row - 1)
    df = pd.read_excel(BytesIO(data), engine='openpyxl')

# Drop and rename
df = df.drop(columns=['Category', '発注希望数', '備考'], errors='ignore')
df = df.rename(columns={
    '発注締日': 'Deadline',
    '発売日': 'Release',
    'メーカー': 'Maker',
    '商品名': 'Name',
    '内箱': 'Inner',
    '外箱': 'Carton',
    'BOX/carton': 'BOX/carton',
    'Maker price': 'Maker price',
    'OFF price': 'OFF price',
    'OFF %': 'OFF %',
    'JAN': 'JAN'
})

# Formatting functions
def format_dates_off_jan(df_in: pd.DataFrame) -> pd.DataFrame:
    df_out = df_in.copy()
    if 'Deadline' in df_out:
        df_out['Deadline'] = pd.to_datetime(df_out['Deadline'], errors='coerce').dt.strftime('%d-%b')
    if 'OFF %' in df_out:
        df_out['OFF %'] = (
            pd.to_numeric(df_out['OFF %'], errors='coerce')
              .mul(100).round()
              .astype('Int64').astype(str)
              .replace('<NA>', '')
              .apply(lambda x: x + '%' if x else '')
        )
    if 'JAN' in df_out:
        def fmt_jan(x):
            try:
                return f"{int(x):013d}"
            except Exception:
                return ""
        df_out['JAN'] = df_out['JAN'].apply(lambda x: fmt_jan(x) if pd.notna(x) else "")
    return df_out

def format_prices(df_in: pd.DataFrame) -> pd.DataFrame:
    df_out = df_in.copy()
    for col in ['Maker price', 'OFF price']:
        if col in df_out:
            def fmt_price(x):
                try:
                    return f"{int(float(x)):,}"
                except Exception:
                    return ""
            df_out[col] = df_out[col].apply(lambda x: fmt_price(x) if pd.notna(x) else "")
    return df_out

def normalize_maker(df_in: pd.DataFrame) -> pd.DataFrame:
    df_out = df_in.copy()
    if 'Maker' in df_out:
        df_out['Maker'] = df_out['Maker'].fillna('').astype(str).apply(
            lambda x: manufacturer_map.get(norm_text(x), norm_text(x))
        )
    return df_out

# Apply formatting
df = format_dates_off_jan(df)
df = format_prices(df)
df = normalize_maker(df)

# Progress and status
progress_bar = st.progress(0)
message_placeholder = st.empty()

# Translate Name with URL preservation
if 'Name' in df:
    total = len(df)
    translated_names = []
    translation_errors = 0
    for i, val in enumerate(df['Name'].fillna('')):
        txt = str(val).strip()
        urls = re.findall(r'(https?://\S+)', txt)
        text_only = re.sub(r'https?://\S+', '', txt).strip()
        try:
            tr_text = _google_translate(text_only) if text_only else text_only
            if not tr_text:
                tr_text = text_only
        except Exception:
            tr_text = text_only
            # 元テキストに日本語（ひらがな・カタカナ・漢字）が残っている場合のみ本当の失敗
            if re.search(r'[぀-鿿]', text_only):
                translation_errors += 1
        translated = tr_text + (' ' + ' '.join(urls) if urls else '')
        translated_names.append(translated)
        pct = int((i + 1) / max(total, 1) * 100)
        progress_bar.progress(pct)
        if pct == 100:
            message_placeholder.text('ダウンロードボタンがもう少しで出ます')
    if translation_errors:
        st.warning(f"⚠️ {translation_errors}件の商品名翻訳に失敗しました（Google Translateに接続できませんでした）")
    df['Name'] = translated_names

# Release handling（日本語テキストは正規表現で変換、翻訳不要）
if 'Release' in df:
    new_vals = []
    for val in df['Release']:
        dt = pd.to_datetime(val, errors='coerce')
        if pd.notna(dt):
            new_vals.append(dt.strftime('%d-%b'))
        else:
            s = str(val).strip() if pd.notna(val) else ''
            new_vals.append(translate_ja_date(s) if s else '')
    df['Release'] = new_vals

# Column order
order = ['Deadline', 'Release', 'Maker', 'JAN', 'Name', 'Inner', 'Carton', 'BOX/carton', 'Maker price', 'OFF price', 'OFF %']
df = df[[c for c in order if c in df.columns]]

# Write to Excel buffer with widths and hyperlink styles
buffer = BytesIO()
with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
    df.to_excel(writer, index=False, sheet_name='Sheet1')
    ws_out = writer.sheets['Sheet1']

    # column widths
    for col_cells in ws_out.columns:
        values = [str(c.value) if c.value is not None else "" for c in col_cells]
        width = min(max((len(v) for v in values), default=0) + 2, 50)
        ws_out.column_dimensions[col_cells[0].column_letter].width = width

    # border style (thin grid on all cells)
    thin = Side(border_style='thin', color='000000')
    all_borders = Border(left=thin, right=thin, top=thin, bottom=thin)

    # A,B,J,K列（Deadline, Release, OFF price, OFF %）：薄オレンジ背景＋オレンジ文字（ヘッダー含む全行）
    orange_cols = {'Deadline', 'Release', 'OFF price', 'OFF %'}
    orange_fill = PatternFill(fill_type='solid', fgColor='FFD9B3')   # 薄オレンジ
    orange_font = Font(color='E67000', bold=True)                     # オレンジ（ヘッダー）
    orange_font_data = Font(color='E67000', bold=True)                 # オレンジ・太字（データ）

    # C〜I列（Maker〜Maker price）：ヘッダーはやや濃い紫、データ行は薄い紫、文字は黒
    purple_hdr_fill  = PatternFill(fill_type='solid', fgColor='C8A8E0')  # やや濃い紫
    purple_data_fill = PatternFill(fill_type='solid', fgColor='E8D5F5')  # 薄い紫
    black_font       = Font(color='000000')
    black_font_bold  = Font(color='000000', bold=True)

    # alignment and hyperlinks
    headers = [cell.value for cell in next(ws_out.iter_rows(min_row=1, max_row=1))]
    hdr_index = {h: i for i, h in enumerate(headers)}
    for row_idx, row in enumerate(ws_out.iter_rows(min_row=1, max_row=ws_out.max_row), start=1):
        for col_idx, cell in enumerate(row):
            hdr = headers[col_idx]
            cell.border = all_borders
            if row_idx == 1:
                # ヘッダー行：列グループ別に色分け＋縦書き
                if hdr in orange_cols:
                    cell.fill = orange_fill
                    cell.font = orange_font
                else:
                    cell.fill = purple_hdr_fill
                    cell.font = black_font_bold
                cell.alignment = Alignment(horizontal='center', vertical='center', text_rotation=180)
                continue
            # データ行
            if hdr in orange_cols:
                cell.fill = orange_fill
                cell.font = orange_font_data
            else:
                cell.fill = purple_data_fill
                cell.font = black_font
            if hdr == 'Name':
                cell.alignment = Alignment(horizontal='left', vertical='center')
                src_idx = row_idx - 2
                if 0 <= src_idx < len(hyperlinks) and hyperlinks[src_idx]:
                    try:
                        cell.hyperlink = hyperlinks[src_idx]
                        # リンクあり：青文字（背景は紫のまま）
                        cell.font = Font(color='0563C1', underline='single')
                    except Exception:
                        pass
            elif hdr in ['Maker price', 'OFF price', 'OFF %']:
                cell.alignment = Alignment(horizontal='right', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='center', vertical='center')

buffer.seek(0)

# Download button
st.download_button(
    label="翻訳済みファイルをダウンロード",
    data=buffer,
    file_name=f"translated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)