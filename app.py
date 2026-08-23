import base64
import hmac
import os
import io
import json
import mimetypes
import re
import uuid
import zipfile
import hashlib
from datetime import datetime
from pathlib import Path

import pandas as pd
import qrcode
import streamlit as st
from PIL import Image
from docx import Document
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage

try:
    import gspread
    from google.oauth2.service_account import Credentials
except Exception:
    gspread = None
    Credentials = None

st.set_page_config(page_title="文物典藏管理系統", page_icon="🏺", layout="wide")

SPREADSHEET_ID = "1krHgpHBrcSxRGiilZZ1yIkVGcKfcLDedfWJJqlixs-c"
SHEET_NAME = "文物資料"
IMAGE_SHEET = "圖片資料"

HEADERS = [
    'ID','藏品登錄編碼','財產編碼','中文名稱','族語名稱','英文名稱','單位','數量','年代','套組附件說明',
    '族別','社群亞群','部落社名','現在行政隸屬','家族名家名',
    '主材質','副材質','長cm','寬cm','高cm','厚cm','徑cm','淨重g','其他測量值',
    '顏色','形狀','紋飾','原件與否','型制特徵描述','保存狀況','藏品分級',
    '功能','使用方法及時機','可否展示','可否借出','教育推廣用品','後續處理及其他說明',
    '使用者','製作者','製作技術','風格特色與文化意義',
    '藏品來源','來源說明','登錄日期','登錄人','藏品歷史情況描述',
    '正面照片URL','反面照片URL','其他照片URL','是否公開','建立時間','更新時間'
]

TEXTAREAS = {
    '套組附件說明','型制特徵描述','功能','使用方法及時機','後續處理及其他說明',
    '風格特色與文化意義','來源說明','藏品歷史情況描述','其他照片URL','其他測量值'
}
CHECKBOXES = {'可否展示','可否借出','教育推廣用品','是否公開'}
IMAGE_FIELDS = ['正面照片URL','反面照片URL']

SECTIONS = [
    ('一、基本登錄資料', ['藏品登錄編碼','財產編碼','中文名稱','族語名稱','英文名稱','單位','數量','年代','套組附件說明']),
    ('二、族群與隸屬', ['族別','社群亞群','部落社名','現在行政隸屬','家族名家名']),
    ('三、材質與尺寸', ['主材質','副材質','長cm','寬cm','高cm','厚cm','徑cm','淨重g','其他測量值']),
    ('四、外觀、保存與分級', ['顏色','形狀','紋飾','原件與否','型制特徵描述','保存狀況','藏品分級']),
    ('五、功能與文化資料', ['功能','使用方法及時機','可否展示','可否借出','教育推廣用品','後續處理及其他說明','使用者','製作者','製作技術','風格特色與文化意義']),
    ('六、來源與入藏', ['藏品來源','來源說明','登錄日期','登錄人','藏品歷史情況描述']),
]

st.markdown("""
<style>
:root {
  --atayal-green:#1f5a46;
  --atayal-deep:#163d34;
  --atayal-red:#9b3e35;
  --atayal-gold:#c58c4a;
  --atayal-cream:#f7f1e6;
  --atayal-ink:#20362f;
}

/*
  背景採「泰雅織紋幾何意象」的抽象設計：菱形、交錯線、紅黑米色。
  不是複製特定部落、家族或祭儀專屬圖紋，避免把特定文化紋樣誤當裝飾素材。
*/
.stApp {
  background-color: var(--atayal-cream);
  background-image:
    linear-gradient(135deg, rgba(155,62,53,.055) 25%, transparent 25%),
    linear-gradient(225deg, rgba(31,90,70,.055) 25%, transparent 25%),
    linear-gradient(45deg, rgba(197,140,74,.05) 25%, transparent 25%),
    linear-gradient(315deg, rgba(22,61,52,.045) 25%, transparent 25%);
  background-position: 18px 0, 18px 0, 0 0, 0 0;
  background-size: 36px 36px;
}

/* 上方織帶感裝飾 */
.stApp::before {
  content:"";
  position:fixed;
  top:0; left:0; right:0;
  height:10px;
  z-index:999999;
  pointer-events:none;
  background:
    repeating-linear-gradient(90deg,
      var(--atayal-deep) 0 20px,
      var(--atayal-red) 20px 32px,
      var(--atayal-gold) 32px 40px,
      var(--atayal-cream) 40px 48px,
      var(--atayal-green) 48px 68px
    );
}

/* 兩側淡化的菱形織紋帶 */
.stApp::after {
  content:"";
  position:fixed;
  inset:10px 0 0 0;
  pointer-events:none;
  z-index:0;
  background:
    linear-gradient(135deg, transparent 42%, rgba(155,62,53,.08) 42% 50%, transparent 50%) left top/92px 92px repeat-y,
    linear-gradient(45deg, transparent 42%, rgba(31,90,70,.07) 42% 50%, transparent 50%) right top/92px 92px repeat-y;
  opacity:.6;
}

.block-container {
  max-width:1180px;
  padding-top:2rem;
  position:relative;
  z-index:1;
}

h1,h2,h3 { color:var(--atayal-ink); }

/* 主標題下方做一條簡化織帶 */
h1::after {
  content:"";
  display:block;
  width:190px;
  height:7px;
  margin-top:10px;
  border-radius:999px;
  background:linear-gradient(90deg, var(--atayal-red) 0 28%, var(--atayal-gold) 28% 42%, var(--atayal-deep) 42% 72%, var(--atayal-red) 72% 100%);
}

div[data-testid="stForm"],
div[data-testid="stVerticalBlockBorderWrapper"] {
  background:rgba(255,255,255,.94);
  border:1px solid #d6c9b8;
  border-radius:16px;
  box-shadow:0 8px 24px rgba(31,58,45,.06);
}

.stButton>button, .stFormSubmitButton>button {
  border-radius:10px;
}

.stButton>button[kind="primary"],
.stFormSubmitButton>button[kind="primary"] {
  background:var(--atayal-green);
}

.artifact-card {
  background:white;
  border:1px solid #d6c9b8;
  border-radius:14px;
  padding:18px;
  margin-bottom:12px;
}
.small-muted { color:#6c756f; font-size:.9rem; }

/* 泰雅織紋側帶：登入頁與後台都清楚可見 */
[data-testid="stAppViewContainer"]::before,
[data-testid="stAppViewContainer"]::after {
  content:""; position:fixed; top:10px; bottom:0; width:34px; z-index:0; opacity:.78; pointer-events:none;
  background:
    linear-gradient(45deg, transparent 35%, #9b3e35 35% 48%, transparent 48% 52%, #163d34 52% 65%, transparent 65%) 0 0/34px 34px,
    #ead9c2;
}
[data-testid="stAppViewContainer"]::before { left:0; }
[data-testid="stAppViewContainer"]::after { right:0; transform:scaleX(-1); }

/* 登入卡片 */
.login-wrap {
  max-width:520px;
  margin:5vh auto 0 auto;
  padding:18px 8px;
}
.login-badge {
  display:inline-block;
  padding:6px 12px;
  border-radius:999px;
  background:#efe2d3;
  color:var(--atayal-deep);
  font-weight:700;
  margin-bottom:8px;
}


/* ===== 可讀性優化：強制管理介面使用深色文字 ===== */
h1,h2,h3,h4,h5,h6,
[data-testid="stMarkdownContainer"] h1,
[data-testid="stMarkdownContainer"] h2,
[data-testid="stMarkdownContainer"] h3 {
  color:#173c33 !important;
  text-shadow:none !important;
}
[data-testid="stMarkdownContainer"] p,
[data-testid="stMarkdownContainer"] li,
[data-testid="stCaptionContainer"],
[data-testid="stWidgetLabel"] p,
.stRadio label p,
.stCheckbox label p {
  color:#2f3f39 !important;
}
div[data-testid="stVerticalBlockBorderWrapper"] [data-testid="stMarkdownContainer"] p,
div[data-testid="stVerticalBlockBorderWrapper"] [data-testid="stCaptionContainer"] {
  color:#3a4742 !important;
}
[data-baseweb="input"] > div,
[data-baseweb="textarea"] > div,
input, textarea {
  background:#fffdfa !important;
  color:#1f2f2a !important;
}
input::placeholder, textarea::placeholder {
  color:#7a817d !important;
  opacity:1 !important;
}
[data-testid="stRadio"] label,
[data-testid="stCheckbox"] label {
  color:#233a32 !important;
}
hr { border-color:#d5c7b5 !important; }
div[data-testid="stVerticalBlockBorderWrapper"] {
  background:rgba(255,253,249,.97) !important;
  border:1px solid #cdbda8 !important;
  box-shadow:0 5px 18px rgba(36,57,48,.08) !important;
}
.stButton > button,
.stDownloadButton > button,
.stFormSubmitButton > button {
  background:#173c33 !important;
  color:#ffffff !important;
  border:1px solid #173c33 !important;
  font-weight:700 !important;
}

/* Streamlit 會把按鈕文字包在 p/span 內，必須一起指定白字，
   否則全域 Markdown 深色字規則會蓋掉按鈕文字。 */
.stButton > button *,
.stDownloadButton > button *,
.stFormSubmitButton > button *,
.stButton > button p,
.stDownloadButton > button p,
.stFormSubmitButton > button p {
  color:#ffffff !important;
  fill:#ffffff !important;
  font-weight:700 !important;
  opacity:1 !important;
}

/* 停用按鈕仍保持可辨識，不要變成深底深字。 */
.stButton > button:disabled *,
.stDownloadButton > button:disabled *,
.stFormSubmitButton > button:disabled * {
  color:#dfe9e5 !important;
  opacity:.72 !important;
}
.stButton > button:hover,
.stDownloadButton > button:hover,
.stFormSubmitButton > button:hover {
  background:#245c4c !important;
  border-color:#245c4c !important;
}

/* v11：Streamlit DownloadButton 使用 data-testid，直接鎖定實際 DOM。 */
[data-testid="stDownloadButton"] button,
[data-testid="stDownloadButton"] button *,
[data-testid="stDownloadButton"] button p,
[data-testid="stDownloadButton"] button span,
[data-testid="stDownloadButton"] button div {
  color:#ffffff !important;
  -webkit-text-fill-color:#ffffff !important;
  fill:#ffffff !important;
  opacity:1 !important;
  font-weight:800 !important;
}
[data-testid="stDownloadButton"] button {
  background:#173c33 !important;
  border:1px solid #173c33 !important;
}
[data-testid="stDownloadButton"] button:hover {
  background:#245c4c !important;
  border-color:#245c4c !important;
}

</style>
""", unsafe_allow_html=True)


def now_str():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def truthy(v):
    return str(v).strip().lower() in {'true','1','yes','y','是','v','✓','✔'} or v is True


def get_secret(name, default=None):
    try:
        return st.secrets.get(name, default)
    except Exception:
        return default


class LocalStore:
    def __init__(self):
        self.root = Path('.local_data')
        self.root.mkdir(exist_ok=True)
        self.csv = self.root / 'artifacts.csv'
        self.imgdir = self.root / 'images'
        self.imgdir.mkdir(exist_ok=True)
        if not self.csv.exists():
            pd.DataFrame(columns=HEADERS).to_csv(self.csv, index=False, encoding='utf-8-sig')

    def list_items(self):
        df = pd.read_csv(self.csv, dtype=str).fillna('')
        return df.to_dict('records')

    def get_item(self, item_id):
        for x in self.list_items():
            if str(x.get('ID')) == str(item_id):
                return x
        return None

    def save_item(self, item):
        rows = self.list_items()
        idx = next((i for i,x in enumerate(rows) if str(x.get('ID')) == str(item['ID'])), None)
        if idx is None: rows.append(item)
        else: rows[idx] = item
        pd.DataFrame(rows, columns=HEADERS).to_csv(self.csv, index=False, encoding='utf-8-sig')

    def delete_item(self, item_id):
        rows = [x for x in self.list_items() if str(x.get('ID')) != str(item_id)]
        pd.DataFrame(rows, columns=HEADERS).to_csv(self.csv, index=False, encoding='utf-8-sig')
        for p in self.imgdir.glob(f'{item_id}_*'):
            try:
                p.unlink()
            except Exception:
                pass

    def save_image(self, artifact_id, role, data, mime):
        ext = mimetypes.guess_extension(mime) or '.jpg'
        p = self.imgdir / f'{artifact_id}_{role}{ext}'
        p.write_bytes(data)
        return f'localimg://{p.name}'

    def load_image(self, ref):
        if not ref or not str(ref).startswith('localimg://'): return None
        p = self.imgdir / str(ref).split('://',1)[1]
        return p.read_bytes() if p.exists() else None


class SheetsStore:
    def __init__(self):
        info = dict(st.secrets['gcp_service_account'])
        scopes = ['https://www.googleapis.com/auth/spreadsheets']
        creds = Credentials.from_service_account_info(info, scopes=scopes)
        gc = gspread.authorize(creds)
        sid = get_secret('SHEET_ID', SPREADSHEET_ID)
        self.book = gc.open_by_key(sid)
        self.ws = self._worksheet(SHEET_NAME, HEADERS)
        self.imgws = self._worksheet(IMAGE_SHEET, ['image_id','artifact_id','role','mime','part','data'])

    def _worksheet(self, name, headers):
        try:
            ws = self.book.worksheet(name)
        except gspread.WorksheetNotFound:
            ws = self.book.add_worksheet(title=name, rows=1000, cols=max(10,len(headers)))
        row1 = ws.row_values(1)
        if row1[:len(headers)] != headers:
            ws.update('A1', [headers])
        return ws

    def list_items(self):
        values = self.ws.get_all_values()
        if len(values) < 2: return []
        headers = values[0]
        out=[]
        for row in values[1:]:
            if not any(row): continue
            row = row + ['']*(len(headers)-len(row))
            out.append({h: row[i] if i < len(row) else '' for i,h in enumerate(headers)})
        return out

    def get_item(self, item_id):
        for x in self.list_items():
            if str(x.get('ID')) == str(item_id): return x
        return None

    def save_item(self, item):
        values = self.ws.get_all_values()
        rownum = None
        for i,row in enumerate(values[1:], start=2):
            if row and str(row[0]) == str(item['ID']):
                rownum=i; break
        row = [item.get(h,'') for h in HEADERS]
        if rownum:
            self.ws.update(f'A{rownum}', [row])
        else:
            self.ws.append_row(row, value_input_option='USER_ENTERED')

    def delete_item(self, item_id):
        # Delete artifact row.
        values = self.ws.get_all_values()
        rownum = None
        for i,row in enumerate(values[1:], start=2):
            if row and str(row[0]) == str(item_id):
                rownum = i
                break
        if rownum:
            self.ws.delete_rows(rownum)

        # Delete all image chunks for this artifact.
        vals = self.imgws.get_all_values()
        to_delete=[]
        for i,row in enumerate(vals[1:], start=2):
            if len(row) >= 2 and str(row[1]) == str(item_id):
                to_delete.append(i)
        for i in reversed(to_delete):
            self.imgws.delete_rows(i)
        try:
            self.load_image.clear()
        except Exception:
            pass

    def _delete_image_role(self, artifact_id, role):
        vals = self.imgws.get_all_values()
        to_delete=[]
        for i,row in enumerate(vals[1:], start=2):
            if len(row)>=3 and row[1]==artifact_id and row[2]==role:
                to_delete.append(i)
        for i in reversed(to_delete): self.imgws.delete_rows(i)

    def save_image(self, artifact_id, role, data, mime):
        self._delete_image_role(artifact_id, role)
        image_id = str(uuid.uuid4())
        encoded = base64.b64encode(data).decode('ascii')
        chunk_size = 45000
        rows=[]
        for part,start in enumerate(range(0,len(encoded),chunk_size)):
            rows.append([image_id, artifact_id, role, mime, str(part), encoded[start:start+chunk_size]])
        if rows:
            self.imgws.append_rows(rows, value_input_option='RAW')
        return f'sheetimg://{image_id}'

    @st.cache_data(ttl=300, show_spinner=False)
    def load_image(_self, ref):
        if not ref or not str(ref).startswith('sheetimg://'): return None
        image_id = str(ref).split('://',1)[1]
        vals = _self.imgws.get_all_values()
        parts=[]
        for row in vals[1:]:
            if len(row)>=6 and row[0]==image_id:
                try: idx=int(row[4])
                except: idx=0
                parts.append((idx,row[5]))
        if not parts: return None
        parts.sort(key=lambda x:x[0])
        return base64.b64decode(''.join(x[1] for x in parts))


@st.cache_resource(show_spinner=False)
def get_store():
    if gspread and Credentials and get_secret('gcp_service_account'):
        return SheetsStore(), 'Google Sheets 雲端模式'
    return LocalStore(), '本機測試模式'

store, store_mode = get_store()


def extract_docx_images(data):
    imgs=[]
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names=[n for n in z.namelist() if n.lower().startswith('word/media/') and re.search(r'\.(jpe?g|png|gif|webp|bmp|tiff?)$', n, re.I)]
        def key(n):
            m=re.search(r'(\d+)(?=\.[^.]+$)', n)
            return int(m.group(1)) if m else 999999
        for name in sorted(names,key=key):
            b=z.read(name)
            mime=mimetypes.guess_type(name)[0] or 'image/jpeg'
            imgs.append({'name':name,'bytes':b,'mime':mime})
    return imgs


def clean(s):
    return re.sub(r'\s+',' ',str(s or '')).strip()


def parse_docx(data):
    doc=Document(io.BytesIO(data))
    item={h:'' for h in HEADERS}
    tables=doc.tables
    if not tables: return item, extract_docx_images(data)
    t=tables[0]
    def cell(r,c):
        try: return clean(t.rows[r].cells[c].text)
        except: return ''
    # Template mapping for the existing museum Word form.
    item['藏品登錄編碼']=cell(0,1)
    item['中文名稱']=cell(1,1)
    item['單位']=cell(2,1)
    item['數量']=cell(2,5)
    item['年代']=cell(2,8)
    item['族別']=cell(3,11)
    item['部落社名']=cell(4,11)
    item['現在行政隸屬']=cell(6,11)
    item['主材質']=cell(8,1)
    # Sample layout: total length is a free-form measurement; width 14; thickness 5.5.
    item['其他測量值']=cell(9,3)
    item['寬cm']=cell(10,3)
    item['厚cm']=cell(12,3)
    item['顏色']=cell(9,12)
    item['形狀']=cell(10,12)
    item['原件與否']=cell(12,12)
    item['型制特徵描述']=cell(13,12)
    item['功能']=cell(19,3)
    item['使用者']=cell(21,3)
    item['使用方法及時機']=cell(22,8)
    item['製作者']=cell(23,3)
    item['製作技術']=cell(24,3)
    item['風格特色與文化意義']=cell(25,3)
    item['登錄日期']=cell(30,1)
    item['登錄人']=cell(30,9)
    item['藏品歷史情況描述']=cell(31,1)

    full='\n'.join(p.text for p in doc.paragraphs) + '\n' + '\n'.join(cell(r,c) for r in range(len(t.rows)) for c in range(len(t.rows[r].cells)))
    if '因比賽活動入館' in full:
        item['藏品來源']='其他'; item['來源說明']='因比賽活動入館。'
    item['是否公開']=False
    return item, extract_docx_images(data)


def image_ref_to_bytes(ref):
    return store.load_image(ref) if ref else None


def show_image_ref(ref, caption=None, width=None):
    b = image_ref_to_bytes(ref)
    if not b:
        return
    # Streamlit 新版不接受 width=None。沒有指定寬度時直接省略 width 參數。
    if width is None:
        st.image(b, caption=caption, use_container_width=True)
    else:
        st.image(b, caption=caption, width=int(width))


def public_page(item):
    st.title(item.get('中文名稱') or '文物資料')
    st.caption(f"藏品登錄編碼：{item.get('藏品登錄編碼','')}")

    c1,c2=st.columns([1,1.35])
    with c1:
        show_image_ref(item.get('正面照片URL'), '正面照片')
        if item.get('反面照片URL'):
            show_image_ref(item.get('反面照片URL'), '反面照片')
    with c2:
        st.subheader('文物清單資訊')
        basic_fields = [
            '藏品登錄編碼','財產編碼','中文名稱','族語名稱','英文名稱','單位','數量','年代',
            '族別','社群亞群','部落社名','現在行政隸屬','家族名家名',
            '主材質','副材質','長cm','寬cm','高cm','厚cm','徑cm','淨重g','顏色','形狀','紋飾',
            '原件與否','保存狀況','藏品分級','使用者','製作者','製作技術',
            '藏品來源','登錄日期','登錄人'
        ]
        for label in basic_fields:
            v=item.get(label,'')
            if v not in ('', None, False):
                st.markdown(f"**{label}：** {v}")

    detail_sections = [
        ('套組附件說明','套組附件說明'),
        ('型制特徵','型制特徵描述'),
        ('功能','功能'),
        ('使用方法及時機','使用方法及時機'),
        ('後續處理及其他說明','後續處理及其他說明'),
        ('風格特色與文化意義','風格特色與文化意義'),
        ('來源說明','來源說明'),
        ('藏品歷史','藏品歷史情況描述'),
    ]
    for title,key in detail_sections:
        if item.get(key):
            st.subheader(title)
            st.write(item[key])

    st.caption('此頁由文物典藏管理系統 QR Code 開啟。')


def make_qr(url):
    q=qrcode.QRCode(version=None, box_size=8, border=2)
    q.add_data(url); q.make(fit=True)
    img=q.make_image(fill_color='black', back_color='white')
    bio=io.BytesIO(); img.save(bio, format='PNG'); return bio.getvalue()


def build_excel_export(rows):
    """匯出目前清單為 Excel，包含完整欄位、公開網址與實際 QR Code 圖片。"""
    export_rows = rows or []
    df = pd.DataFrame(export_rows)
    for h in HEADERS:
        if h not in df.columns:
            df[h] = ''
    df = df[HEADERS].copy()

    for col in ['可否展示','可否借出','教育推廣用品','是否公開']:
        if col in df.columns:
            df[col] = df[col].apply(lambda v: '是' if truthy(v) else '否' if str(v).strip() else '')

    # Excel 額外加入可點的公開網址與 QR Code 欄。
    public_urls = []
    for _, row in df.iterrows():
        item_id = str(row.get('ID', '') or '').strip()
        public_urls.append(artifact_public_url(item_id) if item_id else '')
    df['公開網址'] = public_urls
    df['QR Code'] = ''

    bio = io.BytesIO()
    qr_streams = []  # 保存到 workbook 寫完，避免 BytesIO 太早被回收

    with pd.ExcelWriter(bio, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='文物清單')
        ws = writer.book['文物清單']
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions

        header_fill = PatternFill('solid', fgColor='1F5A46')
        header_font = Font(color='FFFFFF', bold=True)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')

        # 一般欄位寬度與換行。
        for col_idx, col_name in enumerate(df.columns, start=1):
            letter = get_column_letter(col_idx)
            if col_name == 'QR Code':
                ws.column_dimensions[letter].width = 18
                continue
            if col_name == '公開網址':
                ws.column_dimensions[letter].width = 55
            else:
                values = [str(col_name)] + [str(v or '') for v in df[col_name].tolist()]
                width = min(max(max((len(v) for v in values), default=8) + 2, 10), 38)
                ws.column_dimensions[letter].width = width
            for cell in ws[letter]:
                if cell.row > 1:
                    cell.alignment = Alignment(vertical='top', wrap_text=True)

        # 公開網址設為可點擊超連結。
        url_col = df.columns.get_loc('公開網址') + 1
        qr_col = df.columns.get_loc('QR Code') + 1
        for row_idx, url in enumerate(public_urls, start=2):
            if not url:
                continue
            url_cell = ws.cell(row=row_idx, column=url_col)
            url_cell.hyperlink = url
            url_cell.style = 'Hyperlink'

            qr_bytes = make_qr(url)
            stream = io.BytesIO(qr_bytes)
            qr_streams.append(stream)
            img = XLImage(stream)
            img.width = 96
            img.height = 96
            anchor = f'{get_column_letter(qr_col)}{row_idx}'
            ws.add_image(img, anchor)
            ws.row_dimensions[row_idx].height = 78
            ws.cell(row=row_idx, column=qr_col).alignment = Alignment(horizontal='center', vertical='center')

    bio.seek(0)
    return bio.getvalue()


def public_base_url():
    base = str(get_secret('PUBLIC_BASE_URL', '') or '').strip().rstrip('/')
    if not base:
        # 正式部署網址。Secrets 有設定 PUBLIC_BASE_URL 時仍會優先使用 Secrets。
        base = 'https://artifact-museum-system-a2kgj5xjdnekmtuqpph5wn.streamlit.app'
    return base


def artifact_public_url(item_id):
    return f"{public_base_url()}/?id={item_id}"

# Public QR route
item_id = st.query_params.get('id')
if item_id:
    item=store.get_item(item_id)
    if item and truthy(item.get('是否公開')):
        public_page(item)
    else:
        st.error('找不到此文物，或此文物目前未公開。')
    st.stop()

def credential_override_path():
    return Path('.local_data') / 'admin_credentials.json'


def hash_password(password, salt=None):
    salt = salt or os.urandom(16).hex()
    digest = hashlib.pbkdf2_hmac('sha256', str(password).encode('utf-8'), bytes.fromhex(salt), 200000).hex()
    return salt, digest


def _sheet_load_credential_override():
    """雲端模式把修改後帳密存到同一份 Google 試算表，Streamlit 重啟後仍保留。"""
    if not isinstance(store, SheetsStore):
        return None
    try:
        ws = store._worksheet('系統設定', ['key','value'])
        vals = ws.get_all_values()
        data = {r[0]: r[1] for r in vals[1:] if len(r) >= 2 and r[0]}
        raw = data.get('admin_credentials', '')
        return json.loads(raw) if raw else None
    except Exception:
        return None


def _sheet_save_credential_override(payload):
    if not isinstance(store, SheetsStore):
        return False
    try:
        ws = store._worksheet('系統設定', ['key','value'])
        vals = ws.get_all_values()
        rownum = None
        for i, row in enumerate(vals[1:], start=2):
            if row and row[0] == 'admin_credentials':
                rownum = i; break
        raw = json.dumps(payload, ensure_ascii=False)
        if rownum:
            ws.update(f'A{rownum}:B{rownum}', [['admin_credentials', raw]])
        else:
            ws.append_row(['admin_credentials', raw], value_input_option='RAW')
        return True
    except Exception:
        return False


def load_credential_override():
    cloud = _sheet_load_credential_override()
    if cloud:
        return cloud
    path = credential_override_path()
    if not path.exists():
        return None
    try:
        return json.loads(path.read_text(encoding='utf-8'))
    except Exception:
        return None


def save_credential_override(username, password):
    salt, digest = hash_password(password)
    payload = {
        'username': str(username).strip(),
        'salt': salt,
        'password_hash': digest,
        'updated_at': now_str(),
    }
    if _sheet_save_credential_override(payload):
        return
    path = credential_override_path()
    path.parent.mkdir(exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')


def admin_credentials():
    # 系統第一次使用的固定預設帳密。
    return 'admin', 'a12345678'


def check_login(username, password):
    override = load_credential_override()
    if override:
        user_ok = hmac.compare_digest(str(username), str(override.get('username', '')))
        try:
            _, digest = hash_password(password, override.get('salt'))
            pw_ok = hmac.compare_digest(digest, str(override.get('password_hash', '')))
        except Exception:
            pw_ok = False
        return user_ok and pw_ok
    expected_user, expected_password = admin_credentials()
    return hmac.compare_digest(str(username), expected_user) and hmac.compare_digest(str(password), expected_password)


def current_admin_username():
    override = load_credential_override()
    if override:
        return str(override.get('username', ''))
    return admin_credentials()[0]

def require_admin_login():
    if 'admin_ok' not in st.session_state:
        st.session_state.admin_ok = False
    if 'admin_user' not in st.session_state:
        st.session_state.admin_user = ''

    if st.session_state.admin_ok:
        return True

    st.markdown('<div class="login-wrap"><span class="login-badge">◆ ATAYAL COLLECTION ◆</span></div>', unsafe_allow_html=True)
    st.title('🏺 文物典藏管理系統')
    st.markdown('### 🔐 管理員登入')
    st.caption('請先登入才能查看、新增、編輯或刪除文物。QR 公開頁不受此登入限制。')

    with st.form('login', clear_on_submit=False):
        user = st.text_input('帳號', autocomplete='username')
        pw = st.text_input('密碼', type='password', autocomplete='current-password')
        login = st.form_submit_button('登入', type='primary', use_container_width=True)
        if login:
            if check_login(user, pw):
                st.session_state.admin_ok = True
                st.session_state.admin_user = user
                st.rerun()
            else:
                st.error('帳號或密碼錯誤。')
    st.stop()


require_admin_login()

st.title('🏺 文物典藏管理系統')
head_left, head_right = st.columns([5,1])
with head_left:
    st.caption(f'目前資料模式：{store_mode}｜登入帳號：{st.session_state.get("admin_user", "")}')
with head_right:
    if st.button('登出', use_container_width=True):
        st.session_state.admin_ok = False
        st.session_state.admin_user = ''
        st.rerun()

with st.expander('🔐 更改管理員帳號／密碼'):
    st.caption('修改後，下次登入請使用新的帳號與密碼。')
    with st.form('change_admin_credentials', clear_on_submit=True):
        old_password = st.text_input('目前密碼', type='password', autocomplete='current-password')
        new_username = st.text_input('新帳號', value=current_admin_username())
        new_password = st.text_input('新密碼', type='password', autocomplete='new-password')
        new_password2 = st.text_input('再次輸入新密碼', type='password', autocomplete='new-password')
        change = st.form_submit_button('儲存新帳密', type='primary')
        if change:
            if not check_login(st.session_state.get('admin_user', ''), old_password):
                st.error('目前密碼不正確。')
            elif not new_username.strip():
                st.error('新帳號不能空白。')
            elif len(new_password) < 8:
                st.error('新密碼至少需要 8 個字元。')
            elif new_password != new_password2:
                st.error('兩次輸入的新密碼不一致。')
            else:
                save_credential_override(new_username, new_password)
                st.session_state.admin_user = new_username.strip()
                st.success('帳號密碼已更新。下次登入請使用新帳密。')

page=st.radio('功能', ['文物清單','新增／匯入文物'], horizontal=True, label_visibility='collapsed')

if page=='文物清單':
    rows=store.list_items()
    q=st.text_input('搜尋', placeholder='搜尋編碼、名稱、年代、族別、部落…')
    if q:
        qq=q.lower(); rows=[x for x in rows if qq in ' '.join(str(v) for v in x.values()).lower()]

    export_col, count_col = st.columns([1.3, 4.7])
    with export_col:
        excel_bytes = build_excel_export(rows)
        st.download_button(
            '📊 匯出 Excel',
            data=excel_bytes,
            file_name=f"文物清單_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            use_container_width=True,
            disabled=(len(rows) == 0),
            help='匯出目前搜尋／篩選後的文物清單'
        )
    with count_col:
        st.caption(f'目前顯示 {len(rows)} 筆文物。Excel 會匯出目前搜尋結果的完整欄位。')

    if not rows:
        st.info('目前沒有文物資料。')

    for x in rows:
        item_id=str(x.get('ID',''))
        with st.container(border=True):
            photo_col, info_col, qr_col, action_col = st.columns([1.2, 4.3, 1.6, 1.5])

            with photo_col:
                front_ref=x.get('正面照片URL','')
                back_ref=x.get('反面照片URL','')
                front_bytes=image_ref_to_bytes(front_ref)
                back_bytes=image_ref_to_bytes(back_ref)
                if front_bytes:
                    st.image(front_bytes, caption='正面', width=150)
                elif back_bytes:
                    st.image(back_bytes, caption='反面', width=150)
                else:
                    st.caption('尚無照片')

            with info_col:
                st.markdown(f"### {x.get('中文名稱','未命名文物')}")
                c1,c2,c3=st.columns(3)
                c1.caption('藏品登錄編碼'); c1.write(x.get('藏品登錄編碼',''))
                c2.caption('年代'); c2.write(x.get('年代',''))
                c3.caption('族別'); c3.write(x.get('族別',''))
                if x.get('部落社名'):
                    st.caption(f"部落：{x.get('部落社名','')}")
                photo_count=int(bool(front_ref))+int(bool(back_ref))
                st.caption(f"照片：{photo_count} 張｜更新：{x.get('更新時間','')}")

            with qr_col:
                qr_url = artifact_public_url(item_id)
                qr_bytes = make_qr(qr_url)
                st.image(qr_bytes, caption='QR Code', width=125)
                st.download_button(
                    '⬇️ 下載 QR',
                    data=qr_bytes,
                    file_name=f"QR_{x.get('藏品登錄編碼','') or item_id}.png",
                    mime='image/png',
                    key=f"download_qr_{item_id}",
                    use_container_width=True,
                )
                if truthy(x.get('是否公開')):
                    st.caption('✅ 掃描可公開查看')
                else:
                    st.caption('⚠️ 尚未公開，掃描會顯示未公開')

            with action_col:
                if st.button('✏️ 編輯', key=f"edit_{item_id}", use_container_width=True):
                    st.session_state.edit_item=x
                    st.session_state.imported_images=[]
                    st.session_state.force_form=True
                    st.session_state.delete_confirm_id=None
                    st.rerun()

                if st.button('🗑️ 刪除', key=f"delete_{item_id}", use_container_width=True):
                    st.session_state.delete_confirm_id=item_id
                    st.rerun()

            if st.session_state.get('delete_confirm_id') == item_id:
                st.warning(f"確定要刪除「{x.get('中文名稱','')}」嗎？這會連同已儲存的照片一起刪除。")
                yes,no=st.columns(2)
                if yes.button('確認刪除', key=f'confirm_delete_{item_id}', type='primary', use_container_width=True):
                    store.delete_item(item_id)
                    if st.session_state.get('edit_item',{}).get('ID') == item_id:
                        st.session_state.edit_item=None
                        st.session_state.form_values={}
                    st.session_state.delete_confirm_id=None
                    st.success('已刪除文物。')
                    st.rerun()
                if no.button('取消', key=f'cancel_delete_{item_id}', use_container_width=True):
                    st.session_state.delete_confirm_id=None
                    st.rerun()

    if st.session_state.get('force_form'):
        page='新增／匯入文物'

if page=='新增／匯入文物' or st.session_state.get('force_form'):
    current=st.session_state.get('edit_item') or {h:'' for h in HEADERS}
    if 'form_values' not in st.session_state or st.session_state.get('form_item_id')!=current.get('ID'):
        st.session_state.form_values=dict(current)
        st.session_state.form_item_id=current.get('ID')
        st.session_state.imported_images=[]

    st.subheader('新增／編輯文物')
    uploaded=st.file_uploader('📄 拖入既有 Word 文物登錄表（.docx）', type=['docx'])
    if uploaded is not None:
        sig=(uploaded.name, uploaded.size)
        if st.session_state.get('last_docx_sig')!=sig:
            with st.spinner('正在解析 Word 與照片…'):
                parsed, imgs=parse_docx(uploaded.getvalue())
            updates={k:v for k,v in parsed.items() if v not in ('',None)}
            st.session_state.form_values.update(updates)

            # 重要：Streamlit 的 widget key 會保留舊值。
            # 只更新 form_values 不會讓已建立過的文字框重新顯示匯入資料，
            # 所以 Word 匯入後要同步更新各欄位的 session_state。
            for k,v in updates.items():
                if k == '是否公開':
                    st.session_state['pub']=truthy(v)
                elif k in CHECKBOXES:
                    st.session_state[f'fld_{k}']=truthy(v)
                elif k not in IMAGE_FIELDS:
                    st.session_state[f'fld_{k}']=str(v or '')

            st.session_state.imported_images=imgs
            st.session_state.last_docx_sig=sig
            st.success(f"已讀取 Word，找到 {len(imgs)} 張內嵌照片。")
            if imgs:
                cols=st.columns(min(3,len(imgs)))
                for i,img in enumerate(imgs):
                    with cols[i % len(cols)]: st.image(img['bytes'], caption=img['name'])
            st.rerun()

    vals=st.session_state.form_values
    imported=st.session_state.get('imported_images',[])
    if imported:
        st.info(f"目前暫存 {len(imported)} 張 Word 照片，按「儲存文物」時會一併存入資料庫。")
        cc=st.columns(min(3,len(imported)))
        for i,img in enumerate(imported):
            with cc[i%len(cc)]: st.image(img['bytes'], caption=('正面' if i==0 else '反面' if i==1 else f'其他 {i-1}'))

    with st.form('artifact_form'):
        for title,fields in SECTIONS:
            st.markdown(f'### {title}')
            for j in range(0,len(fields),2):
                cols=st.columns(2)
                for k,f in enumerate(fields[j:j+2]):
                    with cols[k]:
                        if f in CHECKBOXES:
                            vals[f]=st.checkbox(f, value=truthy(vals.get(f,'')), key=f'fld_{f}')
                        elif f in TEXTAREAS:
                            vals[f]=st.text_area(f, value=str(vals.get(f,'') or ''), key=f'fld_{f}')
                        else:
                            vals[f]=st.text_input(f, value=str(vals.get(f,'') or ''), key=f'fld_{f}')
        st.markdown('### 七、藏品照片')
        # Editing an existing artifact: show the photos already stored in the database.
        existing_front=image_ref_to_bytes(vals.get('正面照片URL',''))
        existing_back=image_ref_to_bytes(vals.get('反面照片URL',''))
        if existing_front or existing_back:
            pc1,pc2=st.columns(2)
            if existing_front:
                with pc1: st.image(existing_front, caption='目前正面照片', width=280)
            if existing_back:
                with pc2: st.image(existing_back, caption='目前反面照片', width=280)
        front=st.file_uploader('正面照片（可覆蓋 Word 自動抓取／既有照片）', type=['jpg','jpeg','png','webp'], key='front_upload')
        back=st.file_uploader('反面照片（可覆蓋 Word 自動抓取／既有照片）', type=['jpg','jpeg','png','webp'], key='back_upload')
        vals['是否公開']=st.checkbox('是否公開', value=truthy(vals.get('是否公開',False)), key='pub')
        submitted=st.form_submit_button('💾 儲存文物', type='primary')

    if submitted:
        if st.session_state.get('saving_artifact'):
            st.warning('正在儲存，請勿重複點擊。')
        elif not vals.get('藏品登錄編碼') or not vals.get('中文名稱'):
            st.error('請至少填寫「藏品登錄編碼」與「中文名稱」。')
        else:
            st.session_state.saving_artifact=True
            try:
                item=dict(vals)
                item['ID']=item.get('ID') or str(uuid.uuid4())

                # Prevent accidental duplicate creation by registration code.
                code=str(item.get('藏品登錄編碼','')).strip()
                duplicate=next((x for x in store.list_items()
                                if str(x.get('藏品登錄編碼','')).strip()==code
                                and str(x.get('ID',''))!=str(item['ID'])), None)
                if duplicate:
                    st.error(f"藏品登錄編碼「{code}」已存在：{duplicate.get('中文名稱','')}。已阻止重複新增。")
                else:
                    item['建立時間']=item.get('建立時間') or now_str()
                    item['更新時間']=now_str()

                    # Manual photo uploads override imported photos. If neither is supplied,
                    # existing stored image references remain untouched during editing.
                    front_data=None; back_data=None
                    if front:
                        front_data=(front.getvalue(), front.type or 'image/jpeg')
                    elif len(imported)>0:
                        front_data=(imported[0]['bytes'], imported[0]['mime'])
                    if back:
                        back_data=(back.getvalue(), back.type or 'image/jpeg')
                    elif len(imported)>1:
                        back_data=(imported[1]['bytes'], imported[1]['mime'])

                    if front_data:
                        item['正面照片URL']=store.save_image(item['ID'],'front',front_data[0],front_data[1])
                    if back_data:
                        item['反面照片URL']=store.save_image(item['ID'],'back',back_data[0],back_data[1])

                    store.save_item(item)
                    try:
                        if hasattr(store, 'load_image') and hasattr(store.load_image, 'clear'):
                            store.load_image.clear()
                    except Exception:
                        pass

                    st.success('已儲存文物與照片。')
                    url=artifact_public_url(item['ID'])
                    st.markdown(f'**公開網址：** `{url}`')
                    st.image(make_qr(url), width=220)
                    st.session_state.edit_item=item
                    st.session_state.form_values=item
                    st.session_state.form_item_id=item['ID']
                    st.session_state.imported_images=[]
                    st.session_state.last_docx_sig=None
            finally:
                st.session_state.saving_artifact=False

