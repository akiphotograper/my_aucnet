"""
app.py — PDF to Excel Xe Thường
"""

import io
import os
import re
import tempfile
from datetime import datetime

import fitz
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image
import pandas as pd

st.set_page_config(
    page_title="PDF → Excel",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ─── OCR ─────────────────────────────────────────────────
@st.cache_resource(show_spinner="Đang khởi động OCR...")
def get_ocr():
    try:
        from paddleocr import PaddleOCR
        return PaddleOCR(lang="japan")
    except Exception:
        return None

def ocr_text(ocr, path: str) -> str:
    if not ocr: return ""
    try:
        r = ocr.predict(path) if hasattr(ocr, "predict") else ocr.ocr(path)
        if not r: return ""
        r = list(r) if hasattr(r, "__next__") else r
        item = r[0]
        if isinstance(item, dict): return " ".join(str(t) for t in item.get("rec_texts", []))
        if isinstance(item, list): return " ".join(str(b[1][0]) for b in item if len(b) > 1)
    except Exception:
        pass
    return ""

def parse_auction_no(text: str) -> str:
    if not text: return ""
    cleaned = re.sub(r"\[.*?\]", "", text)
    cleaned = re.sub(r"[初出品車歴歴自家用]", "", cleaned)
    matches = re.findall(r"\d{4,6}", cleaned)
    if not matches:
        m = re.search(r"\d{3,6}", text)
        return m.group() if m else text.strip()
    five_digit = [m for m in matches if len(m) == 5]
    if five_digit: return five_digit[0]
    return matches[0]

FORM_REGION     = (0.03, 0.10, 0.56, 0.95)
AUCTION_NO_CROP = (0.28, 0.05, 0.45, 0.12)
ALL_FIELDS = ["所度登録月", "内装評価点", "ドア", "定員", "事故現状車"]

def get_page_count(pdf_bytes: bytes) -> int:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    n = len(doc); doc.close(); return n

@st.cache_data(show_spinner=False, max_entries=50)
def render_page(pdf_bytes: bytes, page_num: int, dpi: int = 150) -> bytes:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page = doc.load_page(page_num)
    mat = fitz.Matrix(dpi/72.0, dpi/72.0)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    doc.close()
    buf = io.BytesIO()
    img.save(buf, format="JPEG")
    return buf.getvalue()

def extract_ano(pdf_bytes: bytes, page_num: int) -> str:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page = doc.load_page(page_num)
    pw, ph = page.rect.width, page.rect.height
    x1, y1 = AUCTION_NO_CROP[0]*pw, AUCTION_NO_CROP[1]*ph
    x2, y2 = AUCTION_NO_CROP[2]*pw, AUCTION_NO_CROP[3]*ph
    text = page.get_text("text", clip=fitz.Rect(x1, y1, x2, y2)).strip()
    doc.close()
    result = parse_auction_no(text)
    if not result:
        try:
            ocr = get_ocr()
            if ocr:
                doc2 = fitz.open(stream=pdf_bytes, filetype="pdf")
                p2 = doc2.load_page(page_num)
                pix = p2.get_pixmap(matrix=fitz.Matrix(200/72.0, 200/72.0), alpha=False)
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                doc2.close()
                iw, ih = img.size
                crop = img.crop((int(AUCTION_NO_CROP[0]*iw), int(AUCTION_NO_CROP[1]*ih),
                                 int(AUCTION_NO_CROP[2]*iw), int(AUCTION_NO_CROP[3]*ih)))
                with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
                    crop.save(tmp.name); raw = ocr_text(ocr, tmp.name)
                os.unlink(tmp.name)
                result = parse_auction_no(raw)
        except Exception:
            pass
    return result

def init():
    for k, v in {"pdf_file": None, "cur_page": 0, "records": {}, "ano_cache": {}, "mode": "Xe Thường"}.items():
        if k not in st.session_state: st.session_state[k] = v
init()

def get_rec(pg):
    if pg not in st.session_state["records"]:
        st.session_state["records"][pg] = {f: "" for f in ["出品番号"] + ALL_FIELDS}
    return st.session_state["records"][pg]

def get_ano(pg):
    if pg not in st.session_state["ano_cache"]:
        no = extract_ano(st.session_state["pdf_file"]["bytes"], pg)
        st.session_state["ano_cache"][pg] = no
        rec = get_rec(pg)
        if not rec["出品番号"]: rec["出品番号"] = no
    return st.session_state["ano_cache"][pg]

def go_next():
    pg = st.session_state["cur_page"]
    total = st.session_state["pdf_file"]["pages"] if st.session_state["pdf_file"] else 0
    if pg < total - 1: st.session_state["cur_page"] = pg + 1

def go_back():
    pg = st.session_state["cur_page"]
    if pg > 0: st.session_state["cur_page"] = pg - 1

def export_excel() -> bytes:
    rows = []
    is_thuong = st.session_state["mode"] == "Xe Thường"
    fields = ["所度登録月", "内装評価点", "ドア", "定員"] if is_thuong else ["事故現状車"]
    sheet_name = "XeThường" if is_thuong else "XeLỗi"
    cols = ["出品番号"] + fields
    
    if st.session_state["pdf_file"]:
        for pg in range(st.session_state["pdf_file"]["pages"]):
            r = st.session_state["records"].get(pg, {})
            rows.append({c: r.get(c, "") for c in cols})
            
    df = pd.DataFrame(rows, columns=cols)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet_name)
    return buf.getvalue()

# ─── Custom CSS Layout ──────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&display=swap');

/* Global Reset */
html, body {
    margin: 0; padding: 0; height: 100vh; overflow: hidden !important;
    font-family: 'Inter', sans-serif !important;
    background: #0f172a !important; /* slate-900 */
    color: #f8fafc !important;
}
[data-testid="stAppViewContainer"] {
    background: #0f172a !important;
}
#MainMenu, footer, header { display: none !important; }

/* 1. Flexbox Foundation */
.block-container {
    max-width: 100vw !important;
    height: 100vh !important;
    padding: 1rem 2rem 0 2rem !important;
    display: flex !important;
    flex-direction: column !important;
    overflow: hidden !important;
}

/* Propagate Flexbox down to Streamlit's inner wrappers */
.block-container > div,
.block-container > div > div[data-testid="stVerticalBlock"] {
    display: flex !important;
    flex-direction: column !important;
    flex: 1 1 0px !important;
    min-height: 0 !important;
    height: 100% !important;
    gap: 0 !important;
}

/* 2. Container Behaviors */
/* Header & Form get their natural height */
div.element-container:has(div[data-testid="stHorizontalBlock"]),
div.element-container:has([data-testid="stForm"]) {
    flex: none !important;
}

/* Image Wrapper stretches to fill remaining height */
div.element-container:has([data-testid="stImage"]) {
    flex: 1 1 0px !important;
    min-height: 0 !important;
    display: flex !important;
    flex-direction: column !important;
    justify-content: center !important;
    padding: 10px 0 !important;
    overflow: hidden !important;
}
[data-testid="stImage"] {
    height: 100% !important;
    width: 100% !important;
    max-height: 100% !important;
    max-width: 100% !important;
    min-height: 0 !important;
    min-width: 0 !important;
    display: flex !important;
    justify-content: center !important;
    align-items: center !important;
    overflow: hidden !important;
}
[data-testid="stImage"] div {
    height: 100% !important;
    width: 100% !important;
    max-height: 100% !important;
    max-width: 100% !important;
    min-height: 0 !important;
    min-width: 0 !important;
    display: flex !important;
    justify-content: center !important;
    align-items: center !important;
}
[data-testid="stImage"] img {
    height: auto !important;
    width: auto !important;
    max-height: 100% !important;
    max-width: 100% !important;
    object-fit: contain !important;
    border-radius: 4px !important;
}

/* Form Wrapper pushed to bottom */
div.element-container:has([data-testid="stForm"]) {
    margin-top: auto !important; /* Push to bottom */
}
div[data-testid="stForm"] {
    background: #1e293b !important; /* slate-800 */
    padding: 1.2rem 2rem !important;
    border-top: 1px solid #334155 !important;
    border-right: none !important; border-left: none !important; border-bottom: none !important;
    margin: 0 -2rem !important; /* Pull out to edges of screen */
}

/* Form Labels */
div[data-testid="stForm"] label,
div[data-testid="stForm"] label * {
    color: #cbd5e1 !important; /* slate-300 */
    font-size: 14px !important;
    font-weight: 600 !important;
    text-align: center !important;
}

/* Radio text colors */
div[data-testid="stRadio"] label,
div[data-testid="stRadio"] p {
    color: white !important;
}

/* File Uploader text colors */
div[data-testid="stFileUploader"] label,
div[data-testid="stFileUploader"] p,
div[data-testid="stFileUploader"] small {
    color: #0f172a !important; /* dark slate/black */
}
div[data-testid="stFileUploader"] button {
    color: #0f172a !important;
    background: #f8fafc !important;
    border: 1px solid #cbd5e1 !important;
    transition: all 0.2s !important;
}
div[data-testid="stFileUploader"] button:hover {
    background: #e2e8f0 !important;
    border-color: #94a3b8 !important;
    color: #0f172a !important;
}

/* General Secondary Buttons (Excel, Back, Delete, Up/Down) */
button[kind="secondary"] {
    transition: all 0.2s !important;
}
button[kind="secondary"]:hover {
    background: rgba(255, 255, 255, 0.1) !important;
    border-color: rgba(255, 255, 255, 0.4) !important;
    color: white !important;
}

div[data-testid="stForm"] div[data-testid="stTextInput"] {
    display: flex; flex-direction: column; align-items: center; gap: 4px;
}

/* Form Input Boxes */
div[data-testid="stForm"] div[data-baseweb="input"] {
    background-color: #f8fafc !important; /* slate-50 */
    border-radius: 6px !important;
    border: 2px solid #94a3b8 !important; /* slate-400 */
}
div[data-testid="stForm"] div[data-baseweb="input"]:focus-within {
    border-color: #3b82f6 !important; /* blue-500 */
}
div[data-testid="stForm"] input {
    color: #0f172a !important; /* slate-900 */
    font-weight: 700 !important;
    font-size: 20px !important;
    text-align: center !important;
    padding: 10px !important;
}

/* Form Submit Button */
div[data-testid="stForm"] .stFormSubmitButton {
    display: flex; flex-direction: column; justify-content: flex-end; height: 100%; padding-bottom: 2px;
}
div[data-testid="stForm"] .stFormSubmitButton button {
    background: #3b82f6 !important; /* blue-500 */
    color: white !important;
    border: none !important;
    width: 100% !important;
    height: 42px !important;
    font-size: 15px !important;
    font-weight: bold !important;
    border-radius: 6px !important;
    transition: all 0.2s;
}
div[data-testid="stForm"] .stFormSubmitButton button:hover {
    background: #2563eb !important; /* blue-600 */
}

/* Hide empty Streamlit wrappers */
div[data-testid="stMarkdownContainer"]:empty { display: none !important; }
div.element-container:has(> div[data-testid="stMarkdownContainer"]:empty) { display: none !important; }

/* Ensure progress bar is visible */
[data-testid="stProgress"] > div > div { background-color: rgba(255,255,255,0.2); height: 6px; }
[data-testid="stProgress"] > div > div > div { background-color: #3b82f6; }

/* Toast Notification Customization */
div[data-testid="stToast"] {
    border: 2px solid #ef4444 !important; /* Red-500 */
    border-radius: 8px !important;
}

/* Modal/Dialog Customization */
div[data-testid="stDialog"],
div[data-testid="stModal"] > div[role="dialog"] {
    margin-top: 56px !important;
}
</style>
""", unsafe_allow_html=True)

if not st.session_state["pdf_file"]:
    st.markdown("""
    <div style="display:flex;flex-direction:column;align-items:center;justify-content:center;
                gap:1.4rem;text-align:center;padding:2rem;color:white; margin-top:10vh;">
      <div style="font-size:4rem;line-height:1;">📋</div>
      <div style="font-size:1.8rem;font-weight:700;">PDF → Excel</div>
      <div style="color:rgba(255,255,255,0.8);font-size:0.95rem;max-width:450px;line-height:1.85;">
        Chọn chế độ và tải file PDF lên để bắt đầu.<br>
      </div>
    </div>
    """, unsafe_allow_html=True)
    st.radio("Chế độ", ["Xe Thường", "Xe Lỗi"], key="mode", horizontal=True)
    uploaded = st.file_uploader("Thêm file PDF", type=["pdf"], accept_multiple_files=False)
    if uploaded:
        raw_bytes = uploaded.read()
        st.session_state["pdf_file"] = {"name": uploaded.name, "bytes": raw_bytes, "pages": get_page_count(raw_bytes)}
        st.session_state["records"] = {}
        st.session_state["ano_cache"] = {}
        st.session_state["cur_page"] = 0
        st.rerun()
    st.stop()

# ─── Data Prep ──────────────────────────────────────────
info = st.session_state["pdf_file"]
total_pages = info["pages"]
pg = min(st.session_state["cur_page"], total_pages - 1)
st.session_state["cur_page"] = pg

if st.session_state.pop("show_toast", False):
    st.toast("🎉 Đã hoàn thành trang cuối cùng! Bạn có thể tải file Excel về máy.", icon="✅")

rec = get_rec(pg)
ano = get_ano(pg)
if not rec["出品番号"] and ano: rec["出品番号"] = ano

is_last = (pg >= total_pages - 1)
can_back = (pg > 0)
done_all  = sum(1 for k in st.session_state["records"] if st.session_state["records"][k].get("定員" if st.session_state["mode"] == "Xe Thường" else "事故現状車", ""))

@st.dialog("⚠️ CẢNH BÁO MẤT DỮ LIỆU")
def confirm_change_file():
    st.error("Việc đổi sang file mới sẽ **xóa sạch toàn bộ bộ nhớ (cache) dữ liệu** của file hiện tại đang thao tác. \n\nHãy đảm bảo bạn đã tải dữ liệu về máy!")
    
    info = st.session_state.get("pdf_file")
    if info:
        file_name = info['name'].replace('.pdf', '') + '.xlsx' if info['name'].lower().endswith('.pdf') else info['name'] + '.xlsx'
        st.download_button("📥 Tải Excel ngay bây giờ", data=export_excel(), file_name=file_name, use_container_width=True, type="primary")

    st.markdown("---")
    up_new = st.file_uploader("Tiếp tục tải lên file PDF mới", type=["pdf"], accept_multiple_files=False, key="dialog_up")
    if up_new:
        raw_bytes = up_new.read()
        st.session_state["pdf_file"] = {"name": up_new.name, "bytes": raw_bytes, "pages": get_page_count(raw_bytes)}
        st.session_state["records"] = {}
        st.session_state["ano_cache"] = {}
        st.session_state["cur_page"] = 0
        st.rerun()

# ─── Header ──────────────────────────────────────────
col_text, col_btns = st.columns([6, 4])

with col_text:
    done_this = done_all
    pct = done_this / total_pages * 100 if total_pages else 0
    cl1, cl2 = st.columns([1.5, 3])
    with cl1:
        st.radio("Chế độ", ["Xe Thường", "Xe Lỗi"], key="mode", horizontal=True, label_visibility="collapsed")
    with cl2:
        st.markdown(f"""
        <div style="display: flex; flex-direction: column; gap: 4px; padding-top: 2px;">
            <div style="display: flex; gap: 16px; align-items: center;">
                <span style="font-weight: 700; font-size: 15px; color: #ffffff;">📋 PDF → Excel</span>
                <span style="background: rgba(59, 130, 246, 0.3); padding: 2px 10px; border-radius: 12px; font-size: 12px; color: #93c5fd; font-weight: 600;">📄 Trang {pg+1} / {total_pages}</span>
            </div>
            <div style="font-size: 13px; color: #cbd5e1;">
                <strong style="color: white;">{info['name']}</strong> &nbsp;|&nbsp; {done_this}/{total_pages} xong ({pct:.0f}%)
            </div>
        </div>
        """, unsafe_allow_html=True)
    
with col_btns:
    st.html("<div style='height: 8px;'></div>")
    b1, b2 = st.columns([1, 1])
    with b1:
        if st.button("📂 Đổi file", use_container_width=True):
            confirm_change_file()
    with b2:
        file_name = info['name'].replace('.pdf', '') + '.xlsx' if info['name'].lower().endswith('.pdf') else info['name'] + '.xlsx'
        st.download_button("📥 Excel", data=export_excel(), file_name=file_name, use_container_width=True)

# ─── PDF AREA ──────────────────────────────────────────
page_img_bytes = render_page(info["bytes"], pg, dpi=300)
st.image(page_img_bytes)


# ─── INPUT AREA ──────────────────────────────────────────
with st.container():
    st.html('<div id="area-input"></div>')
    with st.form(key=f"form_{pg}", clear_on_submit=False):
        if st.session_state["mode"] == "Xe Thường":
            c_back, c0, c1, c2, c3, c4, cnext = st.columns([0.6, 1.5, 1, 1, 1, 1, 0.8])
            with c_back: back_submitted = st.form_submit_button("←", use_container_width=True)
            with c0: ano_fix = st.text_input("出品番号", value=rec.get("出品番号", ""), key=f"ano_{pg}")
            with c1: v0 = st.text_input("初度登録", value=rec.get("所度登録月",""), key=f"f0_{pg}")
            with c2: v1 = st.text_input("内装", value=rec.get("内装評価点",""), key=f"f1_{pg}")
            with c3: v2 = st.text_input("ドア", value=rec.get("ドア",""), key=f"f2_{pg}")
            with c4: v3 = st.text_input("定員", value=rec.get("定員",""), key=f"f3_{pg}")
            with cnext: submitted = st.form_submit_button("次へ", type="primary", use_container_width=True)
        else:
            c_back, c0, c1, cnext = st.columns([0.6, 2, 2, 0.8])
            with c_back: back_submitted = st.form_submit_button("←", use_container_width=True)
            with c0: ano_fix = st.text_input("出品番号", value=rec.get("出品番号", ""), key=f"ano_{pg}")
            with c1: vx = st.text_input("事故現状車", value=rec.get("事故現状車",""), key=f"fx_{pg}")
            with cnext: submitted = st.form_submit_button("次へ", type="primary", use_container_width=True)

    if back_submitted:
        go_back()
        st.rerun()

    if submitted:
        if ano_fix != rec.get("出品番号", ""):
            rec["出品番号"] = ano_fix
            st.session_state["ano_cache"][pg] = ano_fix
        if st.session_state["mode"] == "Xe Thường":
            rec["所度登録月"] = v0
            rec["内装評価点"] = v1.upper() if v1 else ""
            rec["ドア"]      = v2
            rec["定員"]      = v3
        else:
            rec["事故現状車"] = vx
        
        if not is_last:
            go_next()
        else:
            st.session_state["show_toast"] = True
        st.rerun()


# ─── JS LOGIC ──────────────────────────────────────────
components.html("""
<script>
(function(){
    var doc = window.parent.document;
    function getInputs(){
        var forms = doc.querySelectorAll('[data-testid="stForm"]');
        if(!forms.length) return null;
        var form = forms[forms.length-1];
        var inp = Array.from(form.querySelectorAll('input')).filter(el => el.type !== 'hidden' && el.offsetWidth > 0 && !el.disabled);
        var btn = form.querySelector('button[kind="primaryFormSubmit"]');
        if(inp.length >= 2 && btn) return {inp: inp, btn: btn};
        return null;
    }
    function attach(){
        var els = getInputs();
        if(!els) return;

        function showError(inp, msg) {
            var existing = doc.getElementById('xe-error-toast');
            if (existing) existing.remove();
            
            var t = doc.createElement('div');
            t.id = 'xe-error-toast';
            t.innerText = msg;
            t.style.position = 'fixed';
            t.style.top = '20px';
            t.style.left = '50%';
            t.style.transform = 'translateX(-50%)';
            t.style.background = '#ef4444';
            t.style.color = '#fff';
            t.style.padding = '12px 24px';
            t.style.borderRadius = '8px';
            t.style.zIndex = '999999';
            t.style.fontWeight = 'bold';
            t.style.boxShadow = '0 4px 6px rgba(0,0,0,0.1)';
            doc.body.appendChild(t);
            
            var oldBorder = inp.style.border;
            var oldBoxShadow = inp.style.boxShadow;
            inp.style.border = '2px solid #ef4444';
            inp.style.boxShadow = '0 0 0 2px rgba(239, 68, 68, 0.2)';
            
            setTimeout(function(){
                if(t.parentNode) t.remove();
                inp.style.border = oldBorder;
                inp.style.boxShadow = oldBoxShadow;
            }, 2500);
        }

        function validateInput(inp, idx, total_inputs) {
            var val = inp.value.trim();
            if (val === '') {
                return "Các ô nhập liệu không được để trống!";
            }
            
            var is_thuong = (total_inputs === 5);
            if (is_thuong) {
                if (idx === 1) { 
                    var num = Number(val);
                    if (!Number.isInteger(num) || num < 0 || num > 12) {
                        return "Tháng đăng ký phải là số nguyên từ 0 đến 12!";
                    }
                } else if (idx === 2) {
                    if (!/^[A-Ea-e]$/.test(val)) {
                        return "Nội thất chỉ được phép là 1 ký tự: A, B, C, D, hoặc E!";
                    }
                } else if (idx === 3) {
                    var num = Number(val);
                    if (!Number.isInteger(num) || num < 0) {
                        return "Số cửa phải là số nguyên lớn hơn hoặc bằng 0!";
                    }
                } else if (idx === 4) {
                    var num = Number(val);
                    if (!Number.isInteger(num) || num < 0) {
                        return "Số người phải là số nguyên lớn hơn hoặc bằng 0!";
                    }
                }
            } else {
                if (idx === 1) {
                    var num = Number(val);
                    if (!Number.isInteger(num) || num < 0) {
                        return "Điểm đánh giá phải là số nguyên lớn hơn hoặc bằng 0!";
                    }
                }
            }
            return null;
        }

        var isNew = false;
        els.inp.forEach((inp, i) => {
            if(inp._xe) return; 
            inp._xe = true;
            isNew = true;
            inp.addEventListener('keydown', function(e){
                if(e.key === 'Enter'){
                    e.preventDefault(); e.stopImmediatePropagation();
                    
                    var err = validateInput(inp, i, els.inp.length);
                    if (err) {
                        showError(inp, err);
                        return;
                    }

                    if(i < els.inp.length - 1){
                        var n = els.inp[i+1]; n.focus(); setTimeout(()=>n.select(), 10);
                    } else {
                        els.btn.focus();
                    }
                }
            }, true);
        });

        if(els.btn && !els.btn._xe) {
            els.btn._xe = true;
            els.btn.addEventListener('click', function(e){
                for(var j=0; j<els.inp.length; j++) {
                    var err = validateInput(els.inp[j], j, els.inp.length);
                    if (err) {
                        e.preventDefault(); e.stopImmediatePropagation();
                        showError(els.inp[j], err);
                        els.inp[j].focus();
                        return;
                    }
                }
            }, true);
        }

        if(isNew && els.inp.length > 1) {
            var el = els.inp[1];
            if(doc.activeElement !== el){ el.focus(); el.select(); }
        }
    }
    
    // Global events
    if(!doc.body._xe_glob){
        doc.body._xe_glob = true;
        doc.addEventListener('keydown', function(e){
            if(e.altKey && e.key === 'ArrowLeft'){
                e.preventDefault();
                var backBtns = Array.from(doc.querySelectorAll('button')).filter(b => b.innerText.includes('Back'));
                if(backBtns.length) backBtns[0].click();
            }
            if(e.key === 'Escape'){
                if(doc.activeElement) doc.activeElement.blur();
            }
            if(e.key === 'ArrowRight' && doc.activeElement && doc.activeElement.tagName === 'BUTTON' && doc.activeElement.innerText.includes('次へ')){
                doc.activeElement.click();
            }
        });
    }

    var ob = new MutationObserver(() => {
        clearTimeout(window._xe2);
        window._xe2 = setTimeout(attach, 200);
    });
    ob.observe(doc.body, {childList: true, subtree: true});
    attach();
})();
</script>
""", height=0)

# ─── PRE-CACHE ADJACENT PAGES ───────────────────────────
# ─── PRE-CACHE ADJACENT PAGES ───────────────────────────
# Tự động nạp sẵn ảnh của 2 trang tiếp theo và 2 trang trước đó vào RAM
for p in range(max(0, pg - 2), min(total_pages, pg + 3)):
    if p != pg:
        render_page(info["bytes"], p, dpi=300)
        get_ano(p)
