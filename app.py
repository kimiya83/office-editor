import streamlit as st
import pandas as pd
import numpy as np
import io
import sqlite3
from datetime import datetime
import plotly.express as px
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

st.set_page_config(page_title="ویرایشگر اکسل و ورد", layout="wide", page_icon="📊")
st.title("📊📄 ویرایشگر اکسل و ورد")

DB_PATH = "editor_history.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS saved_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT, type TEXT, sheet TEXT, data TEXT, saved_at TEXT
        )
    """)
    conn.commit()
    conn.close()

def save_db(name, typ, sheet, data):
    conn = sqlite3.connect(DB_PATH)
    conn.execute(
        "INSERT INTO saved_items (name,type,sheet,data,saved_at) VALUES (?,?,?,?,?)",
        (name, typ, sheet, data, datetime.now().strftime("%Y-%m-%d %H:%M"))
    )
    conn.commit()
    conn.close()

def load_db():
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query("SELECT * FROM saved_items ORDER BY id DESC", conn)
    conn.close()
    return df

def del_db(rid):
    conn = sqlite3.connect(DB_PATH)
    conn.execute("DELETE FROM saved_items WHERE id=?", (rid,))
    conn.commit()
    conn.close()

init_db()

mode = st.radio("نوع فایل:", ["📊 اکسل", "📄 ورد"], horizontal=True)

# ==================== بخش اکسل ====================
if mode == "📊 اکسل":
    up = st.file_uploader("فایل اکسل:", type=["xlsx", "xls"])

    if up is not None:
        if "excel_name" not in st.session_state or st.session_state.excel_name != up.name:
            xls = pd.ExcelFile(up)
            st.session_state.sheets = xls.sheet_names
            st.session_state.excel_name = up.name
            st.session_state.wb = {s: pd.read_excel(up, sheet_name=s) for s in xls.sheet_names}

        sheet = st.selectbox("شیت:", st.session_state.sheets)
        df = st.session_state.wb[sheet]

        tabs = st.tabs(["✏️ ویرایش", "🔍 جستجو", "➕ ستون", "🔢 فرمول",
                        "🔀 فیلتر", "📊 نمودار", "💾 دانلود", "📜 تاریخچه"])

        with tabs[0]:
            ed = st.data_editor(df, num_rows="dynamic", use_container_width=True, key=f"ed_{sheet}")
            if st.button("💾 ذخیره"):
                st.session_state.wb[sheet] = ed
                st.success("✅ ذخیره شد")
                st.rerun()

        with tabs[1]:
            c1, c2 = st.columns(2)
            s_val = c1.text_input("🔍 جستجو:")
            r_val = c2.text_input("🔄 جایگزین:")
            if st.button("جایگزینی") and s_val:
                nd = df.copy()
                cnt = 0
                for col in nd.columns:
                    if nd[col].dtype == object:
                        m = nd[col].astype(str).str.lower() == s_val.lower()
                        cnt += m.sum()
                        nd.loc[m, col] = r_val
                    else:
                        try:
                            m = nd[col] == float(s_val)
                            cnt += m.sum()
                            nd.loc[m, col] = float(r_val)
                        except:
                            pass
                st.session_state.wb[sheet] = nd
                st.success(f"✅ {cnt} مورد")
                st.rerun()

        with tabs[2]:
            c1, c2 = st.columns(2)
            nc = c1.text_input("ستون جدید:")
            dv = c2.text_input("مقدار:", "0")
            if st.button("➕ افزودن") and nc:
                df[nc] = dv
                st.session_state.wb[sheet] = df
                st.success("✅")
                st.rerun()
            dc = st.selectbox("حذف:", ["--"] + list(df.columns))
            if st.button("🗑️ حذف ستون") and dc != "--":
                st.session_state.wb[sheet] = df.drop(columns=[dc])
                st.rerun()
            if st.button("🧹 حذف خالی‌ها"):
                st.session_state.wb[sheet] = df.dropna(how="all")
                st.rerun()
            if st.button("🧹 حذف تکراری"):
                st.session_state.wb[sheet] = df.drop_duplicates()
                st.rerun()

        with tabs[3]:
            c1, c2, c3 = st.columns(3)
            fn = c1.text_input("ستون نتیجه:")
            op = c2.selectbox("عمل:", ["+", "-", "*", "/", "میانگین", "ماکس", "مین"])
            a = c3.selectbox("ستون A:", df.columns)
            b = st.selectbox("ستون B:", df.columns)
            if st.button("🔢 محاسبه") and fn:
                try:
                    x = pd.to_numeric(df[a], errors="coerce")
                    y = pd.to_numeric(df[b], errors="coerce")
                    res = {"+": x+y, "-": x-y, "*": x*y,
                           "/": x/y.replace(0, np.nan)}.get(op)
                    if op == "میانگین":
                        res = df[[a,b]].apply(pd.to_numeric, errors="coerce").mean(axis=1)
                    if op == "ماکس":
                        res = df[[a,b]].apply(pd.to_numeric, errors="coerce").max(axis=1)
                    if op == "مین":
                        res = df[[a,b]].apply(pd.to_numeric, errors="coerce").min(axis=1)
                    df[fn] = res
                    st.session_state.wb[sheet] = df
                    st.success("✅")
                    st.rerun()
                except Exception as e:
                    st.error(e)

        with tabs[4]:
            c1, c2, c3 = st.columns(3)
            fc = c1.selectbox("ستون:", ["--"] + list(df.columns))
            fo = c2.selectbox("عملگر:", ["=", "!=", "شامل", ">", "<"])
            fv = c3.text_input("مقدار:")
            if st.button("🔍 فیلتر") and fc != "--" and fv:
                try:
                    if fo == "شامل":
                        m = df[fc].astype(str).str.contains(fv, case=False, na=False)
                    elif fo in [">", "<"]:
                        m = df[fc].astype(float).apply(lambda x: x > float(fv) if fo == ">" else x < float(fv))
                    elif fo == "=":
                        m = df[fc].astype(str) == fv
                    else:
                        m = df[fc].astype(str) != fv
                    st.session_state.tmp = df[m]
                    st.dataframe(df[m], use_container_width=True)
                    if st.button("💾 جایگزینی"):
                        st.session_state.wb[sheet] = df[m].reset_index(drop=True)
                        st.rerun()
                except Exception as e:
                    st.error(e)

        with tabs[5]:
            c1, c2, c3 = st.columns(3)
            ct = c1.selectbox("نمودار:", ["میله‌ای", "خطی", "دایره‌ای", "پراکندگی"])
            xc = c2.selectbox("X:", ["--"] + list(df.columns))
            yc = c3.selectbox("Y:", ["--"] + list(df.columns))
            if st.button("📊 رسم") and xc != "--" and yc != "--":
                fig = {"میله‌ای": px.bar, "خطی": px.line, "پراکندگی": px.scatter}.get(ct)
                if ct == "دایره‌ای":
                    st.plotly_chart(px.pie(df, names=xc, values=yc), use_container_width=True)
                elif fig:
                    st.plotly_chart(fig(df, x=xc, y=yc), use_container_width=True)

        with tabs[6]:
            out = io.BytesIO()
            with pd.ExcelWriter(out, engine="xlsxwriter") as w:
                for sn, sd in st.session_state.wb.items():
                    sd.to_excel(w, sheet_name=sn, index=False)
            out.seek(0)
            st.download_button("⬇️ دانلود اکسل", out, f"edited_{up.name}",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            nm = st.text_input("نام ذخیره:")
            if st.button("💾 ذخیره در تاریخچه") and nm:
                save_db(nm, "excel", sheet, st.session_state.wb[sheet].to_json())
                st.success("✅")

        with tabs[7]:
            sv = load_db()
            sv = sv[sv["type"] == "excel"]
            for _, r in sv.iterrows():
                with st.expander(f"📊 {r['name']} - {r['saved_at']}"):
                    st.dataframe(pd.read_json(r["data"]), use_container_width=True)
                    if st.button("📥 بارگذاری", key=f"l{r['id']}"):
                        st.session_state.wb[r["sheet"]] = pd.read_json(r["data"])
                        st.rerun()
                    if st.button("🗑️", key=f"d{r['id']}"):
                        del_db(r["id"])
                        st.rerun()

        st.markdown("### 👁️ پیش‌نمایش")
        st.dataframe(st.session_state.wb[sheet], use_container_width=True)

# ==================== بخش ورد ====================
else:
    up = st.file_uploader("فایل ورد:", type=["docx"])

    if up is not None:
        if "word_name" not in st.session_state or st.session_state.word_name != up.name:
            st.session_state.word_name = up.name
            st.session_state.doc_bytes = up.read()

        if "paragraphs" not in st.session_state:
            doc = Document(io.BytesIO(st.session_state.doc_bytes))
            st.session_state.paragraphs = [p.text for p in doc.paragraphs]

        tabs = st.tabs(["✏️ ویرایش متن", "🔍 جستجو/جایگزینی",
                        "➕ افزودن متن", "🎨 استایل", "💾 دانلود", "📜 تاریخچه"])

        with tabs[0]:
            st.write("هر پاراگراف رو ویرایش کن:")
            pars = st.session_state.paragraphs
            new_pars = []
            for i, p in enumerate(pars):
                if p.strip():
                    new_pars.append(st.text_area(f"پاراگراف {i+1}", value=p, key=f"p{i}", height=80))
                else:
                    new_pars.append(p)
            if st.button("💾 ذخیره تغییرات"):
                st.session_state.paragraphs = new_pars
                st.success("✅")

        with tabs[1]:
            c1, c2 = st.columns(2)
            sv = c1.text_input("🔍 جستجو:")
            rv = c2.text_input("🔄 جایگزین:")
            if st.button("جایگزینی همه") and sv:
                cnt = 0
                for i, p in enumerate(st.session_state.paragraphs):
                    if sv in p:
                        cnt += p.count(sv)
                        st.session_state.paragraphs[i] = p.replace(sv, rv)
                st.success(f"✅ {cnt} مورد")

        with tabs[2]:
            new_text = st.text_area("متن جدید:", height=120)
            pos = st.radio("موقعیت:", ["انتهای سند", "ابتدای سند"], horizontal=True)
            if st.button("➕ افزودن") and new_text:
                if pos == "ابتدای سند":
                    st.session_state.paragraphs.insert(0, new_text)
                else:
                    st.session_state.paragraphs.append(new_text)
                st.success("✅")
                st.rerun()
            st.markdown("---")
            if st.button("🧹 حذف پاراگراف‌های خالی"):
                st.session_state.paragraphs = [p for p in st.session_state.paragraphs if p.strip()]
                st.success("✅")
                st.rerun()

        with tabs[3]:
            st.markdown("**تنظیمات استایل کلی:**")
            c1, c2, c3 = st.columns(3)
            font_size = c1.slider("اندازه فونت", 8, 30, 12)
            bold_all = c2.checkbox("همه بولد")
            align = c3.selectbox("تراز:", ["راست", "چپ", "وسط"])
            if st.button("🎨 ذخیره تنظیمات"):
                st.session_state.word_style = {"size": font_size, "bold": bold_all, "align": align}
                st.success("✅")

        with tabs[4]:
            if st.button("🔄 ساخت فایل ورد"):
                doc = Document()
                style = st.session_state.get("word_style", {"size": 12, "bold": False, "align": "راست"})
                for p in st.session_state.paragraphs:
                    par = doc.add_paragraph()
                    run = par.add_run(p)
                    run.font.size = Pt(style["size"])
                    run.bold = style["bold"]
                    if style["align"] == "راست":
                        par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    elif style["align"] == "وسط":
                        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    else:
                        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
                out = io.BytesIO()
                doc.save(out)
                out.seek(0)
                st.session_state.final_docx = out.getvalue()
                st.success("✅ آماده شد!")

            if "final_docx" in st.session_state:
                st.download_button(
                    "⬇️ دانلود ورد",
                    st.session_state.final_docx,
                    f"edited_{up.name}",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

            nm = st.text_input("نام ذخیره:")
            if st.button("💾 ذخیره در تاریخچه") and nm:
                save_db(nm, "word", "-", pd.Series(st.session_state.paragraphs).to_json())
                st.success("✅")

        with tabs[5]:
            sv = load_db()
            sv = sv[sv["type"] == "word"]
            for _, r in sv.iterrows():
                with st.expander(f"📄 {r['name']} - {r['saved_at']}"):
                    pars_saved = pd.read_json(r["data"]).tolist()
                    for i, p in enumerate(pars_saved):
                        st.write(f"{i+1}. {p}")
                    if st.button("📥 بارگذاری", key=f"wl{r['id']}"):
                        st.session_state.paragraphs = pars_saved
                        st.rerun()
                    if st.button("🗑️", key=f"wd{r['id']}"):
                        del_db(r["id"])
                        st.rerun()

        st.markdown("### 👁️ پیش‌نمایش متن")
        for i, p in enumerate(st.session_state.paragraphs):
            if p.strip():
                st.write(f"**{i+1}.** {p}")
    else:
        st.info("👆 لطفاً یک فایل آپلود کن")