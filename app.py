"""Streamlit Web Dashboard for MLPR Monthly Report (Google Sheets -> Auto-PPTX)."""
from __future__ import annotations

import pandas as pd
import streamlit as st

from data_loader import (
    CATS_11,
    PERM_TEAMS,
    fetch_google_sheet_bytes,
    load_mlpr_workbook,
    ym_to_thai_label,
)
from pptx_engine import build_mlpr_pptx

st.set_page_config(
    page_title="MLPR Monthly Report System",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .main-title { font-size: 1.9rem; font-weight: 700; color: #0F2942; margin-bottom: 0.2rem; }
    .sub-title { font-size: 0.98rem; color: #64748B; margin-bottom: 1.2rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div class="main-title">📊 ระบบสร้างสไลด์รายงานประจำเดือน MLPR</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">เชื่อมต่อ Google Sheets โดยตรง • ตรวจสอบข้อมูลทุกหมวด • ส่งออก PowerPoint (.pptx) อัตโนมัติ</div>', unsafe_allow_html=True)

with st.sidebar:
    st.header("1. แหล่งข้อมูล")
    source_mode = st.radio("เลือกแหล่งข้อมูล", ["ลิงก์ Google Sheets", "อัปโหลดไฟล์ Excel (.xlsx)"])

    xlsx_bytes = None
    if source_mode == "ลิงก์ Google Sheets":
        sheet_url = st.text_input(
            "วางลิงก์ Google Sheets (ตั้งแชร์เป็น Viewer)",
            placeholder="https://docs.google.com/spreadsheets/d/...",
        )
        load_btn = st.button("🔄 ดึงข้อมูลล่าสุด", type="primary", use_container_width=True)
        if load_btn and sheet_url.strip():
            with st.spinner("กำลังดึงข้อมูลจาก Google Sheets..."):
                try:
                    st.session_state["mlpr_bytes"] = fetch_google_sheet_bytes(sheet_url.strip())
                    st.success("ดึงข้อมูลสำเร็จ!")
                except Exception as e:
                    st.error(f"ไม่สามารถดึงข้อมูลได้: {e}")
        xlsx_bytes = st.session_state.get("mlpr_bytes")
    else:
        up = st.file_uploader("อัปโหลดไฟล์ MLPR_Template_กรอกข้อมูลง่าย.xlsx", type=["xlsx"])
        if up is not None:
            xlsx_bytes = up.read()
            st.session_state["mlpr_bytes"] = xlsx_bytes

    st.divider()
    st.header("2. ตั้งค่าสไลด์")
    t7_target = st.number_input("เป้าหมาย T+7 (%)", value=99.5, step=0.1, format="%.2f")
    r_target = st.number_input("เป้าหมาย R1–R10 (%)", value=85.0, step=0.5, format="%.2f")
    with st.expander("ค่าเฉลี่ยปี 2568 (สไลด์มูลค่า)"):
        avg_t7 = st.number_input("Avg. 2568 T+7", value=420000.0, step=5000.0)
        avg_r1 = st.number_input("Avg. 2568 R1-R7", value=285000.0, step=5000.0)
        avg_sla = st.number_input("Avg. 2568 SLA", value=150000.0, step=5000.0)

if not xlsx_bytes:
    st.info("👈 กรุณาวางลิงก์ Google Sheets หรืออัปโหลดไฟล์ Excel ทางแถบด้านซ้ายเพื่อเริ่มต้น")
    st.stop()

try:
    data = load_mlpr_workbook(xlsx_bytes)
except Exception as e:
    st.error(f"อ่านไฟล์ข้อมูลไม่สำเร็จ: {e}")
    st.stop()

months = data["months"]
if not months:
    st.warning("ไม่พบข้อมูลเดือนในไฟล์ กรุณาตรวจสอบแท็บ YYYY-MM และชีตข้อมูล")
    st.stop()

selected_ym = st.sidebar.selectbox(
    "เลือกเดือนที่ต้องการสร้างรายงาน",
    options=list(reversed(months)),
    format_func=lambda m: f"{ym_to_thai_label(m)} ({m})",
)

st.subheader(f"ภาพรวมความพร้อมข้อมูล — {ym_to_thai_label(selected_ym)}")

t7_sel = data["t7_by_month"].get(selected_ym, {})
perm_sel = [p for p in data["perm_by_month"].get(selected_ym, []) if p["team"] in PERM_TEAMS]
temp_sel = data["temp_by_month"].get(selected_ym, [])
qc_sel = [q for q in data["qc_by_month"].get(selected_ym, []) if q["status"] in ("ทีม QC", "")]
cost_rows = data["cost_rows"]

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("T+7 / R1–R10", f"{len(t7_sel)} / 11 หมวด", "พร้อมใช้" if len(t7_sel) == 11 else "รอข้อมูล")
c2.metric("พนักงานทีมหลัก", f"{len(perm_sel)} คน", "ทีม 1–5")
c3.metric("พนักงาน Temp", f"{len(temp_sel)} คน")
c4.metric("ทีม QC", f"{len(qc_sel)} คน")
c5.metric("มูลค่า/ค่าใช้จ่าย QC", f"{len(cost_rows)} งวด")

# One-click PPTX Export
st.markdown("### ส่งออกไฟล์นำเสนอ PowerPoint")
if st.button("🚀 สร้างและดาวน์โหลด PowerPoint (.pptx)", type="primary"):
    with st.spinner("กำลังสร้างสไลด์รายงานประจำเดือน..."):
        pptx_bytes = build_mlpr_pptx(
            data=data,
            selected_ym=selected_ym,
            t7_target=t7_target,
            r_target=r_target,
            avg2568=(avg_t7, avg_r1, avg_sla),
        )
    st.download_button(
        label=f"⬇️ ดาวน์โหลด MLPR_Report_{selected_ym}.pptx",
        data=pptx_bytes,
        file_name=f"MLPR_Report_{selected_ym}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )

st.divider()
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "T+7 & R1–R10", "ทีมหลัก (1–5)", "ทีม Temp", "ทีม QC", "มูลค่าที่ตรวจสอบได้",
])

with tab1:
    if t7_sel:
        rows = []
        for cat in CATS_11:
            it = t7_sel.get(cat)
            if not it:
                continue
            rows.append({
                "หมวด": cat,
                "ตรวจรวม": f"{it['qc']:,.0f}",
                "ถูกต้อง": f"{it['correct']:,.0f}",
                "ผิด": f"{it['err']:,.0f}",
                "อนุโลม": f"{it['allow']:,.0f}",
                "% ความถูกต้อง": f"{it['acc']:.2f}%",
                "Min (วันที่)": f"{it['min_acc']:.2f}% ({it['min_days_label']})",
                "Max (วันที่)": f"{it['max_acc']:.2f}% ({it['max_days_label']})",
            })
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    else:
        st.info("ยังไม่มีแท็บ T+7 / R1–R10 สำหรับเดือนนี้")

with tab2:
    if perm_sel:
        df_p = pd.DataFrame([{
            "ทีม": p["team"],
            "ชื่อ-นามสกุล": p["full_name"],
            "ชื่อเล่น": p["nick"],
            "MLPR": p["mlpr"],
            "MNPR": p["mnpr"],
            "Reconfirm": p["reconfirm"],
            "รวม": p["total"],
            "วันทำงาน": p["work_days"],
            "Prod/Day": round(p["prod_day"], 1),
            "QC ผิด": p["qc_err"],
            "QC อนุโลม": p["qc_allow"],
        } for p in perm_sel])
        st.dataframe(df_p, use_container_width=True, hide_index=True)
    else:
        st.info("ยังไม่มีข้อมูลพนักงานทีมหลักในเดือนนี้")

with tab3:
    if temp_sel:
        df_t = pd.DataFrame([{
            "ชื่อ-นามสกุล": x["full_name"],
            "ชื่อเล่น": x["nick"],
            "UserCode": x["user_code"],
            "วันทำงาน": x["work_days"],
            "รวมอนุมัติ": x["total_approve"],
            "เฉลี่ย/วัน": round(x["approve_per_day"], 1),
            "QC ผิด": x["qc_err"],
        } for x in temp_sel])
        st.dataframe(df_t, use_container_width=True, hide_index=True)
    else:
        st.info("ยังไม่มีข้อมูลพนักงาน Temp ในเดือนนี้")

with tab4:
    if qc_sel:
        tot_p = sum(q["prod_day"] for q in qc_sel)
        df_q = pd.DataFrame([{
            "ชื่อ-นามสกุล": q["full_name"],
            "ชื่อเล่น": q["nick"],
            "สถานะ": q["status"],
            "T+7": q["t7"],
            "R1–R10": q["r1_r10"],
            "รวม": q["total"],
            "เจอผิด": q["found_err"],
            "วันทำงาน": q["work_days"],
            "Prod/Day": round(q["prod_day"], 1),
            "% สัดส่วน": f"{(q['prod_day']/tot_p*100 if tot_p else 0):.1f}%",
        } for q in qc_sel])
        st.dataframe(df_q, use_container_width=True, hide_index=True)
    else:
        st.info("ยังไม่มีข้อมูลทีม QC ในเดือนนี้")

with tab5:
    if cost_rows:
        st.dataframe(pd.DataFrame(cost_rows), use_container_width=True, hide_index=True)
    else:
        st.info("ยังไม่มีข้อมูลค่าใช้จ่าย/มูลค่า QC")
