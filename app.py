import streamlit as st
import pandas as pd
import io

# 1. ส่วนหัวของหน้าเว็บ
st.set_page_config(page_title="ระบบแปลงรหัสบัญชี GCFA", layout="centered")
st.title("✨ ระบบแปลงรหัส e-LAAS เป็น GCFA")
st.caption("นวัตกรรมอำนวยความสะดวก โดย สำนักงานคลังจังหวัดปราจีนบุรี")
st.divider()

# 2. สร้างช่องให้อัปโหลดไฟล์
file_raw = st.file_uploader("1. อัปโหลดไฟล์ข้อมูลดิบ (เช่น มีนาคม 69.xlsx)", type=["xlsx", "csv"])
file_dict = st.file_uploader("2. อัปโหลดไฟล์พจนานุกรม (Mapping)", type=["xlsx", "csv"])

# 3. เริ่มกระบวนการแปลงข้อมูล
if file_raw and file_dict:
    st.success("✅ ระบบได้รับไฟล์ครบถ้วน! กำลังสแกนและแปลงรหัสทั้งไฟล์...")
    
    try:
        # --- ก. อ่านไฟล์พจนานุกรม (Mapping) ---
        if file_dict.name.endswith('.csv'):
            df_dict = pd.read_csv(file_dict, dtype=str)
        else:
            df_dict = pd.read_excel(file_dict, dtype=str)
            
        df_dict.columns = df_dict.columns.str.strip() # ทำความสะอาดหัวคอลัมน์
        
        # สร้างคู่มือเวทมนตร์ (Dictionary) สำหรับสลับรหัส (เช่น '1101010101.001' -> '1101010101')
        mapping_dict = dict(zip(df_dict['รหัส e-laas'].str.strip(), df_dict['รหัส gcfa'].str.strip()))
        
        # --- ข. อ่านไฟล์ข้อมูลดิบ (แบบไม่สนใจหัวกระดาษ เพื่อรักษารูปแบบดั้งเดิม) ---
        if file_raw.name.endswith('.csv'):
            df_raw = pd.read_csv(file_raw, header=None)
        else:
            df_raw = pd.read_excel(file_raw, header=None)
            
        # --- ค. ทำการค้นหาและแทนที่รหัสทั้งไฟล์! ---
        df_result = df_raw.copy()
        for col in df_result.columns:
            # ถ้าช่องไหนมีรหัสตรงกับพจนานุกรม ให้สลับเป็น GCFA ทันที! (ส่วนตัวหนังสือหรือตัวเลขอื่นปล่อยไว้เหมือนเดิม)
            df_result[col] = df_result[col].apply(lambda x: mapping_dict.get(str(x).strip(), x))
            
        st.write("🔎 ตัวอย่างข้อมูลที่แปลงรหัสเสร็จสมบูรณ์แล้ว:")
        st.dataframe(df_result.head(15)) # โชว์ 15 บรรทัดแรกให้ดู
        
        # --- ง. สร้างไฟล์ Excel ใหม่ให้พร้อมดาวน์โหลด ---
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_result.to_excel(writer, index=False, header=False)
        output.seek(0)
        
        st.download_button(
            label="📥 ดาวน์โหลดไฟล์ที่แปลงรหัสแล้ว (Excel)",
            data=output,
            file_name="TrialBalance_GCFA_Done.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        
    except Exception as e:
        st.error(f"❌ เกิดข้อผิดพลาด: {e}")
        
import streamlit as st
import pandas as pd
import numpy as np

st.markdown("---")
st.header("🔍 ฟังก์ชัน: ตรวจสอบและกระทบยอดข้อมูล (Reconciliation)")
st.write("เปรียบเทียบไฟล์ TrialBalance (แสดงแยก Dr/Cr) กับ รายงาน GCFA ต้นฉบับ")

col1, col2 = st.columns(2)
with col1:
    file_our = st.file_uploader("1. อัปโหลดไฟล์ TrialBalance ของเรา (Excel/CSV)", type=['xlsx', 'csv'])
with col2:
    file_gcfa = st.file_uploader("2. อัปโหลดไฟล์ GCFA (มาตรา 70)", type=['xlsx', 'csv'])

if file_our and file_gcfa:
    with st.spinner("กำลังประมวลผลกระทบยอด..."):
        try:
            # ==========================================
            # ฟังก์ชันช่วยอ่านไฟล์
            # ==========================================
            def read_data(file, skip):
                if file.name.endswith('.csv'):
                    return pd.read_csv(file, skiprows=skip, header=None)
                else:
                    return pd.read_excel(file, skiprows=skip, header=None)

            # อ่านไฟล์และข้ามบรรทัดหัวตาราง (ไฟล์เราข้าม 2, GCFA ข้าม 8)
            df_our = read_data(file_our, skip=2)
            df_gcfa = read_data(file_gcfa, skip=8)

            # ==========================================
            # 1. จัดการไฟล์ฝั่งเรา (TrialBalance)
            # ==========================================
            # ดึงรหัสบัญชี [0], ยอด Dr [1], ยอด Cr [2]
            df_our_clean = df_our[[0, 1, 2]].copy()
            df_our_clean.columns = ['รหัสบัญชี', 'Dr_ฝั่งเรา', 'Cr_ฝั่งเรา']
            
            df_our_clean['รหัสบัญชี'] = df_our_clean['รหัสบัญชี'].astype(str).str.strip()
            df_our_clean['Dr_ฝั่งเรา'] = pd.to_numeric(df_our_clean['Dr_ฝั่งเรา'], errors='coerce').fillna(0)
            df_our_clean['Cr_ฝั่งเรา'] = pd.to_numeric(df_our_clean['Cr_ฝั่งเรา'], errors='coerce').fillna(0)
            
            # ยุบรวมรหัสบัญชีที่ซ้ำกัน โดยแยกผลรวม Dr และผลรวม Cr
            df_our_grouped = df_our_clean.groupby('รหัสบัญชี', as_index=False)[['Dr_ฝั่งเรา', 'Cr_ฝั่งเรา']].sum()
            
            # สร้างคอลัมน์ยอดสุทธิ (เอา Dr + Cr) 
            df_our_grouped['ยอดสุทธิ_ฝั่งเรา'] = df_our_grouped['Dr_ฝั่งเรา'] + df_our_grouped['Cr_ฝั่งเรา']

            # ==========================================
            # 2. จัดการไฟล์ฝั่ง GCFA
            # ==========================================
            # ดึงคอลัมน์รหัสบัญชี [0] และ ยอดเงิน [6]
            df_gcfa_clean = df_gcfa[[0, 6]].copy()
            df_gcfa_clean.columns = ['รหัสบัญชี', 'ยอด_GCFA']
            
            df_gcfa_clean['รหัสบัญชี'] = df_gcfa_clean['รหัสบัญชี'].astype(str).str.strip()
            df_gcfa_clean['รหัสบัญชี'] = df_gcfa_clean['รหัสบัญชี'].apply(lambda x: x.split('.')[0])
            df_gcfa_clean['ยอด_GCFA'] = pd.to_numeric(df_gcfa_clean['ยอด_GCFA'], errors='coerce').fillna(0)

            # ==========================================
            # 3. นำมาชนกัน (Merge แบบ VLOOKUP)
            # ==========================================
            df_compare = pd.merge(df_our_grouped, df_gcfa_clean, on='รหัสบัญชี', how='outer')
            
            # จัดการค่าว่างให้เป็น 0
            columns_to_fill = ['Dr_ฝั่งเรา', 'Cr_ฝั่งเรา', 'ยอดสุทธิ_ฝั่งเรา', 'ยอด_GCFA']
            for col in columns_to_fill:
                df_compare[col] = df_compare[col].fillna(0)

            # คำนวณผลต่าง 
            df_compare['ผลต่าง (Diff)'] = (df_compare['ยอดสุทธิ_ฝั่งเรา'] - df_compare['ยอด_GCFA']).round(2)

            # ==========================================
            # 4. จัดกลุ่มสถานะ 🟢🟡🔴
            # ==========================================
            conditions = [
                (df_compare['ผลต่าง (Diff)'] == 0) & (df_compare['ยอดสุทธิ_ฝั่งเรา'] != 0),
                (df_compare['ยอดสุทธิ_ฝั่งเรา'] > 0) & (df_compare['ยอด_GCFA'] == 0),
                (df_compare['ยอดสุทธิ_ฝั่งเรา'] == 0) & (df_compare['ยอด_GCFA'] > 0),
                (df_compare['ยอดสุทธิ_ฝั่งเรา'] == 0) & (df_compare['ยอด_GCFA'] == 0)
            ]
            choices = ['🟢 ตรงกัน', '🔴 ไม่มีใน GCFA', '🔴 ไม่มีในไฟล์เรา', '⚪ ยอดเป็น 0 ทั้งคู่']
            df_compare['สถานะ'] = np.select(conditions, choices, default='🟡 ยอดต่างกัน')

            # ซ่อนรายการที่ยอดเป็น 0 ทั้งคู่ (เพื่อให้ตารางดูง่าย)
            df_compare = df_compare[df_compare['สถานะ'] != '⚪ ยอดเป็น 0 ทั้งคู่'].copy()

            # ==========================================
            # 5. จัดเรียงคอลัมน์ และแสดงผลบนเว็บ
            # ==========================================
            df_compare = df_compare[['รหัสบัญชี', 'Dr_ฝั่งเรา', 'Cr_ฝั่งเรา', 'ยอดสุทธิ_ฝั่งเรา', 'ยอด_GCFA', 'ผลต่าง (Diff)', 'สถานะ']]

            st.success("✅ กระทบยอดสำเร็จ! ระบบแสดงแยกคอลัมน์ เดบิต (Dr) และ เครดิต (Cr) เรียบร้อยแล้ว")
            
            st.dataframe(df_compare.style.format({
                'Dr_ฝั่งเรา': '{:,.2f}',
                'Cr_ฝั่งเรา': '{:,.2f}',
                'ยอดสุทธิ_ฝั่งเรา': '{:,.2f}',
                'ยอด_GCFA': '{:,.2f}',
                'ผลต่าง (Diff)': '{:,.2f}'
            }))
            
        except Exception as e:
            st.error(f"❌ เกิดข้อผิดพลาด: โปรดตรวจสอบว่าใช้ไฟล์ถูกต้องหรือไม่ (Error: {e})")
