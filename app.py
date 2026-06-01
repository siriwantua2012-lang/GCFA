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
st.write("แสดงเฉพาะรายการที่ยอดแตกต่างกัน (แยก Dr/Cr ทั้ง 2 ฝั่ง)")

col1, col2 = st.columns(2)
with col1:
    file_our = st.file_uploader("1. อัปโหลดไฟล์ TrialBalance ของเรา", type=['xlsx', 'csv'])
with col2:
    file_gcfa = st.file_uploader("2. อัปโหลดไฟล์ GCFA", type=['xlsx', 'csv'])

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

            df_our = read_data(file_our, skip=2)
            df_gcfa = read_data(file_gcfa, skip=8)

            # ==========================================
            # 1. จัดการไฟล์ฝั่งเรา (TrialBalance)
            # ==========================================
            if len(df_our.columns) <= 9:
                st.error("❌ ไฟล์ TrialBalance มีจำนวนคอลัมน์ไม่ถึง J โปรดตรวจสอบไฟล์อีกครั้ง")
                st.stop()
                
            df_our_clean = df_our[[1, 8, 9]].copy()
            df_our_clean.columns = ['รหัสบัญชี', 'Dr_คอลัมน์_I', 'Cr_คอลัมน์_J']
            
            df_our_clean['รหัสบัญชี'] = df_our_clean['รหัสบัญชี'].fillna('').astype(str).str.strip()
            df_our_clean = df_our_clean[df_our_clean['รหัสบัญชี'] != '']
            df_our_clean['รหัสบัญชี'] = df_our_clean['รหัสบัญชี'].apply(lambda x: x.split('.')[0] if '.' in x else x)

            df_our_clean['Dr_คอลัมน์_I'] = pd.to_numeric(df_our_clean['Dr_คอลัมน์_I'], errors='coerce').fillna(0)
            df_our_clean['Cr_คอลัมน์_J'] = pd.to_numeric(df_our_clean['Cr_คอลัมน์_J'], errors='coerce').fillna(0)
            
            df_our_grouped = df_our_clean.groupby('รหัสบัญชี', as_index=False)[['Dr_คอลัมน์_I', 'Cr_คอลัมน์_J']].sum()
            df_our_grouped['ยอดสุทธิ_ฝั่งเรา'] = df_our_grouped['Dr_คอลัมน์_I'] + df_our_grouped['Cr_คอลัมน์_J']

            # ==========================================
            # 2. จัดการไฟล์ฝั่ง GCFA
            # ==========================================
            if len(df_gcfa.columns) <= 6:
                st.error("❌ ไฟล์ GCFA มีจำนวนคอลัมน์ไม่ถูกต้อง โปรดตรวจสอบไฟล์อีกครั้ง")
                st.stop()

            df_gcfa_clean = df_gcfa[[0, 6]].copy()
            df_gcfa_clean.columns = ['รหัสบัญชี', 'ยอด_GCFA']
            
            df_gcfa_clean['รหัสบัญชี'] = df_gcfa_clean['รหัสบัญชี'].fillna('').astype(str).str.strip()
            df_gcfa_clean = df_gcfa_clean[df_gcfa_clean['รหัสบัญชี'] != '']
            df_gcfa_clean['รหัสบัญชี'] = df_gcfa_clean['รหัสบัญชี'].apply(lambda x: x.split('.')[0] if '.' in x else x)
            df_gcfa_clean['ยอด_GCFA'] = pd.to_numeric(df_gcfa_clean['ยอด_GCFA'], errors='coerce').fillna(0)

            # 🌟 สร้างคอลัมน์แยก Dr / Cr สำหรับ GCFA
            # ค่าบวก = Dr | ค่าลบ = Cr (แปลงค่าลบให้เป็นตัวเลขบวกด้วย abs() เพื่อให้ดูง่ายในคอลัมน์ Cr)
            df_gcfa_clean['Dr_GCFA'] = df_gcfa_clean['ยอด_GCFA'].apply(lambda x: x if x > 0 else 0)
            df_gcfa_clean['Cr_GCFA'] = df_gcfa_clean['ยอด_GCFA'].apply(lambda x: abs(x) if x < 0 else 0)

            # ==========================================
            # 3. นำมาชนกันด้วย "รหัสบัญชี"
            # ==========================================
            df_compare = pd.merge(df_our_grouped, df_gcfa_clean, on='รหัสบัญชี', how='outer')
            
            # เติมค่า 0 ให้กับคอลัมน์ที่ว่าง
            for col in ['Dr_คอลัมน์_I', 'Cr_คอลัมน์_J', 'ยอดสุทธิ_ฝั่งเรา', 'ยอด_GCFA', 'Dr_GCFA', 'Cr_GCFA']:
                df_compare[col] = df_compare[col].fillna(0)

            df_compare['ผลต่าง (Diff)'] = (df_compare['ยอดสุทธิ_ฝั่งเรา'] - df_compare['ยอด_GCFA']).round(2)

            # ==========================================
            # 4. จัดกลุ่มสถานะ
            # ==========================================
            conditions = [
                (df_compare['ผลต่าง (Diff)'] == 0) & (df_compare['ยอดสุทธิ_ฝั่งเรา'] != 0),
                (df_compare['ยอดสุทธิ_ฝั่งเรา'] > 0) & (df_compare['ยอด_GCFA'] == 0),
                (df_compare['ยอดสุทธิ_ฝั่งเรา'] == 0) & (df_compare['ยอด_GCFA'] > 0),
                (df_compare['ยอดสุทธิ_ฝั่งเรา'] == 0) & (df_compare['ยอด_GCFA'] == 0)
            ]
            choices = ['🟢 ตรงกัน', '🔴 ไม่มีใน GCFA', '🔴 ไม่มีในไฟล์เรา', '⚪ ยอดเป็น 0 ทั้งคู่']
            df_compare['สถานะ'] = np.select(conditions, choices, default='🟡 ยอดต่างกัน')

            # 🌟 กรองข้อมูล: ให้แสดงเฉพาะบรรทัดที่ "ยอดต่างกัน", "ไม่มีใน GCFA", "ไม่มีในไฟล์เรา" เท่านั้น
            df_compare = df_compare[~df_compare['สถานะ'].isin(['🟢 ตรงกัน', '⚪ ยอดเป็น 0 ทั้งคู่'])].copy()

            # จัดเรียงคอลัมน์ให้ดูเปรียบเทียบง่ายขึ้น
            df_compare = df_compare[[
                'รหัสบัญชี', 
                'Dr_คอลัมน์_I', 'Cr_คอลัมน์_J', 'ยอดสุทธิ_ฝั่งเรา', 
                'Dr_GCFA', 'Cr_GCFA', 'ยอด_GCFA', 
                'ผลต่าง (Diff)', 'สถานะ'
            ]]

            if df_compare.empty:
                st.success("🎉 ยอดเยี่ยมมาก! ข้อมูลทั้ง 2 ไฟล์ตรงกันทุกรายการ ไม่มีผลต่างเลยครับ")
            else:
                st.warning(f"⚠️ พบรายการที่มีผลต่างจำนวน {len(df_compare)} รายการ")
                st.dataframe(df_compare.style.format({
                    'Dr_คอลัมน์_I': '{:,.2f}',
                    'Cr_คอลัมน์_J': '{:,.2f}',
                    'ยอดสุทธิ_ฝั่งเรา': '{:,.2f}',
                    'Dr_GCFA': '{:,.2f}',
                    'Cr_GCFA': '{:,.2f}',
                    'ยอด_GCFA': '{:,.2f}',
                    'ผลต่าง (Diff)': '{:,.2f}'
                }))
            
        except KeyError as e:
            st.error(f"❌ โครงสร้างไฟล์ไม่ตรงกัน: หาคอลัมน์ {e} ไม่เจอ")
        except Exception as e:
            st.error(f"❌ เกิดข้อผิดพลาด: {e}")
