import streamlit as st
import pandas as pd
import io

# 1. ส่วนหัวของหน้าเว็บ
st.set_page_config(page_title="ระบบแปลงรหัสบัญชี GCFA", layout="centered")
st.title("✨ ระบบแปลงรหัส e-LAAS เป็น GCFA")
st.caption("นวัตกรรมอำนวยความสะดวก โดย สำนักงานคลังจังหวัดปราจีนบุรี")
st.divider()

# 2. สร้างช่องให้อัปโหลดไฟล์
file_raw = st.file_uploader("1. อัปโหลดไฟล์ข้อมูลดิบ (เช่น มีนาคม 69(1).xlsx)", type=["xlsx", "csv"])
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