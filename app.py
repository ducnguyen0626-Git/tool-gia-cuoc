import streamlit as st
import pandas as pd
import numpy as np
import io

st.set_page_config(page_title="Tool Cập Nhật Giá Cước", layout="centered")

st.title("🚢 Tool Cập Nhật Giá Cước Tự Động")
st.write("Tải file Excel lên để cộng thêm phí CA (+90) và US (+35)")

# 1. Thành phần Upload file
uploaded_file = st.file_uploader("Chọn file Excel hoặc CSV", type=["xlsx", "csv"])

if uploaded_file is not None:
    # Đọc file tùy theo định dạng
    if uploaded_file.name.endswith('.csv'):
        df = pd.read_csv(uploaded_file)
    else:
        df = pd.read_excel(uploaded_file)

    st.success("Đã tải file thành công!")
    
    # 2. Hiển thị dữ liệu trước khi sửa
    st.subheader("Dữ liệu gốc (Xem trước)")
    st.dataframe(df.head())

    if st.button("🚀 Thực hiện chỉnh sửa giá"):
        # Sao chép dataframe để xử lý
        df_new = df.copy()
        
        # Các cột cần sửa (I, J, K, L tương ứng index 8, 9, 10, 11)
        cols_to_fix = [8, 9, 10, 11]
        
        def processing_logic(row):
            dest = str(row.iloc[3]) # Cột D (Destination)
            add_val = 0
            if dest.startswith('CA'):
                add_val = 90
            elif dest.startswith('US'):
                add_val = 35
            
            for col_idx in cols_to_fix:
                try:
                    val = row.iloc[col_idx]
                    if pd.notnull(val):
                        # Cộng giá trị và bỏ số thập phân
                        row.iloc[col_idx] = int(np.floor(float(val) + add_val))
                except:
                    pass
            return row

        # Chạy xử lý
        df_new = df_new.apply(processing_logic, axis=1)
        
        st.subheader("Dữ liệu sau khi xử lý")
        st.dataframe(df_new.head())

        # 3. Xuất file để tải về
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_new.to_excel(writer, index=False)
        
        st.download_button(
            label="📥 Tải file Excel đã xử lý",
            data=output.getvalue(),
            file_name="Update_Fix_Rate_Final.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
