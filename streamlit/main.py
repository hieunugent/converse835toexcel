import streamlit as st
import pandas as pd
from edi835_to_excels import parse_835  # your existing code

st.title("835 EDI Remittance Parser")

uploaded_file = st.file_uploader("Upload 835 EDI File", type=["txt", "835", "edi"])

if uploaded_file:
    content = uploaded_file.read().decode("utf-8")
    
    with st.spinner("Parsing..."):
        df = parse_835(content)  # returns your DataFrame
    
    st.write("Type:", type(df))
    st.write("Value:", df)
    
    # Download button for Excel output
import io


# With this:
excel_buffer = io.BytesIO()
with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="Remittance")
excel_buffer.seek(0)

st.download_button(
    label="⬇️ Download Excel",
    data=excel_buffer,
    file_name="remittance_output.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)



st.download_button("Download Excel", excel_buf, "remittance.xlsx")