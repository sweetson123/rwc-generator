
import streamlit as st
import pandas as pd
from io import BytesIO
from docx import Document

st.set_page_config(page_title='RWC Generator', layout='wide')
st.title('Re-Warehousing Certificate Generator')

file=st.file_uploader('Upload Excel File', type=['xlsx','xls'])

if file:
    df=pd.read_excel(file, engine='openpyxl')
    st.subheader('Preview')
    st.dataframe(df)

    def create_doc(data):
        doc=Document()
        doc.add_heading('RE-WAREHOUSING OF ITEMS RECEIVED UNDER BOND TO BOND',0)
        doc.add_paragraph('OFFICE OF THE DEPUTY COMMISSIONER OF CUSTOMS')
        table=doc.add_table(rows=1, cols=7)
        hdr=table.rows[0].cells
        cols=['Sl No','BOE No','BOE Date','Description','Sub Bond No','Sub Bond Date','Cases']
        for i,c in enumerate(cols): hdr[i].text=c
        for idx,row in data.iterrows():
            r=table.add_row().cells
            vals=[str(idx+1),str(row.iloc[0]),str(row.iloc[1]),str(row.iloc[3]),str(row.iloc[4]),str(row.iloc[5]),str(row.iloc[6])]
            for i,v in enumerate(vals): r[i].text=v
        bio=BytesIO()
        doc.save(bio)
        bio.seek(0)
        return bio

    if st.button('Generate Report'):
        doc=create_doc(df)
        st.download_button('Download DOCX',doc,'RWC_Report.docx')
