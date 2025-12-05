import streamlit as st
import os
import asyncio
from hvdc_coder import HVdCDreamCoder

st.title("🌙 HVdC Dream Coding Tool")
st.write("Upload PDF files → Analyze → Download Excel")

uploaded_files = st.file_uploader(
    "Upload one or multiple PDF files:",
    type=["pdf"],
    accept_multiple_files=True
)

if st.button("Start Processing") and uploaded_files:
    with st.spinner("Processing... Please wait ⏳"):
        input_folder = "pdf_files"
        os.makedirs(input_folder, exist_ok=True)

        # Save uploaded PDFs
        for f in uploaded_files:
            with open(os.path.join(input_folder, f.name), "wb") as out:
                out.write(f.read())

        coder = HVdCDreamCoder(input_folder=input_folder)
        results = asyncio.run(coder.process_all_pdfs_async(
            [f.name for f in uploaded_files]
        ))

        if results:
            coder.export_to_excel(results)
            with open("hvdc_coded_dreams.xlsx", "rb") as excel:
                st.download_button(
                    "📥 Download Excel File",
                    excel,
                    "hvdc_coded_dreams.xlsx"
                )
            st.success("Done! 🎉")
        else:
            st.error("No dream content found.")
