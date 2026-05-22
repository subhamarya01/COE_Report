import streamlit as st
import pandas as pd
import re
from pptx import Presentation

st.set_page_config(page_title="Demo Report Builder", layout="wide")
st.title("Demo Report Builder")

excel_file = st.file_uploader("Upload Excel file", type=["xlsx", "xls"])
pptx_file = st.file_uploader("Upload PowerPoint file", type=["pptx"])
text_file = st.file_uploader("Upload transcript text file", type=["txt"])

if st.button("Generate Demo Report"):
    if not excel_file or not pptx_file or not text_file:
        st.error("Please upload all 3 files.")
    else:
        df = pd.read_excel(excel_file)
        prs = Presentation(pptx_file)

        ppt_text = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    ppt_text.append(shape.text)

        transcript = text_file.read().decode("utf-8", errors="ignore")
        nums = re.findall(r"\d+(?:\.\d+)?", transcript)
        first_num = nums[0] if nums else "Not found"

        st.subheader("Report Preview")
        st.write("Customer:", df.iloc[0].get("Customer", ""))
        st.write("Project Value:", df.iloc[0].get("ProjectValue", ""))
        st.write("Utilization:", df.iloc[0].get("Utilization", ""))
        st.write("PPT Summary:", " ".join(ppt_text)[:200])
        st.write("First Number in Transcript:", first_num)