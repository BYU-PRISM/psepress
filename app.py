"""Public PSE Press author tools."""
import hashlib
import zipfile

import streamlit as st

from conference_templates import CATALOG, ROOT, latex_archive, word_template
from manuscript import (
    approved_keywords, convert_manuscript, default_tex_choice, merge_keywords,
    parse_keyword_text, visible_tex_members,
)


@st.cache_data(show_spinner=False)
def download_archive(selection: str, revision: tuple[int, ...]) -> bytes:
    return latex_archive(selection)


st.set_page_config(page_title="LaTeX Templates & LaTeX to Word", page_icon="📄")
left, right = st.columns([5, 1], vertical_alignment="center")
left.image(str(ROOT / "systems-control-transactions.png"), width=200)
right.image(str(ROOT / "pse-press.png"), width=64)
st.title("LaTeX Templates & LaTeX to Word")
st.write(
    "Download LaTeX templates for your Journal or Conference, or convert a LaTeX project "
    "archive into a Word manuscript while preserving the PSE Press structure."
)
selection = st.selectbox("Conference", list(CATALOG), format_func=lambda key: CATALOG[key]["label"])
item = CATALOG[selection]
st.caption(f"{item['name']} · {item['location']}")
if not word_template(selection).is_file():
    st.error("The selected Word template is unavailable. Please contact PSE Press.")
    st.stop()
sources = [ROOT / "PSEkeywords.txt", ROOT / "conferences.json", *(ROOT / "latex_template").rglob("*")]
st.download_button(
    "Download LaTeX template (.zip)",
    download_archive(selection, tuple(path.stat().st_mtime_ns for path in sources)),
    file_name=f"{selection}-latex.zip", mime="application/zip",
)

st.subheader("Recommended workflow")
st.markdown(
    "1. Prepare your manuscript with the selected template locally or on Overleaf.\n"
    "2. Generate a PDF and preview the results. Note the layout may change when converted to Word.\n"
    "3. Convert the LaTeX project ZIP to Word below.\n"
    "4. Check the formatting in Word, especially equations, wide tables and page breaks.\n"
    "5. Submit the **.docx file** to the conference system."
)
st.divider()
st.subheader("Convert LaTeX to Word")
st.write("Include the main .tex file, any included sources, bibliography and figures. Keep the original folders.")
uploaded = st.file_uploader("LaTeX project (.zip)", type=["zip"])
if uploaded is None:
    st.session_state.pop("result", None)
    st.stop()

data = uploaded.getvalue()
try:
    members = visible_tex_members(data)
except zipfile.BadZipFile:
    st.error("Choose a valid ZIP archive.")
    st.stop()
if not members:
    st.error("No .tex files were found in this archive.")
    st.stop()

source = st.selectbox("TeX file to convert", members, index=members.index(default_tex_choice(members)))
override = st.checkbox("Replace manuscript keywords")
keywords = []
if override:
    choices = st.multiselect("Recommended keywords", approved_keywords())
    extra = st.text_area("Other keywords", placeholder="Separate keywords with commas or new lines")
    keywords = merge_keywords(choices, parse_keyword_text(extra))

request = (hashlib.sha256(data).digest(), source, selection, override, keywords)
if st.session_state.get("result", (None,))[0] != request:
    st.session_state.pop("result", None)
if st.button("Convert to Word", type="primary"):
    st.session_state.pop("result", None)
    if override and not keywords:
        st.error("Add at least one keyword or uncheck the replacement option.")
        st.stop()
    with st.spinner("Converting your manuscript…"):
        try:
            output, name = convert_manuscript(data, source, keywords, selection)
        except Exception as exc:
            st.error(f"Conversion failed. {exc}")
        else:
            st.session_state.result = (request, output, name)

if "result" in st.session_state:
    _, output, name = st.session_state.result
    st.success(f"Your Word document for {item['label']} is ready.")
    st.download_button(
        "Download Word document", output, file_name=name,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
