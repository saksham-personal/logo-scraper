"""
Streamlit UI — Logo Scraper Dashboard.
Enter comma-separated company names, launch interactive browser scraping,
then download Excel with embedded logo images.

Run with: streamlit run app.py
"""

import json
import os
import subprocess
import sys

import streamlit as st
from exporter import export_with_images

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
SELECTIONS_FILE = os.path.join(PROJECT_DIR, "selections.json")

st.set_page_config(page_title="Logo Scraper", layout="wide")
st.title("Logo Scraper")

# --- Sidebar: Query input ---
with st.sidebar:
    st.subheader("Queries")
    queries_input = st.text_area(
        "Company names (comma-separated)",
        placeholder="dettol, car, apple",
        height=100,
    )
    export_name = st.text_input("Output filename", value="logos.xlsx")

    if st.button("Start Scraping", type="primary"):
        raw_queries = queries_input.replace(",", "\n")
        queries = [q.strip() for q in raw_queries.split("\n") if q.strip()]
        if not queries:
            st.error("Enter at least one company name.")
        else:
            if os.path.exists(SELECTIONS_FILE):
                try:
                    os.remove(SELECTIONS_FILE)
                except OSError:
                    pass
            st.session_state["queries"] = queries
            st.session_state["phase"] = "scraping"

# --- Scraping phase ---
if st.session_state.get("phase") == "scraping":
    queries = st.session_state["queries"]
    st.info(f"Opening browser for {len(queries)} queries: {', '.join(queries)}")
    st.warning("Select images in the browser window, then click **DONE** for each query.")

    with st.spinner("Waiting for you to finish selecting in the browser..."):
        result = subprocess.run(
            [sys.executable, "scraper.py", "\n".join(queries)],
            capture_output=True,
            text=True,
            cwd=PROJECT_DIR,
            timeout=600,  # 10 min max
        )

    if result.returncode != 0:
        st.error(f"Scraper error:\n```\n{result.stderr}\n```")
        st.session_state["phase"] = None
    elif os.path.exists(SELECTIONS_FILE):
        st.session_state["phase"] = "exporting"
        st.rerun()
    else:
        st.error("No selections file found. Did you click Done in the browser?")
        st.session_state["phase"] = None

# --- Export phase ---
if st.session_state.get("phase") == "exporting":
    with open(SELECTIONS_FILE, "r", encoding="utf-8") as f:
        selections = json.load(f)

    total = sum(len(imgs) for imgs in selections.values())
    st.success(f"Selections loaded: {total} image(s) across {len(selections)} queries.")

    # Show summary
    for query, imgs in selections.items():
        st.write(f"**{query}**: {len(imgs)} selected")

    with st.spinner("Downloading images and generating Excel..."):
        filepath = export_with_images(selections, filename=os.path.join(PROJECT_DIR, export_name))

    st.success(f"Excel generated: {export_name}")

    with open(filepath, "rb") as f:
        st.download_button(
            label="Download Excel",
            data=f,
            file_name=export_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    # Cleanup
    st.session_state["phase"] = "done"

# --- Idle state ---
if st.session_state.get("phase") in (None, "done"):
    if st.session_state.get("phase") == "done":
        st.balloons()
    else:
        st.info("Enter company names in the sidebar and click **Start Scraping** to begin.")
