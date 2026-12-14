import io
import re
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Route Summary Master Pro", layout="wide")
st.title("🚌 Monthly Route Summary Automator Pro")


def clean_str(val):
    """Normalize string inputs by stripping extra spaces and converting to uppercase."""
    if pd.isna(val):
        return ""
    cleaned = re.sub(r"\s+", " ", str(val)).strip().upper()
    return cleaned


def clean_page_val(val):
    """Convert page values to int/float numbers when numeric; keep text only if non-numeric."""
    if val is None or pd.isna(val):
        return None

    if isinstance(val,
