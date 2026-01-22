import streamlit as st
import os
import json
from generator import generate_vba_from_content

# Page Config
st.set_page_config(
    page_title="Magic PPT Generator",
    page_icon="✨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- CSS STYLING (Sage Green theme) ---
st.markdown("""
<style>
    /* Main Background */
    .stApp {
        background-color: #FAFAFA;
    }
    
    /* Headers */
    h1, h2, h3 {
        color: #3C3C3C;
        font-family: 'Georgia', serif;
    }
    
    /* Primary Buttons */
    .stButton > button {
        background-color: #739373;
        color: white;
        border-radius: 8px;
        border: none;
        padding: 10px 24px;
        font-weight: bold;
    }
    .stButton > button:hover {
        background-color: #5A755A;
        color: white;
    }
    
    /* Text Areas */
    .stTextArea textarea {
        border-radius: 10px;
        border: 1px solid #D1D1D1;
    }
</style>
""", unsafe_allow_html=True)

# --- SIDEBAR ---
with st.sidebar:
    st.title("⚙️ Configuration")
    
    # API Key
    api_key = st.text_input("Groq API Key", type="password", help="Enter your gsk_... key here")
    if not api_key:
        # Check env var fallback
        api_key = os.environ.get("GROQ_API_KEY", "")
        if api_key:
            st.success("API Key loaded from Environment")
    
    # Preset Loader
    st.subheader("Design Style")
    
    preset_dir = os.path.join(os.path.dirname(__file__), "presets")
    preset_files = [f for f in os.listdir(preset_dir) if f.endswith(".json")]
    
    selected_preset_file = st.selectbox("Choose a Theme", preset_files, index=0)
    
    # Load Preset
    preset_path = os.path.join(preset_dir, selected_preset_file)
    with open(preset_path, 'r', encoding='utf-8') as f:
        preset_data = json.load(f)
        
    st.caption(f"_{preset_data.get('description', '')}_")

# --- MAIN AREA ---
st.title("✨ Magic PPT Generator")
st.markdown("Transform your text briefs into **Premium PowerPoint Scripts** instantly.")

# Input
brief_input = st.text_area("Paste your Content Brief / Outline here:", height=300, 
    placeholder="# Project Strategy\n\n## Introduction\nWe aim to...")

col1, col2 = st.columns([1, 4])

with col1:
    generate_btn = st.button("🚀 Generate PPT", use_container_width=True)

if generate_btn:
    if not brief_input:
        st.error("Please enter a brief first!")
    elif not api_key:
        st.error("Please provide a Groq API Key in the sidebar!")
    else:
        with st.spinner("🤖 AI is designing your slides... (This takes about 10s)"):
            success, result = generate_vba_from_content(brief_input, preset_data, api_key)
            
        if success:
            st.success(f"✅ Presentation Generated Successfully!")
            st.balloons()
            
            # Download Button
            st.download_button(
                label="📥 Download VBA Script (.vba)",
                data=result,
                file_name="generated_presentation.vba",
                mime="text/plain",
            )
            
            # Instruction Card
            st.info("""
            **How to use this file:**
            1. Open PowerPoint.
            2. Press `Alt + F11` to open the VBA Editor.
            3. Go to `Insert > Module`.
            4. Paste the downloaded code.
            5. Press `F5` to run `CreateGeneratedPresentation`.
            """)
        else:
            st.error(result)
