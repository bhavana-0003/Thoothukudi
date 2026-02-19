import streamlit as st
import pytesseract
from PIL import Image
import cv2
import numpy as np
import pandas as pd
from fpdf import FPDF
import tempfile
import os
import base64
from datetime import datetime

# PDF handling with poppler
try:
    from pdf2image import convert_from_bytes
    PDF_SUPPORT = True
except:
    PDF_SUPPORT = False
    st.warning("PDF support not installed. Run: pip install pdf2image")

# Word handling
try:
    import docx
    DOCX_SUPPORT = True
except:
    DOCX_SUPPORT = False

# PowerPoint handling
try:
    from pptx import Presentation
    PPTX_SUPPORT = True
except:
    PPTX_SUPPORT = False

# Configure Tesseract path for Windows
pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# PAGE CONFIG MUST BE FIRST
st.set_page_config(
    page_title="HeritageScript",
    page_icon="📜",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Initialize session state for format selection if not exists
if 'selected_format' not in st.session_state:
    st.session_state['selected_format'] = None

# ==================== CUSTOM CSS ====================
st.markdown("""
<style>
    /* Import Google Fonts */
    @import url('https://fonts.googleapis.com/css2?family=Orbitron:wght@400;500;600;700&family=Rajdhani:wght@300;400;500;600&display=swap');
    
    /* HIDE ALL STREAMLIT BRANDING */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}
    .stDeployButton {display: none;}
    div[data-testid="stToolbar"] {display: none;}
    div[data-testid="stDecoration"] {display: none;}
    div[data-testid="stStatusWidget"] {display: none;}
    
    /* Global Styles - DARK THEME */
    .stApp {
        background: radial-gradient(circle at 10% 20%, rgba(120, 0, 0, 0.3) 0%, rgb(10, 0, 0) 90%);
        font-family: 'Rajdhani', sans-serif;
    }
    
    /* Main header */
    .main-header {
        background: linear-gradient(135deg, #330000 0%, #8B0000 50%, #330000 100%);
        padding: 1.5rem;
        border-radius: 16px;
        color: #ffcccc;
        text-align: center;
        box-shadow: 0 8px 25px rgba(139, 0, 0, 0.5);
        margin-bottom: 1.5rem;
        border: 1px solid #8B0000;
    }
    
    .main-header h1 {
        font-size: 2.8rem;
        font-weight: 700;
        margin-bottom: 0.3rem;
        font-family: 'Orbitron', sans-serif;
        background: linear-gradient(45deg, #ffcccc, #ff6b6b);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        letter-spacing: 3px;
    }
    
    .main-header p {
        font-size: 1rem;
        opacity: 0.95;
        color: #ffb6b6;
        letter-spacing: 1.5px;
    }
    
    /* Card styling */
    .custom-card {
        background: linear-gradient(145deg, #1a0000 0%, #2a0000 100%);
        padding: 1.5rem;
        border-radius: 16px;
        box-shadow: 0 8px 30px rgba(139, 0, 0, 0.4);
        transition: all 0.3s ease;
        margin-bottom: 1rem;
        border: 1px solid #8B0000;
        color: #ffcccc;
    }
    
    .custom-card h3 {
        color: #ff6b6b !important;
        border-bottom: 1px solid #8B0000;
        padding-bottom: 8px;
        font-family: 'Orbitron', sans-serif;
        font-size: 1.3rem;
        margin-bottom: 1rem;
    }
    
    /* Format buttons styling */
    div[data-testid="column"] .stButton > button {
        background: linear-gradient(135deg, #330000 0%, #4a0000 100%);
        color: #ffcccc;
        border: 2px solid #8B0000;
        padding: 0.6rem 0.5rem;
        border-radius: 30px;
        font-weight: 600;
        font-size: 0.9rem;
        transition: all 0.3s ease;
        font-family: 'Orbitron', sans-serif;
        letter-spacing: 1px;
    }
    
    div[data-testid="column"] .stButton > button:hover {
        background: linear-gradient(135deg, #8B0000 0%, #6a0000 100%);
        border-color: #ff4444;
        transform: translateY(-2px);
        box-shadow: 0 5px 15px rgba(255, 0, 0, 0.4);
    }
    
    /* Feature cards */
    .feature-grid {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 1rem;
        padding: 0.5rem 0;
        margin-bottom: 1rem;
    }
    
    .feature-card {
        background: linear-gradient(145deg, #1a0000 0%, #3a0000 100%);
        color: #ffcccc;
        padding: 1.2rem;
        border-radius: 12px;
        text-align: center;
        transition: all 0.3s ease;
        border: 1px solid #8B0000;
        box-shadow: 0 4px 15px rgba(139, 0, 0, 0.4);
    }
    
    .feature-card:hover {
        transform: translateY(-3px);
        border-color: #ff4444;
        box-shadow: 0 8px 25px rgba(255, 0, 0, 0.5);
    }
    
    .feature-card .emoji {
        font-size: 2rem;
        margin-bottom: 0.5rem;
    }
    
    .feature-card .title {
        font-size: 1rem;
        font-weight: 500;
        color: #ff9999;
        font-family: 'Orbitron', sans-serif;
    }
    
    /* Button styling */
    .stButton > button {
        background: linear-gradient(135deg, #8B0000 0%, #4a0000 100%);
        color: #ffcccc;
        border: 1px solid #ff4444;
        padding: 0.5rem 1.5rem;
        border-radius: 30px;
        font-weight: 500;
        font-size: 0.9rem;
        transition: all 0.3s ease;
        width: 100%;
        letter-spacing: 1px;
        font-family: 'Orbitron', sans-serif;
    }
    
    .stButton > button:hover {
        transform: translateY(-2px);
        box-shadow: 0 8px 25px rgba(255, 0, 0, 0.6);
        border-color: #ff8888;
        background: linear-gradient(135deg, #a00000 0%, #6a0000 100%);
    }
    
    /* File uploader styling */
    .stFileUploader {
        border: 2px dashed #8B0000;
        border-radius: 12px;
        padding: 1.5rem;
        background: rgba(20, 0, 0, 0.9);
        transition: all 0.3s ease;
    }
    
    .stFileUploader:hover {
        border-color: #ff4444;
        background: rgba(40, 0, 0, 0.95);
        box-shadow: 0 0 20px rgba(255, 0, 0, 0.2);
    }
    
    /* Text area styling */
    .stTextArea textarea {
        background: #1a0000 !important;
        border: 1px solid #8B0000 !important;
        border-radius: 10px;
        padding: 0.8rem;
        font-size: 0.9rem;
        color: #ffcccc !important;
    }
    
    .stTextArea textarea:focus {
        border-color: #ff4444 !important;
        box-shadow: 0 0 10px rgba(255, 0, 0, 0.3) !important;
    }
    
    /* Sidebar styling */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0a0000 0%, #1a0000 100%);
        border-right: 1px solid #8B0000;
    }
    
    .sidebar-header {
        background: linear-gradient(135deg, #8B0000 0%, #330000 100%);
        color: #ffcccc;
        padding: 1rem;
        border-radius: 10px;
        margin-bottom: 1rem;
        text-align: center;
        border: 1px solid #ff4444;
    }
    
    /* Select box styling */
    .stSelectbox label {
        color: #ff9999 !important;
        font-size: 0.85rem !important;
    }
    
    .stSelectbox div[data-baseweb="select"] {
        background: #1a0000 !important;
        border: 1px solid #8B0000 !important;
        color: #ffcccc !important;
        border-radius: 6px !important;
    }
    
    /* Checkbox styling */
    .stCheckbox label {
        color: #ff9999 !important;
        font-size: 0.85rem !important;
    }
    
    /* Stats cards */
    .stat-card {
        background: linear-gradient(145deg, #1a0000 0%, #2a0000 100%);
        padding: 1rem;
        border-radius: 10px;
        text-align: center;
        border: 1px solid #8B0000;
    }
    
    .stat-number {
        font-size: 1.8rem;
        font-weight: 700;
        background: linear-gradient(45deg, #ff9999, #ff4444);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin: 0;
        font-family: 'Orbitron', sans-serif;
    }
    
    .stat-label {
        color: #ff9999;
        font-size: 0.8rem;
        margin-top: 0.3rem;
        text-transform: uppercase;
        letter-spacing: 1px;
    }
    
    /* Preview section styling */
    .preview-container {
        background: linear-gradient(145deg, #1a1a1a 0%, #2a1a1a 100%);
        border: 1px solid #8B0000;
        border-radius: 12px;
        padding: 1rem;
        margin: 1rem 0;
    }
    
    /* Expander styling */
    .streamlit-expanderHeader {
        background: linear-gradient(145deg, #1a0000 0%, #2a0000 100%) !important;
        color: #ff9999 !important;
        border: 1px solid #8B0000 !important;
        border-radius: 8px !important;
        font-family: 'Orbitron', sans-serif !important;
    }
    
    .streamlit-expanderContent {
        background: linear-gradient(145deg, #1a1a1a 0%, #2a1a1a 100%) !important;
        border: 1px solid #8B0000 !important;
        border-top: none !important;
        border-radius: 0 0 8px 8px !important;
    }
    
    /* ===== STYLISH BULLETS FOR QUICK GUIDE ===== */
    .guide-item {
        display: flex;
        align-items: center;
        margin: 0.8rem 0;
        padding: 0.3rem 0.5rem;
        background: linear-gradient(90deg, rgba(139, 0, 0, 0.2) 0%, transparent 100%);
        border-radius: 30px;
        transition: all 0.3s ease;
    }
    
    .guide-item:hover {
        background: linear-gradient(90deg, rgba(139, 0, 0, 0.4) 0%, rgba(139, 0, 0, 0.1) 100%);
        transform: translateX(5px);
    }
    
    .bullet {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        width: 28px;
        height: 28px;
        background: linear-gradient(135deg, #8B0000 0%, #4a0000 100%);
        border: 1px solid #ff4444;
        border-radius: 50%;
        margin-right: 12px;
        color: #ffcccc;
        font-size: 0.8rem;
        font-weight: bold;
        box-shadow: 0 0 10px rgba(255, 0, 0, 0.3);
    }
    
    .guide-text {
        color: #ff9999;
        font-size: 0.85rem;
        font-weight: 500;
        letter-spacing: 0.5px;
    }
    
    .bullet-glow {
        animation: pulse 2s infinite;
    }
    
    @keyframes pulse {
        0% { box-shadow: 0 0 5px rgba(255, 0, 0, 0.3); }
        50% { box-shadow: 0 0 15px rgba(255, 0, 0, 0.7); }
        100% { box-shadow: 0 0 5px rgba(255, 0, 0, 0.3); }
    }
    
    /* Success/Info/Warning messages */
    .stInfo {
        background: linear-gradient(135deg, #1a1a4a 0%, #0a0a2a 100%) !important;
        color: #9999ff !important;
        border: 1px solid #4444ff !important;
        border-radius: 8px !important;
        font-size: 0.85rem !important;
    }
    
    .stSuccess {
        background: linear-gradient(135deg, #1a4a1a 0%, #0a2a0a 100%) !important;
        color: #ccffcc !important;
        border: 1px solid #00cc00 !important;
        border-radius: 8px !important;
    }
    
    .stWarning {
        background: linear-gradient(135deg, #4a4a1a 0%, #2a2a0a 100%) !important;
        color: #ffffcc !important;
        border: 1px solid #cccc00 !important;
        border-radius: 8px !important;
    }
    
    .stError {
        background: linear-gradient(135deg, #4a1a1a 0%, #2a0a0a 100%) !important;
        color: #ffcccc !important;
        border: 1px solid #cc0000 !important;
        border-radius: 8px !important;
    }
    
    /* Progress bar styling */
    .stProgress > div > div {
        background: linear-gradient(90deg, #8B0000, #ff4444) !important;
    }
    
    /* Download buttons */
    .stDownloadButton > button {
        background: linear-gradient(135deg, #8B0000 0%, #4a0000 100%);
        color: #ffcccc;
        border: 1px solid #ff4444;
        border-radius: 30px;
        font-family: 'Orbitron', sans-serif;
        font-size: 0.9rem;
    }
    
    /* Responsive */
    @media (max-width: 768px) {
        .feature-grid {
            grid-template-columns: repeat(2, 1fr);
        }
        .main-header h1 {
            font-size: 2rem;
        }
    }
</style>
""", unsafe_allow_html=True)

# ==================== HEADER WITH CLICKABLE BUTTONS ====================
st.markdown("""
<div class="main-header">
    <h1>📜 HERITAGESCRIPT</h1>
    <p>Document Digitization · Multi-Format Support</p>
    <div style="margin-top: 0.8rem; display: flex; justify-content: center; gap: 0.5rem; flex-wrap: wrap;">
""", unsafe_allow_html=True)

# Create columns for the format buttons
col_a, col_b, col_c, col_d = st.columns(4)

with col_a:
    if st.button("📄 PDF", key="pdf_btn", use_container_width=True):
        st.session_state['selected_format'] = 'pdf'

with col_b:
    if st.button("📝 DOCX", key="docx_btn", use_container_width=True):
        st.session_state['selected_format'] = 'docx'

with col_c:
    if st.button("📊 PPTX", key="pptx_btn", use_container_width=True):
        st.session_state['selected_format'] = 'pptx'

with col_d:
    if st.button("🖼️ IMAGES", key="img_btn", use_container_width=True):
        st.session_state['selected_format'] = 'image'

st.markdown('</div></div>', unsafe_allow_html=True)

# ==================== FEATURE GRID ====================
st.markdown("""
<div class="feature-grid">
    <div class="feature-card">
        <div class="emoji">📄</div>
        <div class="title">TEXT EXTRACTION</div>
    </div>
    <div class="feature-card">
        <div class="emoji">🌐</div>
        <div class="title">MULTI LINGUAL</div>
    </div>
    <div class="feature-card">
        <div class="emoji">🔧</div>
        <div class="title">PREPROCESSING</div>
    </div>
    <div class="feature-card">
        <div class="emoji">📥</div>
        <div class="title">PDF EXPORT</div>
    </div>
</div>
""", unsafe_allow_html=True)

# ==================== SIDEBAR ====================
with st.sidebar:
    st.markdown("""
    <div class="sidebar-header">
        <h3 style="margin:0; font-family: 'Orbitron', sans-serif;">⚙️ CONTROLS</h3>
        <p style="margin:0; color: #ff9999; font-size:0.8rem;">Settings & Tools</p>
    </div>
    """, unsafe_allow_html=True)
    
    language = st.selectbox(
        "🌐 LANGUAGE",
        ["English", "Tamil", "English + Tamil"],
        help="Select document language"
    )
    
    st.markdown("### 🛠️ PROCESSING")
    preprocessing = st.checkbox("🔧 ENHANCE IMAGE", True, help="Improve image quality for better OCR")
    
    if preprocessing:
        st.info("✓ Image enhancement active")
    
    st.markdown("---")
    
    # ===== STYLISH QUICK GUIDE WITH BULLETS =====
    st.markdown("""
    ### 📖 QUICK GUIDE
    <div style="background: #1a0000; padding: 1rem; border-radius: 12px; border: 1px solid #8B0000;">
        <div class="guide-item">
            <span class="bullet">1</span>
            <span class="guide-text">Choose format</span>
        </div>
        <div class="guide-item">
            <span class="bullet">2</span>
            <span class="guide-text">Upload document</span>
        </div>
        <div class="guide-item">
            <span class="bullet">3</span>
            <span class="guide-text">Extract text</span>
        </div>
        <div class="guide-item">
            <span class="bullet">4</span>
            <span class="guide-text">Export as PDF/TXT</span>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("### 📊 STATISTICS")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("""
        <div class="stat-card">
            <p class="stat-number">1.3k</p>
            <p class="stat-label">DOCUMENTS</p>
        </div>
        """, unsafe_allow_html=True)
    with col2:
        st.markdown("""
        <div class="stat-card">
            <p class="stat-number">95%</p>
            <p class="stat-label">ACCURACY</p>
        </div>
        """, unsafe_allow_html=True)

# ==================== MAIN CONTENT ====================
col1, col2 = st.columns(2, gap="medium")

with col1:
    st.markdown('<div class="custom-card">', unsafe_allow_html=True)
    st.markdown("### 📤 UPLOAD FILE")
    
    # Determine accepted file types based on selected format
    if st.session_state['selected_format'] == 'pdf':
        st.info("📄 PDF format selected - Upload PDF files")
        accepted_types = ["pdf"]
        accept_text = "PDF files only"
    elif st.session_state['selected_format'] == 'docx':
        st.info("📝 Word format selected - Upload DOCX files")
        accepted_types = ["docx"]
        accept_text = "DOCX files only"
    elif st.session_state['selected_format'] == 'pptx':
        st.info("📊 PowerPoint format selected - Upload PPTX files")
        accepted_types = ["pptx"]
        accept_text = "PPTX files only"
    elif st.session_state['selected_format'] == 'image':
        st.info("🖼️ Image format selected - Upload images")
        accepted_types = ["jpg", "jpeg", "png", "bmp", "tiff"]
        accept_text = "Image files (JPG, PNG, BMP, TIFF)"
    else:
        accepted_types = ["jpg", "jpeg", "png", "bmp", "tiff", "pdf", "docx", "pptx"]
        accept_text = "All supported formats"
        st.info("👆 Click a format button above to filter files")
    
    # File uploader
    uploaded_file = st.file_uploader(
        f"Choose {accept_text}...", 
        type=accepted_types,
        label_visibility="collapsed",
        key="file_uploader"
    )
    
    # ===== PREVIEW SECTION =====
    if uploaded_file is not None:
        file_ext = uploaded_file.name.split('.')[-1].lower()
        st.success(f"✅ Loaded: {uploaded_file.name}")
        
        # Create preview container
        with st.expander("📸 PREVIEW", expanded=True):
            col_preview1, col_preview2 = st.columns([1, 2])
            
            with col_preview1:
                st.markdown("**📁 FILE INFO**")
                st.markdown(f"📄 **Name:** {uploaded_file.name[:20]}...")
                st.markdown(f"📊 **Size:** {round(uploaded_file.size/1024, 1)} KB")
                st.markdown(f"📁 **Type:** {file_ext.upper()}")
                
            with col_preview2:
                # Preview based on file type
                if file_ext in ['jpg', 'jpeg', 'png', 'bmp', 'tiff']:
                    image = Image.open(uploaded_file)
                    st.image(image, caption="Image Preview", use_column_width=True)
                    st.session_state['image'] = image
                    st.session_state['file_type'] = 'image'
                    st.session_state['img_array'] = np.array(image)
                    
                elif file_ext == 'pdf':
                    if PDF_SUPPORT:
                        st.info("📄 PDF Preview - First page")
                        try:
                            # Save the file content for preview
                            pdf_bytes = uploaded_file.getvalue()
                            images = convert_from_bytes(
                                pdf_bytes,
                                poppler_path=r'C:\Users\bhava\poppler\Release-25.12.0-0\Library\bin',
                                first_page=1,
                                last_page=1
                            )
                            st.image(images[0], caption="PDF First Page", use_column_width=True)
                            st.session_state['pdf_images'] = images
                            st.session_state['file_type'] = 'pdf'
                        except Exception as e:
                            st.warning("PDF preview not available")
                    else:
                        st.markdown("📄 **PDF Document**")
                
                elif file_ext == 'docx':
                    st.markdown("📝 **Word Document**")
                    if DOCX_SUPPORT:
                        doc = docx.Document(uploaded_file)
                        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
                        preview_text = "\n".join(paragraphs[:3])
                        if preview_text:
                            st.text_area("Content Preview:", preview_text + "...", height=100)
                        else:
                            st.info("No text content in preview")
                        st.session_state['extracted_text'] = "\n".join(paragraphs)
                        st.session_state['file_type'] = 'docx'
                    else:
                        st.warning("Word support not available")
                
                elif file_ext == 'pptx':
                    st.markdown("📊 **PowerPoint Presentation**")
                    if PPTX_SUPPORT:
                        prs = Presentation(uploaded_file)
                        st.info(f"📊 {len(prs.slides)} slides detected")
                        st.session_state['file_type'] = 'pptx'
                        # Extract text for preview
                        all_text = []
                        for slide_num, slide in enumerate(prs.slides[:2]):  # First 2 slides only
                            slide_text = []
                            for shape in slide.shapes:
                                if hasattr(shape, "text") and shape.text.strip():
                                    slide_text.append(shape.text)
                            if slide_text:
                                all_text.append(f"Slide {slide_num + 1}:")
                                all_text.extend(slide_text[:2])
                        if all_text:
                            st.text_area("Preview:", "\n".join(all_text), height=100)
                    else:
                        st.warning("PowerPoint support not available")
        
        st.markdown("---")
    
    st.markdown('</div>', unsafe_allow_html=True)

with col2:
    st.markdown('<div class="custom-card">', unsafe_allow_html=True)
    st.markdown("### 📄 EXTRACTED TEXT")
    
    if uploaded_file is not None:
        if st.button("🔍 EXTRACT TEXT", use_container_width=True):
            file_type = st.session_state.get('file_type', '')
            
            # CASE 1: Image files - use OCR
            if file_type == 'image' and 'image' in st.session_state:
                with st.spinner("🔍 Running OCR..."):
                    image = st.session_state['image']
                    
                    # Convert PIL to OpenCV
                    img_array = np.array(image)
                    if len(img_array.shape) == 3:
                        img_cv = cv2.cvtColor(img_array, cv2.COLOR_RGB2BGR)
                    else:
                        img_cv = img_array
                    
                    # Preprocessing
                    if preprocessing:
                        gray = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
                        _, thresh = cv2.threshold(gray, 150, 255, cv2.THRESH_BINARY)
                        denoised = cv2.medianBlur(thresh, 1)
                        img_for_ocr = denoised
                    else:
                        img_for_ocr = img_cv
                    
                    # OCR
                    if language == "English":
                        lang = 'eng'
                    elif language == "Tamil":
                        lang = 'tam'
                    else:
                        lang = 'eng+tam'
                    
                    try:
                        extracted_text = pytesseract.image_to_string(img_for_ocr, lang=lang)
                        st.session_state['extracted_text'] = extracted_text
                    except Exception as e:
                        st.error(f"OCR failed: {str(e)}")
            
            # CASE 2: PDF files - OCR each page
            elif file_type == 'pdf' and 'pdf_images' in st.session_state:
                with st.spinner("📄 Running OCR on PDF pages..."):
                    all_text = []
                    progress_bar = st.progress(0)
                    for i, img in enumerate(st.session_state['pdf_images']):
                        progress_bar.progress((i + 1) / len(st.session_state['pdf_images']))
                        
                        # Convert PIL to OpenCV
                        img_array = np.array(img)
                        if len(img_array.shape) == 3:
                            img_cv = cv2.cvtColor(img_array, cv2.COLOR_RGB2BGR)
                        else:
                            img_cv = img_array
                        
                        # OCR
                        text = pytesseract.image_to_string(img_cv, lang='eng')
                        if text.strip():
                            all_text.append(f"--- Page {i + 1} ---\n{text}")
                    
                    extracted_text = "\n\n".join(all_text)
                    st.session_state['extracted_text'] = extracted_text
                    progress_bar.empty()
            
            # CASE 3: Word/PPT files - text already extracted
            elif file_type in ['docx', 'pptx'] and 'extracted_text' in st.session_state:
                pass  # Text already in session state
            
            # Show the extracted text
            if 'extracted_text' in st.session_state:
                edited_text = st.text_area("✏️ EDIT TEXT:", st.session_state['extracted_text'], height=300)
                st.session_state['extracted_text'] = edited_text
                
                # Statistics
                words = len(edited_text.split())
                chars = len(edited_text)
                lines = len(edited_text.split('\n'))
                
                st.markdown("### 📊 STATISTICS")
                stat1, stat2, stat3 = st.columns(3)
                with stat1:
                    st.markdown(f"""
                    <div class="stat-card">
                        <p class="stat-number">{words}</p>
                        <p class="stat-label">WORDS</p>
                    </div>
                    """, unsafe_allow_html=True)
                with stat2:
                    st.markdown(f"""
                    <div class="stat-card">
                        <p class="stat-number">{chars}</p>
                        <p class="stat-label">CHARS</p>
                    </div>
                    """, unsafe_allow_html=True)
                with stat3:
                    st.markdown(f"""
                    <div class="stat-card">
                        <p class="stat-number">{lines}</p>
                        <p class="stat-label">LINES</p>
                    </div>
                    """, unsafe_allow_html=True)
    
    # Download buttons
    if 'extracted_text' in st.session_state:
        st.markdown("---")
        st.markdown("### 💾 EXPORT")
        col_dl1, col_dl2 = st.columns(2)
        
        with col_dl1:
            st.download_button(
                label="📄 TXT",
                data=st.session_state['extracted_text'],
                file_name=f"document_{datetime.now().strftime('%Y%m%d')}.txt",
                mime="text/plain",
                use_container_width=True
            )
        
        with col_dl2:
            if st.button("📑 PDF", use_container_width=True):
                with st.spinner("Creating PDF..."):
                    pdf = FPDF()
                    pdf.add_page()
                    pdf.set_font("Arial", size=11)
                    
                    for line in st.session_state['extracted_text'].split('\n')[:50]:
                        pdf.cell(200, 8, txt=line[:60], ln=1)
                    
                    pdf_path = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf').name
                    pdf.output(pdf_path)
                    
                    with open(pdf_path, 'rb') as f:
                        pdf_bytes = f.read()
                    
                    st.download_button(
                        label="📥 DOWNLOAD PDF",
                        data=pdf_bytes,
                        file_name=f"document_{datetime.now().strftime('%Y%m%d')}.pdf",
                        mime="application/pdf",
                        use_container_width=True
                    )
                    
                    os.unlink(pdf_path)
    
    st.markdown('</div>', unsafe_allow_html=True)

# ==================== BETTER FOOTER ====================
st.markdown("""
<div style="
    background: linear-gradient(90deg, #1a0000 0%, #2a0000 50%, #1a0000 100%);
    padding: 1.2rem;
    margin-top: 2.5rem;
    border-top: 2px solid #8B0000;
    border-bottom: 1px solid #330000;
    text-align: center;
    box-shadow: 0 -5px 15px rgba(139, 0, 0, 0.3);
">
    <div style="margin-bottom: 0.5rem;">
        <span style="color: #ff9999; font-family: 'Orbitron', sans-serif; font-size: 0.9rem; letter-spacing: 2px;">HERITAGESCRIPT</span>
    </div>
    <div style="color: #ffb6b6; font-size: 0.75rem; margin-bottom: 0.5rem;">
        Document Digitization · OCR Technology
    </div>
    <div style="color: #8B0000; font-size: 0.7rem; border-top: 1px solid #330000; padding-top: 0.5rem; margin-top: 0.5rem;">
        © 2026 · All Rights Reserved
    </div>
</div>
""", unsafe_allow_html=True)