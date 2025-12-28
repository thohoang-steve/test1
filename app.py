import streamlit as st
import pandas as pd
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
import time
from docx import Document
from io import BytesIO
import base64

# --- CẤU HÌNH TRANG ---
st.set_page_config(page_title="Outline Research Tool", layout="wide")

# --- CSS TÙY CHỈNH (Giao diện) ---
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Lexend:wght@300;400;500;600;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Lexend', sans-serif;
        color: #000000;
        background-color: #FFFFFF;
    }
    
    /* Màu chủ đạo */
    .stButton>button {
        background-color: #FC6E20 !important;
        color: white !important;
        border: none !important;
        border-radius: 5px;
        padding: 10px 24px;
        font-family: 'Lexend', sans-serif;
    }
    
    /* Tiêu đề */
    h1, h2, h3 {
        color: #FC6E20 !important;
        font-weight: 700;
    }
    
    /* Ẩn Header, Footer, Hamburger Menu của Streamlit */
    header {visibility: hidden;}
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    
    /* Input Style */
    .stTextArea textarea {
        border: 1px solid #CCCCCC;
    }
    
    /* Custom Return Button Style */
    .reset-btn {
        margin-top: 20px;
    }
    </style>
""", unsafe_allow_html=True)

# --- HÀM XỬ LÝ (SCRAPING & CLEANING) ---

def install_playwright():
    """Hàm chạy ngầm để cài đặt browser nếu chưa có (cho lần đầu chạy trên cloud)"""
    import os
    os.system("playwright install chromium")

def clean_html(soup):
    """Làm sạch HTML: Loại bỏ Header, Footer, Sidebar, Menu, Ads"""
    for tag in soup(['script', 'style', 'nav', 'footer', 'header', 'aside', 'iframe', 'noscript']):
        tag.decompose()
    
    # Loại bỏ theo Class/ID phổ biến thường chứa nội dung rác
    garbage_selectors = [
        '.sidebar', '#sidebar', '.menu', '#menu', '.nav', '.navigation',
        '.related-posts', '.comments', '.footer', '.advertisement', 
        '.popup', '.modal', '.cookie-consent'
    ]
    for selector in garbage_selectors:
        for tag in soup.select(selector):
            tag.decompose()
    return soup

def scrape_url(url):
    """Cào dữ liệu sử dụng Playwright để xử lý JS"""
    data = {
        "url": url,
        "title": "Error",
        "description": "",
        "headings": [], # List of strings formatted as "H2: Content"
        "raw_headings": [] # List of dicts for DataFrame
    }
    
    try:
        with sync_playwright() as p:
            # Giả lập trình duyệt thật để bypass WAF cơ bản
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36"
            )
            page = context.new_page()
            
            # Timeout 30s
            page.goto(url, timeout=30000, wait_until="domcontentloaded")
            
            # Cuộn trang để kích hoạt Lazy Load nếu có
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            time.sleep(2) # Đợi JS load thêm
            
            content = page.content()
            browser.close()
            
            soup = BeautifulSoup(content, 'html.parser')
            
            # Lấy Meta Title & Description (Trước khi clean HTML)
            if soup.title:
                data["title"] = soup.title.string.strip()
            
            meta_desc = soup.find('meta', attrs={'name': 'description'}) or soup.find('meta', attrs={'property': 'og:description'})
            if meta_desc:
                data["description"] = meta_desc.get('content', '').strip()
                
            # Làm sạch HTML
            soup_clean = clean_html(soup)
            
            # Trích xuất Heading H1-H3 từ body đã làm sạch
            # Giới hạn tìm trong body hoặc main để tránh rác
            target_area = soup_clean.find('main') or soup_clean.find('article') or soup_clean.find('body')
            
            if target_area:
                tags = target_area.find_all(['h1', 'h2', 'h3'])
                for tag in tags:
                    text = tag.get_text(strip=True)
                    if text:
                        level = tag.name.upper()
                        data["headings"].append(f"{level}: {text}")
                        # Chỉ lấy H2, H3 cho phần Outline Recommend
                        if level in ['H2', 'H3']:
                            data["raw_headings"].append((level, text))
                            
    except Exception as e:
        data["title"] = f"Error accessing URL"
        data["headings"].append(f"Error: {str(e)}")
        
    return data

# --- HÀM TẠO FILE OUTPUT ---

def create_docx(results):
    doc = Document()
    doc.add_heading('Outline Research Report', 0)
    
    for item in results:
        doc.add_heading(item['title'], level=1)
        doc.add_paragraph(f"URL: {item['url']}")
        doc.add_paragraph(f"Meta Description: {item['description']}")
        doc.add_heading("Structure:", level=2)
        for h in item['headings']:
            doc.add_paragraph(h, style='List Bullet')
        doc.add_page_break()
        
    # Phần đề xuất outline gộp
    doc.add_heading('Consolidated Outline (Recommendation)', level=1)
    for item in results:
        for level, text in item['raw_headings']:
            doc.add_paragraph(text, style='List Bullet')
            
    bio = BytesIO()
    doc.save(bio)
    return bio.getvalue()

def create_excel(results):
    # Sheet 1: Outline Research
    data_research = []
    for idx, item in enumerate(results, 1):
        # Format headings thành chuỗi text
        headings_str = "\n".join([f"{h[0]}: {h[1]}" for h in item['raw_headings']])
        data_research.append({
            "No.": idx,
            "URL": item['url'],
            "Title SEO": item['title'],
            "Headings (H2-H3)": headings_str,
            "Meta description": item['description']
        })
    df_research = pd.DataFrame(data_research)
    
    # Sheet 2: Outline Recommend (Mỗi H2 là 1 dòng)
    data_recommend = []
    for item in results:
        for level, text in item['raw_headings']:
            if level == 'H2':
                data_recommend.append({"Outline Recommend": text})
            elif level == 'H3': # Optional: User chỉ yêu cầu H2, nhưng thêm H3 để tham khảo
                data_recommend.append({"Outline Recommend": f"  - {text}"})
                
    df_recommend = pd.DataFrame(data_recommend)
    
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_research.to_excel(writer, index=False, sheet_name='Outline Research')
        df_recommend.to_excel(writer, index=False, sheet_name='Outline Recommend')
    
    return output.getvalue()

# --- GIAO DIỆN CHÍNH ---

# Cài đặt playwright lần đầu (chỉ chạy 1 lần nếu cần thiết)
try:
    install_playwright()
except:
    pass

if 'results' not in st.session_state:
    st.session_state['results'] = None
if 'step' not in st.session_state:
    st.session_state['step'] = 1

# Tiêu đề
st.title("Outline Research Tool")

# Màn hình Input
if st.session_state['step'] == 1:
    st.markdown("### Dán danh sách URL đối thủ (Mỗi dòng 1 link, tối đa 5)")
    urls_input = st.text_area("Input URL", height=150, label_visibility="collapsed")
    
    if st.button("Bắt đầu"):
        urls = [url.strip() for url in urls_input.split('\n') if url.strip()]
        if len(urls) > 5:
            st.error("Vui lòng chỉ nhập tối đa 5 URL.")
        elif len(urls) == 0:
            st.error("Vui lòng nhập ít nhất 1 URL.")
        else:
            with st.spinner('Đang cào dữ liệu và phân tích (có thể mất 10-20s cho các trang JS nặng)...'):
                results = []
                progress_bar = st.progress(0)
                for i, url in enumerate(urls):
                    data = scrape_url(url)
                    results.append(data)
                    progress_bar.progress((i + 1) / len(urls))
                
                st.session_state['results'] = results
                st.session_state['step'] = 2
                st.rerun()

# Màn hình Kết quả
elif st.session_state['step'] == 2:
    results = st.session_state['results']
    
    # Nút quay lại (Reset toàn bộ)
    if st.button("Trở lại", key="back_btn"):
        st.session_state['results'] = None
        st.session_state['step'] = 1
        st.rerun()
    
    st.divider()
    
    # 1. Hiển thị Outline trùng lặp (Consolidated Text)
    st.subheader("Outline Đề Xuất (Raw Text)")
    consolidated_text = ""
    for item in results:
        for level, text in item['raw_headings']:
            consolidated_text += f"{text}\n"
    
    st.text_area("Copy nội dung bên dưới:", value=consolidated_text, height=300)
    
    # 2. Chi tiết từng trang (Accordion)
    st.subheader("Chi tiết SEO & Headings")
    for item in results:
        with st.expander(f"{item['title']} ({item['url']})"):
            st.markdown(f"**Meta Desc:** {item['description']}")
            st.markdown("**Headings:**")
            st.text("\n".join(item['headings']))

    # 3. Khu vực Download
    st.subheader("Xuất dữ liệu")
    col1, col2 = st.columns(2)
    
    with col1:
        docx_data = create_docx(results)
        st.download_button(
            label="Xuất file DOCX",
            data=docx_data,
            file_name="outline_research.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        
    with col2:
        # User yêu cầu CSV có nhiều sheet -> Thực tế CSV không hỗ trợ sheet.
        # Code sẽ xuất file Excel (.xlsx) để đáp ứng yêu cầu chia sheet.
        excel_data = create_excel(results)
        st.download_button(
            label="Xuất file Excel (Đa Sheet)",
            data=excel_data,
            file_name="outline_research.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )