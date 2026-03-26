import streamlit as st
from google import genai
from pptx import Presentation
import json
import io
import re

# --- 1. 建立 PPT 的核心函式 ---
def create_ppt(topic, slides_data):
    prs = Presentation()
    
    # 建立標題投影片 (第一頁)
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    
    title.text = topic
    # 預設署名
    subtitle.text = "製作：__蘇漢哲__老師\n(由 AI 輔助生成)"

    # 建立內容投影片
    bullet_slide_layout = prs.slide_layouts[1]
    for slide_info in slides_data:
        slide = prs.slides.add_slide(bullet_slide_layout)
        shapes = slide.shapes
        
        title_shape = shapes.title
        body_shape = shapes.placeholders[1]
        
        title_shape.text = slide_info.get("title", "無標題")
        tf = body_shape.text_frame
        tf.text = slide_info.get("content", "")

    # 將簡報寫入記憶體以便下載
    ppt_stream = io.BytesIO()
    prs.save(ppt_stream)
    ppt_stream.seek(0)
    
    return ppt_stream

# --- 2. 呼叫 Gemini 產生簡報內容的函式 ---
def generate_presentation_content(topic, api_key):
    # 依照新版官方文件初始化 Client
    client = genai.Client(api_key=api_key)
    
    prompt = f"""
    請為主題「{topic}」製作一份簡報大綱與內容。
    請嚴格使用 JSON 陣列格式回覆，不要包含任何其他說明文字、不要加上 markdown 的 ```json 標籤。
    每個物件必須包含兩個鍵值：
    - "title": 投影片的標題
    - "content": 投影片的內容 (請使用條列式重點，各重點間用換行符號 \\n 分隔)
    
    範例格式：
    [
      {{"title": "第一頁標題", "content": "重點一\\n重點二"}},
      {{"title": "第二頁標題", "content": "重點一\\n重點二"}}
    ]
    """
    
    try:
        # 使用你指定的新模型 gemini-3.1-flash-lite-preview 進行呼叫
        response = client.models.generate_content(
            model="gemini-3.1-flash-lite-preview",
            contents=prompt
        )
        text = response.text
        
        # 清理可能殘留的 markdown 標籤，確保純 JSON 格式
        text = re.sub(r"```json\n?", "", text)
        text = re.sub(r"```\n?", "", text)
        
        # 將 JSON 字串解析為 Python 字典列表
        slides_data = json.loads(text)
        return slides_data
    except Exception as e:
        st.error(f"AI 生成內容時發生錯誤：{e}")
        # 若發生錯誤，嘗試印出原始文字方便除錯
        if 'text' in locals():
            st.write("原始回傳內容：", text)
        return None

# --- 3. Streamlit 網頁介面 ---
st.set_page_config(page_title="AI 簡報自動生成器", page_icon="📊")

st.title("📊 AI 簡報自動生成器")
st.markdown("輸入主題，一鍵讓 AI 幫你寫好內容並排版成 PPTX 下載！")

# 側邊欄：設定 API Key
with st.sidebar:
    st.header("⚙️ 設定")
    api_key = st.text_input("請輸入你的 Google Gemini API Key：", type="password")
    st.markdown("[取得 Gemini API Key](https://aistudio.google.com/app/apikey)")

# 主畫面：接收主題輸入
topic = st.text_input(
    "請輸入簡報主題：", 
    value="生活中的數學：畢氏定理的應用"
)

# 生成按鈕
if st.button("🚀 產生簡報", type="primary"):
    if not api_key:
        st.warning("請先在左側欄位輸入 Gemini API Key！")
    elif not topic:
        st.warning("請輸入簡報主題！")
    else:
        with st.spinner("🧠 AI 正在努力撰寫簡報內容中，請稍候..."):
            # 1. 生成內容
            slides_data = generate_presentation_content(topic, api_key)
            
            if slides_data:
                # 2. 製作 PPT
                ppt_file = create_ppt(topic, slides_data)
                
                st.success("🎉 簡報生成完畢！")
                
                # 預覽產生的大綱
                with st.expander("點此預覽簡報大綱"):
                    for i, slide in enumerate(slides_data):
                        st.markdown(f"**第 {i+1} 頁：{slide.get('title')}**")
                        st.text(slide.get('content'))
                
                # 3. 提供下載按鈕
                st.download_button(
                    label="📥 點擊下載 PPTX 檔案",
                    data=ppt_file,
                    file_name=f"{topic}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )