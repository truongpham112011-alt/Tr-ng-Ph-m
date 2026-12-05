import streamlit as st
from google import genai
from PIL import Image

# Tiêu đề ứng dụng trên điện thoại/web
st.set_page_config(page_title="Trợ lý Xuân Trường", page_icon="🤖")

st.title("🤖 Trợ lý Xuân Trường")
st.write("Học tập thông minh, giải bài tập nhanh chóng cùng bạn!")

# Nhập API Key trực tiếp trên giao diện web (hoặc cấu hình sẵn)
api_key = st.text_input("Nhập Google Gemini API Key của bạn:", type="password")

if api_key:
    try:
        client = genai.Client(api_key=api_key)
        
        # Khởi tạo lịch sử chat
        if "messages" not in st.session_state:
            st.session_state.messages = []

        # Hiển thị lịch sử chat cũ
        for message in st.session_state.messages:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])

        # Tải ảnh đề bài (Tùy chọn)
        uploaded_file = st.file_uploader("📁 Chọn ảnh đề bài (nếu có)", type=["png", "jpg", "jpeg"])

        # Ô nhập tin nhắn chat
        if prompt := st.chat_input("Nhập câu hỏi hoặc yêu cầu của bạn..."):
            st.session_state.messages.append({"role": "user", "content": prompt})
            with st.chat_message("user"):
                st.markdown(prompt)

            with st.chat_message("assistant"):
                with st.spinner("Xuân Trường đang suy nghĩ..."):
                    try:
                        contents = [prompt]
                        if uploaded_file:
                            image = Image.open(uploaded_file)
                            contents.append(image)

                        response = client.models.generate_content(
                            model='gemini-3.5-flash-lite',
                            contents=contents,
                        )
                        reply = response.text
                        st.markdown(reply)
                        st.session_state.messages.append({"role": "assistant", "content": reply})
                    except Exception as e:
                        st.error(f"Đã có lỗi xảy ra: {e}")

    except Exception as e:
        st.error(f"API Key không hợp lệ: {e}")
else:
    st.info("💡 Vui lòng nhập Google Gemini API Key của bạn ở ô phía trên để bắt đầu sử dụng.")