import streamlit as st
from google import genai
from google.genai import types
from PIL import Image

st.set_page_config(page_title="Trợ lý Xuân Trường", page_icon="🤖")

st.title("🤖 Trợ lý Xuân Trường")
st.write("Học tập thông minh, giải bài tập nhanh chóng cùng bạn!")

# Ô nhập API Key bảo mật trên giao diện web
api_key = st.text_input("Nhập Google Gemini API Key của bạn:", type="password")

if api_key:
    try:
        # Khởi tạo client dựa trên API Key người dùng vừa nhập
        if "client" not in st.session_state or st.session_state.get("last_api_key") != api_key:
            st.session_state.client = genai.Client(api_key=api_key)
            st.session_state.last_api_key = api_key
            st.session_state.pop("chat_session", None) # Làm mới phiên chat nếu đổi key

        system_prompt = (
            "Bạn tên là Xuân Trường. Bạn được tạo ra và phát triển bởi Xuân Trường. "
            "Bạn là một trợ lý AI học tập thông minh, thân thiện và tự nhiên. "
            "Khi được hỏi tên hoặc nguồn gốc, hãy luôn khẳng định bạn là Xuân Trường do Xuân Trường tạo ra. "
            "Ghi nhớ ngữ cảnh các câu hỏi trước để trò chuyện liền mạch và giải thích chi tiết."
        )

        # Khởi tạo phiên chat có nhớ lịch sử
        if "chat_session" not in st.session_state:
            st.session_state.chat_session = st.session_state.client.chats.create(
                model="gemini-3.5-flash-lite",
                config=types.GenerateContentConfig(
                    system_instruction=system_prompt,
                    max_output_tokens=8192,
                )
            )

        # Hiển thị lịch sử trò chuyện
        for message in st.session_state.chat_session.get_history():
            role = "user" if message.role == "user" else "assistant"
            with st.chat_message(role):
                for part in message.parts:
                    if part.text:
                        st.markdown(part.text)

        # Tải ảnh đề bài (Tùy chọn)
        uploaded_file = st.file_uploader("📁 Chọn ảnh đề bài (nếu có)", type=["png", "jpg", "jpeg"])

        # Ô nhập tin nhắn
        if prompt := st.chat_input("Nhập câu hỏi hoặc yêu cầu của bạn..."):
            with st.chat_message("user"):
                st.markdown(prompt)

            with st.chat_message("assistant"):
                try:
                    contents = [prompt]
                    if uploaded_file:
                        image = Image.open(uploaded_file)
                        contents.append(image)

                    # Hiệu ứng chữ chạy mượt mà từng chữ
                    def stream_response():
                        response = st.session_state.chat_session.send_message_stream(contents)
                        for chunk in response:
                            if chunk.text:
                                yield chunk.text

                    st.write_stream(stream_response)
                except Exception as e:
                    st.error(f"Đã có lỗi xảy ra: {e}")

    except Exception as e:
        st.error(f"Lỗi khởi tạo kết nối: {e}")
else:
    st.info("💡 Vui lòng nhập Google Gemini API Key của bạn ở ô phía trên để bắt đầu sử dụng.")
