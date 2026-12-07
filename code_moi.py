import streamlit as st
from google import genai
from google.genai import types
from PIL import Image

st.set_page_config(page_title="Trợ lý Xuân Trường", page_icon="🤖", layout="centered")

st.markdown("<h2 style='text-align: center; margin-bottom: 0;'>🤖 Trợ lý Xuân Trường</h2>", unsafe_allow_html=True)
st.markdown("<p style='text-align: center; color: gray; font-size: 0.9rem; margin-bottom: 1.5rem;'>Học tập thông minh, giải bài tập nhanh chóng</p>", unsafe_allow_html=True)

# 1. Khởi tạo bộ nhớ lưu trữ phiên chat tùy chỉnh (tránh bị băm nhỏ message)
if "conversations" not in st.session_state:
    st.session_state.conversations = {} 
if "current_chat_id" not in st.session_state:
    st.session_state.current_chat_id = None

# 2. Thanh bên (Sidebar): Cài đặt, Lịch sử và Xóa chat
with st.sidebar:
    st.header("⚙️ Cài đặt")
    api_key = st.text_input("Nhập Google Gemini API Key:", type="password")
    
    st.divider()
    st.subheader("💬 Lịch sử trò chuyện")

    if st.button("➕ Đoạn chat mới", use_container_width=True, type="primary"):
        new_id = f"chat_{len(st.session_state.conversations) + 1}"
        st.session_state.current_chat_id = new_id
        st.rerun()

    if st.session_state.conversations:
        st.caption("Danh sách đoạn chat (Bấm 🗑️ để xóa):")
        for chat_id in list(st.session_state.conversations.keys()):
            chat_info = st.session_state.conversations[chat_id]
            display_title = chat_info.get("title", chat_id)
            
            col_title, col_del = st.columns([4, 1])
            with col_title:
                if st.button(f"🗨️ {display_title[:16]}...", key=f"select_{chat_id}", use_container_width=True):
                    st.session_state.current_chat_id = chat_id
                    st.rerun()
            with col_del:
                if st.button("🗑️", key=f"del_{chat_id}", help="Xóa đoạn chat này"):
                    del st.session_state.conversations[chat_id]
                    if st.session_state.current_chat_id == chat_id:
                        remaining_keys = list(st.session_state.conversations.keys())
                        st.session_state.current_chat_id = remaining_keys[-1] if remaining_keys else None
                    st.rerun()

        if st.button("🗑️ Xóa tất cả lịch sử", use_container_width=True):
            st.session_state.conversations = {}
            st.session_state.current_chat_id = None
            st.rerun()

# 3. Xử lý chính khi có API Key
if api_key:
    try:
        if "client" not in st.session_state or st.session_state.get("last_api_key") != api_key:
            st.session_state.client = genai.Client(api_key=api_key)
            st.session_state.last_api_key = api_key

        system_prompt = (
            "Bạn tên là Xuân Trường. Bạn được tạo ra và phát triển bởi Xuân Trường. "
            "Bạn là một trợ lý AI học tập thông minh, thân thiện và tự nhiên. "
            "Khi được hỏi tên hoặc nguồn gốc, hãy luôn khẳng định bạn là Xuân Trường do Xuân Trường tạo ra. "
            "Ghi nhớ ngữ cảnh các câu hỏi trước để trò chuyện liền mạch và giải thích chi tiết."
        )

        if not st.session_state.current_chat_id:
            st.session_state.current_chat_id = "chat_1"

        # Khởi tạo cấu trúc lưu trữ cho đoạn chat hiện tại nếu chưa có
        if st.session_state.current_chat_id not in st.session_state.conversations:
            # Tạo phiên chat Gemini SDK ngầm bên dưới
            chat_obj = st.session_state.client.chats.create(
                model="gemini-3.5-flash-lite",
                config=types.GenerateContentConfig(
                    system_instruction=system_prompt,
                    max_output_tokens=8192,
                )
            )
            st.session_state.conversations[st.session_state.current_chat_id] = {
                "object": chat_obj,
                "title": "Đoạn chat mới",
                "messages": []  # Danh sách tin nhắn lưu sạch sẽ, không bị tách dòng
            }

        current_data = st.session_state.conversations[st.session_state.current_chat_id]
        current_chat = current_data["object"]

        # Hiển thị lịch sử tin nhắn trực tiếp từ danh sách lưu trữ sạch sẽ của chúng ta
        for message in current_data["messages"]:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])
                if message.get("image"):
                    st.image(message["image"], width=300)

        st.write("")

        # 4. Thanh nhập liệu nằm gọn gàng ngay dưới luồng chat
        with st.form(key="chat_form", clear_on_submit=True, border=True):
            col_file, col_input, col_submit = st.columns([1.2, 6, 1.1], gap="small")
            
            with col_file:
                uploaded_file = st.file_uploader(
                    "Ảnh", 
                    type=["png", "jpg", "jpeg"], 
                    label_visibility="collapsed"
                )
            
            with col_input:
                user_prompt = st.text_input(
                    "Tin nhắn", 
                    placeholder="Hỏi Xuân Trường bất cứ điều gì...", 
                    label_visibility="collapsed"
                )
                
            with col_submit:
                submitted = st.form_submit_button("➤", use_container_width=True, type="primary")

        # 5. Xử lý khi bấm nút Gửi
        if submitted and (user_prompt or uploaded_file):
            final_prompt = user_prompt.strip() if user_prompt else "Hãy giải bài tập hoặc mô tả nội dung trong ảnh này giúp tôi."

            # Tự động đặt tên tiêu đề
            if current_data["title"] == "Đoạn chat mới":
                short_title = final_prompt[:25] + "..." if len(final_prompt) > 25 else final_prompt
                current_data["title"] = short_title

            # Lưu và hiển thị tin nhắn của user vào bộ nhớ sạch
            current_data["messages"].append({
                "role": "user",
                "content": final_prompt,
                "image": uploaded_file if uploaded_file else None
            })

            with st.chat_message("user"):
                st.markdown(final_prompt)
                image_to_send = None
                if uploaded_file:
                    image_to_send = Image.open(uploaded_file)
                    st.image(image_to_send, width=300)

            # Lấy phản hồi từ AI và gom thành một chuỗi duy nhất
            with st.chat_message("assistant"):
                try:
                    contents = [final_prompt]
                    if image_to_send:
                        contents.append(image_to_send)

                    # Gọi API stream và gom toàn bộ kết quả vào một biến text duy nhất
                    response_stream = current_chat.send_message_stream(contents)
                    full_response_text = ""
                    
                    response_placeholder = st.empty()
                    for chunk in response_stream:
                        if chunk.text:
                            full_response_text += chunk.text
                            response_placeholder.markdown(full_response_text)

                    # Lưu phản hồi hoàn chỉnh của AI vào danh sách tin nhắn sạch
                    current_data["messages"].append({
                        "role": "assistant",
                        "content": full_response_text
                    })

                except Exception as e:
                    st.error(f"Đã có lỗi xảy ra: {e}")
            
            st.rerun()

    except Exception as e:
        st.error(f"Lỗi khởi tạo kết nối: {e}")
else:
    st.info("👈 Mở thanh bên trái (Sidebar) và nhập **Google Gemini API Key** để bắt đầu trò chuyện nhé!")
