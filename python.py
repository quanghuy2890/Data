# python.py

import streamlit as st
import pandas as pd
from google import genai
from google.genai.errors import APIError
import time

# --- Cấu hình Trang Streamlit ---
st.set_page_config(
    page_title="App Phân Tích Báo Cáo Tài Chính",
    layout="wide"
)

st.title("Ứng dụng Phân Tích Báo Cáo Tài Chính với Chat AI 📊")

# --- Khởi tạo State (Phiên làm việc) ---
if "messages" not in st.session_state:
    st.session_state.messages = []
if "chat_session" not in st.session_state:
    st.session_state.chat_session = None
if "data_for_ai_context" not in st.session_state:
    st.session_state.data_for_ai_context = None

# --- Hàm tính toán chính (Sử dụng Caching để Tối ưu hiệu suất) ---
@st.cache_data
def process_financial_data(df):
    """Thực hiện các phép tính Tăng trưởng và Tỷ trọng."""
    
    # Đảm bảo các giá trị là số để tính toán
    numeric_cols = ['Năm trước', 'Năm sau']
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # 1. Tính Tốc độ Tăng trưởng
    # Dùng .replace(0, 1e-9) cho Series Pandas để tránh lỗi chia cho 0
    df['Tốc độ tăng trưởng (%)'] = (
        (df['Năm sau'] - df['Năm trước']) / df['Năm trước'].replace(0, 1e-9)
    ) * 100

    # 2. Tính Tỷ trọng theo Tổng Tài sản
    tong_tai_san_row = df[df['Chỉ tiêu'].str.contains('TỔNG CỘNG TÀI SẢN', case=False, na=False)]
    
    if tong_tai_san_row.empty:
        raise ValueError("Không tìm thấy chỉ tiêu 'TỔNG CỘNG TÀI SẢN'.")

    tong_tai_san_N_1 = tong_tai_san_row['Năm trước'].iloc[0]
    tong_tai_san_N = tong_tai_san_row['Năm sau'].iloc[0]

    # Xử lý giá trị 0 cho mẫu số
    divisor_N_1 = tong_tai_san_N_1 if tong_tai_san_N_1 != 0 else 1e-9
    divisor_N = tong_tai_san_N if tong_tai_san_N != 0 else 1e-9

    df['Tỷ trọng Năm trước (%)'] = (df['Năm trước'] / divisor_N_1) * 100
    df['Tỷ trọng Năm sau (%)'] = (df['Năm sau'] / divisor_N) * 100
    
    return df

# --- Hàm khởi tạo phiên Chat Gemini với Ngữ cảnh Dữ liệu ---
def initialize_chat_session(data_for_ai, api_key):
    """
    Khởi tạo phiên chat Gemini, thiết lập System Instruction 
    với ngữ cảnh dữ liệu tài chính và chạy phân tích ban đầu.
    """
    try:
        client = genai.Client(api_key=api_key)
        model_name = 'gemini-2.5-flash'
        
        # 1. Định nghĩa Lệnh Hệ thống (System Instruction)
        # Giúp Gemini hiểu vai trò và giới hạn kiến thức (chỉ dùng dữ liệu được cung cấp)
        system_instruction = (
            "Bạn là một chuyên gia phân tích tài chính chuyên nghiệp. Mọi câu hỏi sau này "
            "phải được trả lời dựa trên bộ dữ liệu tài chính đã được cung cấp. "
            "Không sử dụng kiến thức bên ngoài. Hãy giữ câu trả lời ngắn gọn, tập trung vào "
            "việc giải thích các số liệu hoặc mối quan hệ giữa các chỉ tiêu trong dữ liệu. "
            f"Dữ liệu gốc bạn phải tham chiếu là:\n\n{data_for_ai}"
        )
        
        # 2. Tạo phiên chat mới
        chat = client.chats.create(
            model=model_name,
            config={'system_instruction': system_instruction}
        )
        
        # 3. Đặt câu hỏi phân tích ban đầu
        initial_prompt = (
            "Phân tích khách quan, ngắn gọn (khoảng 3-4 đoạn) về tình hình tài chính của doanh nghiệp. "
            "Đánh giá tập trung vào tốc độ tăng trưởng, thay đổi cơ cấu tài sản và khả năng thanh toán hiện hành."
        )

        st.session_state.data_for_ai_context = data_for_ai
        st.session_state.chat_session = chat
        
        # 4. Gửi yêu cầu phân tích đầu tiên và cập nhật lịch sử chat
        response = chat.send_message(initial_prompt)
        
        st.session_state.messages = [] # Reset messages
        st.session_state.messages.append({"role": "user", "content": "Yêu cầu phân tích ban đầu"})
        st.session_state.messages.append({"role": "assistant", "content": response.text})
        
        st.success("Phân tích ban đầu hoàn tất. Bạn có thể bắt đầu hỏi Gemini trong khung Chat ở dưới.")
        st.rerun() # Refresh để hiển thị chatbox
        
    except APIError as e:
        st.error(f"Lỗi gọi Gemini API: Vui lòng kiểm tra Khóa API hoặc giới hạn sử dụng. Chi tiết lỗi: {e}")
    except Exception as e:
        st.error(f"Đã xảy ra lỗi không xác định: {e}")
        
# --- Chức năng 1: Tải File ---
uploaded_file = st.file_uploader( # Đã chuyển về vị trí mặc định (không phải sidebar)
    "1. Tải file Excel Báo cáo Tài chính (Chỉ tiêu | Năm trước | Năm sau)",
    type=['xlsx', 'xls']
)

# --- Logic chính (Single Column Flow) ---
if uploaded_file is not None:
    try:
        df_raw = pd.read_excel(uploaded_file)
        
        # Tiền xử lý: Đảm bảo chỉ có 3 cột quan trọng
        if len(df_raw.columns) >= 3:
            df_raw.columns = ['Chỉ tiêu', 'Năm trước', 'Năm sau'] + list(df_raw.columns[3:])
            df_raw = df_raw.iloc[:, :3] # Chỉ lấy 3 cột đầu
        else:
            st.error("File Excel phải có ít nhất 3 cột (Chỉ tiêu, Năm trước, Năm sau).")
            # Thiết lập lại uploaded_file để ngăn chặn logic tiếp theo chạy
            uploaded_file = None 
            
        if uploaded_file is not None:
            # Xử lý dữ liệu
            df_processed = process_financial_data(df_raw.copy())

            if df_processed is not None:
                # --- Chức năng 2 & 3: Hiển thị Kết quả ---
                st.subheader("2. Tốc độ Tăng trưởng & 3. Tỷ trọng Cơ cấu Tài sản")
                st.dataframe(df_processed.style.format({
                    'Năm trước': '{:,.0f}',
                    'Năm sau': '{:,.0f}',
                    'Tốc độ tăng trưởng (%)': '{:.2f}%',
                    'Tỷ trọng Năm trước (%)': '{:.2f}%',
                    'Tỷ trọng Năm sau (%)': '{:.2f}%'
                }), use_container_width=True, height=300)
                
                # --- Chức năng 4: Tính Chỉ số Tài chính ---
                st.subheader("4. Các Chỉ số Tài chính Cơ bản")
                
                thanh_toan_hien_hanh_N = "N/A"
                thanh_toan_hien_hanh_N_1 = "N/A"
                
                try:
                    # Lấy Tài sản ngắn hạn & Nợ ngắn hạn
                    tsnh_n = df_processed[df_processed['Chỉ tiêu'].str.contains('TÀI SẢN NGẮN HẠN', case=False, na=False)]['Năm sau'].iloc[0]
                    tsnh_n_1 = df_processed[df_processed['Chỉ tiêu'].str.contains('TÀI SẢN NGẮN HẠN', case=False, na=False)]['Năm trước'].iloc[0]
                    no_ngan_han_N = df_processed[df_processed['Chỉ tiêu'].str.contains('NỢ NGẮN HẠN', case=False, na=False)]['Năm sau'].iloc[0]  
                    no_ngan_han_N_1 = df_processed[df_processed['Chỉ tiêu'].str.contains('NỢ NGẮN HẠN', case=False, na=False)]['Năm trước'].iloc[0]

                    # Tính toán
                    thanh_toan_hien_hanh_N = tsnh_n / no_ngan_han_N
                    thanh_toan_hien_hanh_N_1 = tsnh_n_1 / no_ngan_han_N_1
                    
                    m_col1, m_col2 = st.columns(2)
                    with m_col1:
                        st.metric(
                            label="Chỉ số Thanh toán Hiện hành (Năm trước)",
                            value=f"{thanh_toan_hien_hanh_N_1:.2f} lần"
                        )
                    with m_col2:
                        st.metric(
                            label="Chỉ số Thanh toán Hiện hành (Năm sau)",
                            value=f"{thanh_toan_hien_hanh_N:.2f} lần",
                            delta=f"{thanh_toan_hien_hanh_N - thanh_toan_hien_hanh_N_1:.2f}"
                        )
                        
                except IndexError:
                    st.warning("Thiếu chỉ tiêu 'TÀI SẢN NGẮN HẠN' hoặc 'NỢ NGẮN HẠN' để tính chỉ số.")
                
                # --- Chuẩn bị ngữ cảnh cho AI (Cần thiết để khởi tạo Chat) ---
                data_for_ai = pd.DataFrame({
                    'Chỉ tiêu': [
                        'Toàn bộ Bảng phân tích (dữ liệu thô)', 
                        'Tăng trưởng Tài sản ngắn hạn (%)', 
                        'Thanh toán hiện hành (N-1)', 
                        'Thanh toán hiện hành (N)'
                    ],
                    'Giá trị': [
                        df_processed.to_markdown(index=False),
                        f"{df_processed[df_processed['Chỉ tiêu'].str.contains('TÀI SẢN NGẮN HẠN', case=False, na=False)]['Tốc độ tăng trưởng (%)'].iloc[0]:.2f}%" if 'TÀI SẢN NGẮN HẠN' in df_processed['Chỉ tiêu'].str.upper().str.cat() else "N/A",
                        f"{thanh_toan_hien_hanh_N_1}", 
                        f"{thanh_toan_hien_hanh_N}"
                    ]
                }).to_markdown(index=False)

                # --- Chức năng 5: Nút Khởi tạo Phân tích/Chat ---
                st.subheader("5. Khởi động Phân tích và Khung Chat")
                
                # Hiển thị phân tích ban đầu nếu đã có (trước khi hiển thị chatbox)
                initial_analysis_message = next((msg for msg in st.session_state.messages if msg["role"] == "assistant"), None)
                if initial_analysis_message:
                    st.markdown("**Phân tích Ban đầu (AI):**")
                    st.info(initial_analysis_message['content'])
                
                # Nút khởi động phiên chat (Vô hiệu hóa nếu phiên đã được tạo)
                if st.button("Khởi động Chat AI & Phân tích Ban đầu", type="primary", disabled=st.session_state.chat_session is not None):
                    api_key = st.secrets.get("GEMINI_API_KEY")
                    
                    if api_key:
                        with st.spinner('Đang khởi tạo phiên chat và chờ Gemini phân tích...'):
                            initialize_chat_session(data_for_ai, api_key)
                    else:
                        st.error("Lỗi: Không tìm thấy Khóa API. Vui lòng cấu hình Khóa 'GEMINI_API_KEY' trong Streamlit Secrets.")

                # --- Chức năng 6: Khung Chat (Được đặt dưới Nút Khởi động) ---
                st.subheader("6. Chat Hỏi Đáp với Gemini")

                # Hiển thị lịch sử chat
                for message in st.session_state.messages:
                    # Lọc bỏ tin nhắn kích hoạt phân tích ban đầu tự động khỏi lịch sử chat
                    if message["role"] != "user" or message["content"] != "Yêu cầu phân tích ban đầu":
                        with st.chat_message(message["role"]):
                            st.markdown(message["content"])

                # Xử lý input từ người dùng
                if st.session_state.chat_session is not None:
                    if prompt := st.chat_input("Hỏi về dữ liệu tài chính của doanh nghiệp..."):
                        
                        # Thêm tin nhắn người dùng vào lịch sử
                        st.session_state.messages.append({"role": "user", "content": prompt})
                        with st.chat_message("user"):
                            st.markdown(prompt)

                        # Gửi tin nhắn đến Gemini và hiển thị phản hồi
                        with st.chat_message("assistant"):
                            message_placeholder = st.empty()
                            full_response = ""
                            
                            # Gọi API Chat
                            try:
                                with st.spinner("Đang suy nghĩ..."):
                                    response = st.session_state.chat_session.send_message(prompt)
                                    full_response = response.text
                            except APIError as e:
                                full_response = f"Lỗi Gemini: Không thể nhận phản hồi. {e}"
                            except Exception as e:
                                full_response = f"Lỗi không xác định: {e}"
                            
                            message_placeholder.markdown(full_response)
                        
                        # Cập nhật lịch sử chat
                        st.session_state.messages.append({"role": "assistant", "content": full_response})
                else:
                    st.info("Vui lòng nhấn 'Khởi động Chat AI & Phân tích Ban đầu' để mở khóa khung chat.")


    except ValueError as ve:
        st.error(f"Lỗi cấu trúc dữ liệu: {ve}")
    except Exception as e:
        st.error(f"Có lỗi xảy ra khi đọc hoặc xử lý file: {e}. Vui lòng kiểm tra định dạng file.")

else:
    st.info("Vui lòng tải lên file Excel để bắt đầu phân tích.")
