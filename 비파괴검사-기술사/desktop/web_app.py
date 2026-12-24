import streamlit as st
import json
from pathlib import Path
from app import ALL_PROBLEMS, WEEKS, content_review_counts

st.set_page_config(page_title="NDT 기술사 학습 대시보드", page_icon="📝", layout="wide")

# --- 보안: 비밀번호 잠금 기능 ---
def check_password():
    if "password_correct" not in st.session_state:
        st.session_state["password_correct"] = False
    
    if st.session_state["password_correct"]:
        return True

    st.title("🔒 NDT 기술사 전용 대시보드")
    st.write("본인만 열람할 수 있는 비공개 학습 자료입니다.")
    password = st.text_input("접속 비밀번호를 입력하세요", type="password")
    
    if st.button("접속하기"):
        if password == "1234":  # 기본 비밀번호 1234 (변경 가능)
            st.session_state["password_correct"] = True
            st.rerun()
        else:
            st.error("비밀번호가 틀렸습니다.")
    return False

if not check_password():
    st.stop()  # 비밀번호를 맞추기 전까지는 아래 코드를 실행하지 않음
# ----------------------------------

# Custom CSS for styling
st.markdown("""
<style>
    .reportview-container .main .block-container{
        padding-top: 2rem;
    }
    .metric-card {
        background-color: white;
        padding: 1.5rem;
        border-radius: 0.5rem;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        text-align: center;
    }
    .banner {
        background-color: #0b5d48;
        color: white;
        padding: 2rem;
        border-radius: 0.5rem;
        margin-bottom: 2rem;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .banner h1 {
        margin: 0;
        color: white;
    }
    .banner p {
        margin: 0.5rem 0 0 0;
        opacity: 0.9;
    }
    .banner-progress {
        background-color: #14785e;
        padding: 1.5rem;
        border-radius: 0.5rem;
        text-align: center;
    }
</style>
""", unsafe_allow_html=True)

# Sidebar Navigation
st.sidebar.title("NDT 기술사")
st.sidebar.caption("STUDY WORKSPACE")

menu = st.sidebar.radio(
    "메뉴",
    ["대시보드", "12주 학습계획", "주차별 학습답안", "문제은행", "답안연습", "오답노트", "질문노트", "용어사전"]
)

# Load user data (simplified for now)
APP_DIR = Path(__file__).resolve().parent
DATA_FILE = APP_DIR / "study_data.json"

try:
    with open(DATA_FILE, "r", encoding="utf-8") as f:
        user_data = json.load(f)
except Exception:
    user_data = {"completed_weeks": [], "completed_problems": [], "answers": {}, "wrong_notes": {}}

# Helper metrics
total_problems = len(ALL_PROBLEMS)
completed_weeks_count = len(user_data.get("completed_weeks", []))
completed_problems_count = len(user_data.get("completed_problems", []))
written_answers_count = len(user_data.get("answers", {}))
wrong_notes_count = len(user_data.get("wrong_notes", {}))
progress_percent = int((completed_problems_count / total_problems) * 100) if total_problems > 0 else 0

if menu == "대시보드":
    st.title("비파괴검사 기술사 학습 대시보드")
    
    # Banner
    st.markdown(f"""
    <div class="banner">
        <div>
            <p>12주 집중 과정</p>
            <h1>합격 답안은 반복해서 완성됩니다.</h1>
            <p>오늘의 이론을 익히고, 한 문제를 직접 써보세요.</p>
            <br>
            <a href="#" style="background-color: #c8e56a; color: #10231d; padding: 0.5rem 1rem; border-radius: 4px; text-decoration: none; font-weight: bold;">오늘 답안 시작하기 →</a>
        </div>
        <div class="banner-progress">
            <h1 style="color: white; font-size: 3rem; margin: 0;">{progress_percent}%</h1>
            <p>전체 진도</p>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    # Metrics
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.markdown(f'<div class="metric-card"><p>완료 주차</p><h3>{completed_weeks_count} / 12</h3></div>', unsafe_allow_html=True)
    with col2:
        st.markdown(f'<div class="metric-card"><p>완료 문제</p><h3>{completed_problems_count} / {total_problems}</h3></div>', unsafe_allow_html=True)
    with col3:
        st.markdown(f'<div class="metric-card"><p>작성 답안</p><h3>{written_answers_count}개</h3></div>', unsafe_allow_html=True)
    with col4:
        st.markdown(f'<div class="metric-card"><p>오답 기록</p><h3>{wrong_notes_count}개</h3></div>', unsafe_allow_html=True)
        
    st.markdown("---")
    
    # Content Review Status
    st.subheader("콘텐츠 점검 현황")
    counts = content_review_counts()
    
    rc1, rc2, rc3 = st.columns(3)
    with rc1:
        st.info(f"**검토 완료 {counts.get('검토 완료', 0)}개**\n\n바로 학습할 수 있는 문제")
    with rc2:
        st.warning(f"**규격 확인 필요 {counts.get('규격 확인 필요', 0)}개**\n\n최신 법령·표준 대조 필요")
    with rc3:
        st.error(f"**원문 확인 필요 {counts.get('원문 확인 필요', 0)}개**\n\nOCR 훼손 제목 확인 필요")

elif menu == "12주 학습계획":
    st.title("12주 학습계획")
    for idx, (title, desc) in enumerate(WEEKS, 1):
        st.write(f"**{idx}주차. {title}** : {desc}")

else:
    st.title(menu)
    st.write("웹 버전 기능 개발 중입니다...")

