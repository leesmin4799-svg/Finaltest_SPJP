import io
import json
import os
import sqlite3
from datetime import datetime, timezone, timedelta

import pandas as pd
import streamlit as st
from openai import OpenAI
from openpyxl.styles import Alignment, Font, PatternFill

# ==========================================
# 1. 기본 설정 및 상수
# ==========================================
st.set_page_config(
    page_title="일본학특강 기말고사 | 『덤불 속』·『라쇼몽』 기억의 탐구",
    page_icon="🎬",
    layout="wide",
    initial_sidebar_state="expanded",
)

DB_PATH = "exam_submissions.db"
KST = timezone(timedelta(hours=9))


def get_secret(key: str, default: str = "") -> str:
    """Streamlit Secrets(배포 환경) 또는 환경변수에서 안전하게 값을 불러옵니다."""
    try:
        if key in st.secrets:
            return str(st.secrets[key])
    except Exception:
        pass
    return os.environ.get(key, default)


ADMIN_PASSWORD = get_secret("ADMIN_PASSWORD", "0987")
OPENAI_API_KEY = get_secret("OPENAI_API_KEY", "")
OPENAI_MODEL = get_secret("OPENAI_MODEL", "gpt-4o-mini")

SOCRATIC_SYSTEM_PROMPT = """당신은 대학 '일본학특강' 기말고사의 2단계 탐구 활동을 돕는 소크라테스식 AI 튜터입니다.
[작품 배경]
- 아쿠타가와 류노스케 소설 『덤불 속(藪の中)』 및 구로사와 아키라 영화 『라쇼몽(羅生門)』
- 등장인물: 도적 다조마루, 아내 마사고, 무사 가나자와(무녀를 통한 사령), 목격자 나무꾼(소마우리)
- 공간 구조: 라쇼몽(현재의 서술) - 검비위사청(재판·증언) - 덤불 속(사건 현장)

[튜터의 역할과 규칙]
1. 학생은 1단계에서 폴 리쾨르(Paul Ricoeur)의 '줄거리 짜기(미토스)' 관점을 이미 정리했습니다.
2. 2단계 목표는 리쾨르의 관점 *이외에* 동일한 사건에 대해 기억과 증언이 달라질 수 있는 다양한 현상적 요인(예: 지각적·신체적 조건과 시점의 한계, 트라우마와 심리적 방어기제/자기기만, 검비위사청이라는 발화 상황과 사회적 시선·명예의 압력, 언어화 및 액자 구조·무녀를 통한 다중 매개 등)을 학생 *스스로* 도출하도록 돕는 것입니다.
3. 절대 정답 목록을 한꺼번에 요약해서 던져주지 마세요.
4. 학생의 답변에서 좋은 통찰을 먼저 짚어주고, 그 생각을 더 깊게 확장하거나 작품 속 구체적 장면/인물과 연결할 수 있도록 한 번에 1~2개의 날카로운 후속 질문을 던지세요.
5. 한국어로 정중하고 학술적인 톤을 유지하며, 응답은 4~6문장 이내로 간결하게 작성하세요.
"""


# ==========================================
# 2. 데이터베이스(SQLite) 관리 함수
# ==========================================
def init_db():
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS submissions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                submitted_at TEXT NOT NULL,
                student_id TEXT NOT NULL,
                student_name TEXT NOT NULL,
                step1_ricoeur TEXT NOT NULL,
                step2_factors_summary TEXT NOT NULL,
                step2_chat_log TEXT NOT NULL,
                step3_final_essay TEXT NOT NULL
            )
            """
        )
        conn.commit()


def save_submission(
    student_id: str,
    student_name: str,
    step1_ricoeur: str,
    step2_factors_summary: str,
    step2_chat_log: list,
    step3_final_essay: str,
):
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO submissions (
                submitted_at, student_id, student_name,
                step1_ricoeur, step2_factors_summary, step2_chat_log, step3_final_essay
            ) VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                now_str,
                student_id.strip(),
                student_name.strip(),
                step1_ricoeur.strip(),
                step2_factors_summary.strip(),
                json.dumps(step2_chat_log, ensure_ascii=False),
                step3_final_essay.strip(),
            ),
        )
        conn.commit()


def load_all_submissions() -> list[dict]:
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute("SELECT * FROM submissions ORDER BY id DESC").fetchall()
        return [dict(r) for r in rows]


def clear_all_submissions():
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("DELETE FROM submissions")
        conn.commit()


# ==========================================
# 3. 엑셀(.xlsx) 생성 함수 (2개 시트)
# ==========================================
def build_excel_bytes(submissions: list[dict]) -> bytes:
    summary_rows = []
    chat_rows = []

    for sub in submissions:
        chat_log = json.loads(sub["step2_chat_log"])
        user_turns = sum(1 for m in chat_log if m["role"] == "user")

        summary_rows.append(
            {
                "제출번호": sub["id"],
                "제출일시(KST)": sub["submitted_at"],
                "학번": sub["student_id"],
                "이름": sub["student_name"],
                "1단계_리쾨르관점_정리": sub["step1_ricoeur"],
                "2단계_AI대화횟수(학생발화)": user_turns,
                "2단계_도출한_현상적요인": sub["step2_factors_summary"],
                "3단계_최종종합논술": sub["step3_final_essay"],
            }
        )

        for idx, msg in enumerate(chat_log, start=1):
            chat_rows.append(
                {
                    "제출번호": sub["id"],
                    "학번": sub["student_id"],
                    "이름": sub["student_name"],
                    "대화순번": idx,
                    "화자": "학생" if msg["role"] == "user" else "AI 튜터",
                    "발화내용": msg["content"],
                }
            )

    df_summary = pd.DataFrame(summary_rows)
    df_chat = pd.DataFrame(
        chat_rows
        if chat_rows
        else [{"제출번호": "", "학번": "", "이름": "", "대화순번": "", "화자": "", "발화내용": ""}]
    )

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_summary.to_excel(writer, sheet_name="제출답안_종합", index=False)
        df_chat.to_excel(writer, sheet_name="2단계_AI대화로그", index=False)

        header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        # 시트 1 서식
        ws1 = writer.sheets["제출답안_종합"]
        col_widths_1 = {"A": 10, "B": 20, "C": 14, "D": 12, "E": 45, "F": 16, "G": 45, "H": 55}
        for col_letter, width in col_widths_1.items():
            ws1.column_dimensions[col_letter].width = width
        for cell in ws1[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in ws1.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

        # 시트 2 서식
        ws2 = writer.sheets["2단계_AI대화로그"]
        col_widths_2 = {"A": 10, "B": 14, "C": 12, "D": 10, "E": 12, "F": 75}
        for col_letter, width in col_widths_2.items():
            ws2.column_dimensions[col_letter].width = width
        for cell in ws2[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in ws2.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    return output.getvalue()


# ==========================================
# 4. AI 응답 생성 함수 (OpenAI API / 데모 폴백)
# ==========================================
def get_ai_response(chat_history: list[dict], step1_text: str) -> str:
    if OPENAI_API_KEY:
        try:
            client = OpenAI(api_key=OPENAI_API_KEY)
            messages = [
                {"role": "system", "content": SOCRATIC_SYSTEM_PROMPT},
                {
                    "role": "system",
                    "content": f"[참고: 학생이 1단계에서 작성한 리쾨르 관점 정리]\n{step1_text[:1000]}",
                },
            ] + chat_history
            resp = client.chat.completions.create(
                model=OPENAI_MODEL,
                messages=messages,
                temperature=0.7,
                max_tokens=450,
            )
            return resp.choices[0].message.content.strip()
        except Exception as e:
            return f"⚠️ OpenAI API 호출 중 오류가 발생했습니다: {e}\n(관리자에게 API 키 설정을 확인해 달라고 요청해 주세요.)"
    else:
        # API 키가 아직 설정되지 않았을 때 동작하는 데모 시뮬레이션 응답
        user_turns = sum(1 for m in chat_history if m["role"] == "user")
        if user_turns == 1:
            return (
                "[데모 모드] 흥미로운 관점입니다! 서사적 재구성 외에도 사건 당시의 '물리적·지각적 조건'을 떠올려 볼 수 있습니다. "
                "영화 『라쇼몽』에서 덤불 속은 빛과 그림자가 교차하고 카메라가 방향 감각을 흔드는 공간으로 그려지는데요, "
                "묶여 있던 가나자와나 멀리서 엿보던 나무꾼이 애초에 '지각할 수 있었던 정보의 한계'는 기억의 차이에 어떤 영향을 미쳤을까요?"
            )
        elif user_turns == 2:
            return (
                "[데모 모드] 아주 좋은 분석입니다. 이제 시선을 '사건 현장'에서 '증언하는 공간'으로 옮겨볼까요? "
                "인물들은 진공 상태에서 기억을 떠올리는 것이 아니라, 검비위사청이라는 재판정에서 심판자의 시선 앞에 서 있습니다. "
                "처벌에 대한 두려움이나 당대 사회가 요구하는 명예(무사의 체면, 정숙한 아내 등)는 기억의 인출 과정에 어떻게 개입할까요?"
            )
        else:
            return (
                "[데모 모드] 지각의 한계, 심리적 방어기제, 사회적 시선의 압력, 그리고 라쇼몽의 액자 구조와 무녀를 거치는 '매개의 왜곡'까지 "
                "훌륭하게 연결해 주셨습니다. 지금까지 도출한 요인들을 아래 '도출한 핵심 요인 정리' 칸에 정리한 뒤 3단계 최종 논술로 넘어가 보세요."
            )


# ==========================================
# 5. 세션 상태 초기화
# ==========================================
init_db()

defaults = {
    "step": 0,
    "student_id": "",
    "student_name": "",
    "step1_text": "",
    "step2_chat": [
        {
            "role": "assistant",
            "content": (
                "안녕하세요! 2단계 탐구 활동에 오신 것을 환영합니다.\n\n"
                "1단계에서 리쾨르의 '줄거리 짜기(미토스)' 관점을 정리해 보았습니다. "
                "이제 한 걸음 더 나아가, **단순한 거짓말이나 서사적 재구성 외에** 『덤불 속』과 『라쇼몽』 속 인물들의 "
                "기억과 증언이 서로 엇갈릴 수밖에 없는 **또 다른 현상적 요인**에는 무엇이 있을까요? "
                "떠오르는 생각을 자유롭게 말씀해 주세요."
            ),
        }
    ],
    "step2_summary": "",
    "step3_text": "",
    "admin_authenticated": False,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ==========================================
# 6. 사이드바 (모드 전환)
# ==========================================
with st.sidebar:
    st.title("🎬 일본학특강 기말고사")
    mode = st.radio("메뉴 선택", ["📝 학생 시험 응시", "🔐 관리자 모드"])
    st.divider()

    if mode == "📝 학생 시험 응시":
        st.markdown("**진행 단계**")
        step_labels = [
            "0. 응시자 정보",
            "1. 리쾨르 관점 정리",
            "2. AI 대화 및 요인 도출",
            "3. 최종 종합 논술",
            "4. 제출 완료",
        ]
        for idx, label in enumerate(step_labels):
            if idx == st.session_state.step:
                st.markdown(f"👉 **{label}**")
            elif idx < st.session_state.step:
                st.markdown(f"✅ {label}")
            else:
                st.markdown(f"⬜ {label}")

        st.divider()
        if OPENAI_API_KEY:
            st.success("AI 튜터 연동됨 (OpenAI)")
        else:
            st.warning("데모 모드 (API 키 미설정)")


# ==========================================
# 7. 관리자 모드 화면
# ==========================================
if mode == "🔐 관리자 모드":
    st.header("🔐 교수자 관리자 대시보드")

    if not st.session_state.admin_authenticated:
        pw_input = st.text_input("관리자 암호를 입력하세요", type="password")
        if st.button("로그인", type="primary"):
            if pw_input == ADMIN_PASSWORD:
                st.session_state.admin_authenticated = True
                st.rerun()
            else:
                st.error("암호가 일치하지 않습니다.")
    else:
        col_top1, col_top2 = st.columns([4, 1])
        with col_top2:
            if st.button("로그아웃"):
                st.session_state.admin_authenticated = False
                st.rerun()

        submissions = load_all_submissions()

        m1, m2, m3 = st.columns(3)
        m1.metric("총 제출 인원", f"{len(submissions)}명")
        m2.metric("최근 제출 시각", submissions[0]["submitted_at"] if submissions else "-")
        m3.metric("OpenAI API 상태", "연결됨" if OPENAI_API_KEY else "미설정 (데모)")

        st.divider()

        col_btn1, col_btn2, col_btn3 = st.columns([2, 2, 2])
        with col_btn1:
            if submissions:
                excel_data = build_excel_bytes(submissions)
                filename = f"라쇼몽_기말고사_제출답안_{datetime.now(KST).strftime('%Y%m%d_%H%M')}.xlsx"
                st.download_button(
                    label="📥 전체 답안 엑셀(.xlsx) 다운로드",
                    data=excel_data,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )
            else:
                st.info("제출된 답안이 없습니다.")

        with col_btn2:
            if st.button("🧪 테스트용 샘플 데이터 추가", use_container_width=True):
                save_submission(
                    student_id="20260001",
                    student_name="김라쇼",
                    step1_ricoeur="폴 리쾨르의 관점에서 인간은 파편화된 기억에 '줄거리 짜기(미토스)'를 적용해 일관된 서사를 구성한다. 다조마루·마사고·가나자와는 각자 자신의 정체성을 방어하는 방향으로 사건을 재구성한다.",
                    step2_factors_summary="1) 덤불 속의 혼란스러운 시지각적 조건과 위치의 한계\n2) 검비위사청이라는 재판 공간과 당대 사회적 명예의 압력\n3) 액자 구조와 무녀를 거치는 다중 매개로 인한 변질",
                    step2_chat_log=[
                        {"role": "assistant", "content": "리쾨르 외에 어떤 현상적 요인이 있을까요?"},
                        {"role": "user", "content": "사건이 일어난 숲속이 어둡고 혼란스러워서 각자 본 것 자체가 달랐을 것 같습니다."},
                        {"role": "assistant", "content": "지각의 한계를 잘 짚어주셨습니다. 증언하는 장소인 검비위사청의 영향도 생각해 볼까요?"},
                        {"role": "user", "content": "재판관 앞에서 무사의 체면이나 도적의 명성을 지키려다 보니 사회적 시선에 맞춰 기억이 변형되었을 것입니다."},
                    ],
                    step3_final_essay="『덤불 속』과 『라쇼몽』의 엇갈린 증언은 단순한 거짓말의 문제가 아니라, 지각의 물리적 한계, 트라우마에 따른 방어기제, 사회적 시선의 압력, 그리고 리쾨르가 말한 서사적 줄거리 짜기가 중첩된 결과이다.",
                )
                st.success("샘플 데이터가 추가되었습니다.")
                st.rerun()

        with col_btn3:
            if st.button("🗑️ 전체 제출 기록 초기화", use_container_width=True):
                clear_all_submissions()
                st.warning("모든 제출 기록이 삭제되었습니다.")
                st.rerun()

        st.subheader("📋 학생별 제출 내역 상세")
        for sub in submissions:
            with st.expander(
                f"[{sub['id']}] {sub['student_name']} ({sub['student_id']}) — {sub['submitted_at']}"
            ):
                st.markdown("#### 1단계: 리쾨르의 관점 정리")
                st.write(sub["step1_ricoeur"])
                st.markdown("#### 2단계: 도출한 현상적 요인")
                st.write(sub["step2_factors_summary"])
                st.markdown("#### 2단계: AI 대화 로그")
                for msg in json.loads(sub["step2_chat_log"]):
                    speaker = "👩‍🎓 학생" if msg["role"] == "user" else "🤖 AI 튜터"
                    st.markdown(f"**{speaker}:** {msg['content']}")
                st.markdown("#### 3단계: 최종 종합 논술")
                st.write(sub["step3_final_essay"])


# ==========================================
# 8. 학생 시험 응시 화면
# ==========================================
else:
    st.progress(st.session_state.step / 4)

    # ---------- STEP 0: 응시자 정보 ----------
    if st.session_state.step == 0:
        st.title("일본학특강 기말고사")
        st.subheader("『덤불 속』과 영화 『라쇼몽』: 동일한 사건, 엇갈리는 기억의 현상학")
        st.info(
            "본 시험은 총 3단계로 구성되어 있습니다.\n"
            "1. **1단계:** 폴 리쾨르의 현상학적·서사적 관점에서 기억의 불일치 정리\n"
            "2. **2단계:** AI 튜터와의 대화를 통해 리쾨르 외의 다양한 현상적 요인 스스로 도출\n"
            "3. **3단계:** 앞선 탐구를 종합하여 자신의 관점에서 최종 논술 작성 및 제출"
        )

        col1, col2 = st.columns(2)
        with col1:
            sid = st.text_input("학번", value=st.session_state.student_id, placeholder="예: 20261234")
        with col2:
            sname = st.text_input("이름", value=st.session_state.student_name, placeholder="예: 홍길동")

        if st.button("시험 시작하기 →", type="primary"):
            if not sid.strip() or not sname.strip():
                st.error("학번과 이름을 모두 입력해 주세요.")
            else:
                st.session_state.student_id = sid.strip()
                st.session_state.student_name = sname.strip()
                st.session_state.step = 1
                st.rerun()

    # ---------- STEP 1: 리쾨르 관점 정리 ----------
    elif st.session_state.step == 1:
        st.header("1단계. 폴 리쾨르의 현상학적 관점 정리")
        st.markdown(
            "> **문항 1.** 아쿠타가와 류노스케의 『덤불 속』과 구로사와 아키라의 영화 『라쇼몽』에서는 "
            "동일한 사건에 대해 인물들이 서로 모순된 증언을 내놓습니다. "
            "**폴 리쾨르(Paul Ricoeur)의 시간과 서사 이론**을 "
            "바탕으로, 왜 인물들의 기억과 진술이 달라지는지 정리하여 서술하시오."
        )

        step1_input = st.text_area(
            "1단계 답안 작성",
            value=st.session_state.step1_text,
            height=260,
            placeholder="리쾨르의 '불협화음을 포함한 협화음', '줄거리 짜기(미토스)' 개념과 작품 속 인물(다조마루, 마사고, 가나자와, 나무꾼)을 연결해 정리해 보세요.",
        )
        st.caption(f"현재 글자 수: {len(step1_input.strip())}자")

        c1, c2 = st.columns([1, 1])
        with c1:
            if st.button("← 이전 (응시자 정보)"):
                st.session_state.step1_text = step1_input
                st.session_state.step = 0
                st.rerun()
        with c2:
            if st.button("다음 단계로 (2단계 AI 탐구) →", type="primary"):
                if len(step1_input.strip()) < 30:
                    st.warning("답안을 30자 이상 충실히 작성한 뒤 다음 단계로 이동해 주세요.")
                else:
                    st.session_state.step1_text = step1_input
                    st.session_state.step = 2
                    st.rerun()

    # ---------- STEP 2: AI 소크라테스식 대화 및 요인 도출 ----------
    elif st.session_state.step == 2:
        st.header("2단계. AI 튜터와 대화를 통한 새로운 현상적 요인 도출")
        st.markdown(
            "> **문항 2.** 기억과 증언의 불일치는 리쾨르의 '서사적 재구성'이나 단순한 '의도적 거짓말'만으로 "
            "모두 설명되지 않습니다. 아래 AI 튜터와 대화를 나누며 **기억이 달라질 수 있는 다양한 현상적 가능성(지각, 심리, 사회적 맥락, 매체적 매개 등)**을 "
            "스스로 도출해 보고, 대화 후 핵심 요인을 정리해 보세요."
        )

        # 채팅 기록 출력
        chat_container = st.container(height=360)
        with chat_container:
            for msg in st.session_state.step2_chat:
                with st.chat_message(msg["role"]):
                    st.markdown(msg["content"])

        # 채팅 입력
        user_prompt = st.chat_input("AI 튜터에게 떠오른 생각이나 질문을 입력해 보세요...")
        if user_prompt:
            st.session_state.step2_chat.append({"role": "user", "content": user_prompt})
            with st.spinner("AI 튜터가 응답을 생각하고 있습니다..."):
                reply = get_ai_response(st.session_state.step2_chat, st.session_state.step1_text)
            st.session_state.step2_chat.append({"role": "assistant", "content": reply})
            st.rerun()

        user_turns = sum(1 for m in st.session_state.step2_chat if m["role"] == "user")
        st.caption(f"현재 AI와의 대화 횟수: {user_turns}회 (2회 이상 대화를 권장합니다)")

        st.divider()
        step2_summary_input = st.text_area(
            "대화에서 도출한 핵심 현상적 요인 정리 (2가지 이상)",
            value=st.session_state.step2_summary,
            height=160,
            placeholder="AI와의 대화를 통해 발견한 현상적 요인들과 작품 속 장면을 간략히 정리해 두세요.",
        )

        c1, c2 = st.columns([1, 1])
        with c1:
            if st.button("← 이전 (1단계)"):
                st.session_state.step2_summary = step2_summary_input
                st.session_state.step = 1
                st.rerun()
        with c2:
            if st.button("다음 단계로 (3단계 최종 논술) →", type="primary"):
                if user_turns < 1:
                    st.warning("AI 튜터와 최소 1회 이상 대화를 나눈 뒤 이동해 주세요.")
                elif len(step2_summary_input.strip()) < 20:
                    st.warning("도출한 핵심 현상적 요인을 20자 이상 정리해 주세요.")
                else:
                    st.session_state.step2_summary = step2_summary_input
                    st.session_state.step = 3
                    st.rerun()

    # ---------- STEP 3: 최종 종합 논술 ----------
    elif st.session_state.step == 3:
        st.header("3단계. 최종 종합 논술 및 제출")
        st.markdown(
            "> **문항 3.** 1단계에서 정리한 리쾨르의 관점과 2단계에서 AI와 함께 도출한 다양한 현상적 요인들을 종합하여, "
            "**동일한 사건에 대해 인간마다 기억과 증언이 달라지는 현상을 자신만의 관점에서 논리적으로 정리**하여 제출하시오."
        )

        with st.expander("📌 내가 작성한 1·2단계 내용 참고하기"):
            st.markdown("**[1단계: 리쾨르 관점 정리]**")
            st.write(st.session_state.step1_text)
            st.markdown("**[2단계: 도출한 현상적 요인]**")
            st.write(st.session_state.step2_summary)

        step3_input = st.text_area(
            "3단계 최종 종합 논술 작성",
            value=st.session_state.step3_text,
            height=320,
            placeholder="서론-본론-결론의 구조를 갖추어 자신의 관점을 논리적으로 서술해 주세요.",
        )
        st.caption(f"현재 글자 수: {len(step3_input.strip())}자")

        c1, c2 = st.columns([1, 1])
        with c1:
            if st.button("← 이전 (2단계)"):
                st.session_state.step3_text = step3_input
                st.session_state.step = 2
                st.rerun()
        with c2:
            if st.button("✅ 최종 답안 제출하기", type="primary"):
                if len(step3_input.strip()) < 50:
                    st.warning("최종 논술을 50자 이상 작성해 주세요.")
                else:
                    st.session_state.step3_text = step3_input
                    save_submission(
                        student_id=st.session_state.student_id,
                        student_name=st.session_state.student_name,
                        step1_ricoeur=st.session_state.step1_text,
                        step2_factors_summary=st.session_state.step2_summary,
                        step2_chat_log=st.session_state.step2_chat,
                        step3_final_essay=st.session_state.step3_text,
                    )
                    st.session_state.step = 4
                    st.rerun()

    # ---------- STEP 4: 제출 완료 ----------
    elif st.session_state.step == 4:
        st.balloons()
        st.success(
            f"🎉 {st.session_state.student_name}({st.session_state.student_id}) 학생의 "
            "기말고사 답안이 성공적으로 제출되었습니다!"
        )
        st.markdown("제출된 내용은 담당 교수님이 관리자 모드에서 엑셀 파일로 확인하실 수 있습니다.")

        with st.expander("제출한 최종 답안 확인"):
            st.markdown("**1단계:**")
            st.write(st.session_state.step1_text)
            st.markdown("**2단계 도출 요인:**")
            st.write(st.session_state.step2_summary)
            st.markdown("**3단계 최종 논술:**")
            st.write(st.session_state.step3_text)

        if st.button("처음 화면으로 돌아가기"):
            for k in ["step", "student_id", "student_name", "step1_text", "step2_summary", "step3_text"]:
                st.session_state[k] = defaults[k]
            st.session_state.step2_chat = list(defaults["step2_chat"])
            st.rerun()
