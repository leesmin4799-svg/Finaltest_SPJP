import io
import json
import os
import sqlite3
import uuid
from datetime import datetime, timezone, timedelta

import pandas as pd
import requests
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

DB_PATH = "rashomon_exam.db"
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
GSHEET_WEBAPP_URL = get_secret("GSHEET_WEBAPP_URL", "").strip()
GSHEET_WEBHOOK_SECRET = get_secret("GSHEET_WEBHOOK_SECRET", "").strip()

DEFAULT_GREETING = (
    "안녕하세요! 2단계 탐구 활동에 오신 것을 환영합니다.\n\n"
    "1단계에서 리쾨르의 '줄거리 짜기(미토스)' 관점을 정리해 보았습니다. "
    "이제 한 걸음 더 나아가, **단순한 거짓말이나 서사적 재구성 외에** 『덤불 속』과 『라쇼몽』 속 인물들의 "
    "기억과 증언이 서로 엇갈릴 수밖에 없는 **또 다른 현상적 요인**에는 무엇이 있을까요? "
    "떠오르는 생각을 자유롭게 말씀해 주세요."
)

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


def now_kst_str() -> str:
    return datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")


# ==========================================
# 2. 구글 스프레드시트(Apps Script) 연동 함수
# ==========================================
def post_to_google_sheet(payload: dict, timeout: int = 15) -> tuple[bool, str]:
    """Google Apps Script 웹 앱으로 데이터를 POST 전송합니다."""
    if not GSHEET_WEBAPP_URL:
        return False, "GSHEET_WEBAPP_URL 미설정"

    body = dict(payload)
    if GSHEET_WEBHOOK_SECRET:
        body["secret"] = GSHEET_WEBHOOK_SECRET

    try:
        resp = requests.post(
            GSHEET_WEBAPP_URL,
            json=body,
            timeout=timeout,
            allow_redirects=True,
        )
        if resp.status_code == 200:
            try:
                data = resp.json()
                if data.get("status") == "ok":
                    return True, "구글 스프레드시트 저장 완료"
                return False, f"시트 응답 오류: {data.get('message', resp.text[:200])}"
            except ValueError:
                return False, "예상치 못한 응답 형식 (Apps Script 배포 권한이 '모든 사용자'인지 확인해 주세요)"
        return False, f"HTTP 오류 코드 {resp.status_code}"
    except Exception as e:
        return False, f"전송 중 예외 발생: {e}"


def fetch_draft_from_google_sheet(
    token: str = "", student_id: str = "", student_name: str = ""
) -> dict | None:
    """서버 재부팅 등으로 로컬 DB가 비었을 때 구글 시트 '임시저장_백업'에서 복구를 시도합니다."""
    if not GSHEET_WEBAPP_URL:
        return None
    params = {"action": "load_draft"}
    if token:
        params["token"] = token
    if student_id:
        params["student_id"] = student_id
    if student_name:
        params["student_name"] = student_name
    if GSHEET_WEBHOOK_SECRET:
        params["secret"] = GSHEET_WEBHOOK_SECRET

    try:
        resp = requests.get(
            GSHEET_WEBAPP_URL,
            params=params,
            timeout=8,
            allow_redirects=True,
        )
        if resp.status_code == 200:
            data = resp.json()
            if data.get("status") == "ok" and data.get("draft"):
                return data["draft"]
    except Exception:
        pass
    return None


# ==========================================
# 3. 데이터베이스(SQLite) 관리 — 최종 제출 + 자동 임시저장(Draft)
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
                step3_final_essay TEXT NOT NULL,
                gsheet_synced INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS drafts (
                student_id TEXT PRIMARY KEY,
                student_name TEXT NOT NULL,
                draft_token TEXT NOT NULL UNIQUE,
                step INTEGER NOT NULL DEFAULT 1,
                step1_text TEXT NOT NULL DEFAULT '',
                step2_chat TEXT NOT NULL DEFAULT '[]',
                step2_summary TEXT NOT NULL DEFAULT '',
                step3_text TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


def upsert_draft_local(
    student_id: str,
    student_name: str,
    draft_token: str,
    step: int,
    step1_text: str,
    step2_chat: list,
    step2_summary: str,
    step3_text: str,
) -> str:
    updated_at = now_kst_str()
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO drafts (
                student_id, student_name, draft_token, step,
                step1_text, step2_chat, step2_summary, step3_text, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(student_id) DO UPDATE SET
                student_name = excluded.student_name,
                draft_token = excluded.draft_token,
                step = excluded.step,
                step1_text = excluded.step1_text,
                step2_chat = excluded.step2_chat,
                step2_summary = excluded.step2_summary,
                step3_text = excluded.step3_text,
                updated_at = excluded.updated_at
            """,
            (
                student_id.strip(),
                student_name.strip(),
                draft_token,
                step,
                step1_text,
                json.dumps(step2_chat, ensure_ascii=False),
                step2_summary,
                step3_text,
                updated_at,
            ),
        )
        conn.commit()
    return updated_at


def load_draft_by_token(token: str) -> dict | None:
    if not token:
        return None
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        row = conn.execute("SELECT * FROM drafts WHERE draft_token = ?", (token,)).fetchone()
        if row:
            d = dict(row)
            d["step2_chat"] = json.loads(d["step2_chat"])
            return d
    # 로컬에 없으면(서버 재시작 등) 구글 시트 백업에서 조회
    cloud_draft = fetch_draft_from_google_sheet(token=token)
    if cloud_draft:
        if isinstance(cloud_draft.get("step2_chat"), str):
            try:
                cloud_draft["step2_chat"] = json.loads(cloud_draft["step2_chat"])
            except Exception:
                cloud_draft["step2_chat"] = [{"role": "assistant", "content": DEFAULT_GREETING}]
        upsert_draft_local(
            student_id=cloud_draft["student_id"],
            student_name=cloud_draft["student_name"],
            draft_token=cloud_draft["draft_token"],
            step=int(cloud_draft.get("step", 1)),
            step1_text=cloud_draft.get("step1_text", ""),
            step2_chat=cloud_draft["step2_chat"],
            step2_summary=cloud_draft.get("step2_summary", ""),
            step3_text=cloud_draft.get("step3_text", ""),
        )
        return cloud_draft
    return None


def load_draft_by_student(student_id: str, student_name: str) -> dict | None:
    sid = student_id.strip()
    sname = student_name.strip()
    if not sid or not sname:
        return None
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        row = conn.execute(
            "SELECT * FROM drafts WHERE student_id = ? AND student_name = ?",
            (sid, sname),
        ).fetchone()
        if row:
            d = dict(row)
            d["step2_chat"] = json.loads(d["step2_chat"])
            return d
    # 로컬에 없으면 구글 시트 백업에서 조회
    cloud_draft = fetch_draft_from_google_sheet(student_id=sid, student_name=sname)
    if cloud_draft:
        if isinstance(cloud_draft.get("step2_chat"), str):
            try:
                cloud_draft["step2_chat"] = json.loads(cloud_draft["step2_chat"])
            except Exception:
                cloud_draft["step2_chat"] = [{"role": "assistant", "content": DEFAULT_GREETING}]
        upsert_draft_local(
            student_id=cloud_draft["student_id"],
            student_name=cloud_draft["student_name"],
            draft_token=cloud_draft["draft_token"],
            step=int(cloud_draft.get("step", 1)),
            step1_text=cloud_draft.get("step1_text", ""),
            step2_chat=cloud_draft["step2_chat"],
            step2_summary=cloud_draft.get("step2_summary", ""),
            step3_text=cloud_draft.get("step3_text", ""),
        )
        return cloud_draft
    return None


def delete_draft_local(student_id: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("DELETE FROM drafts WHERE student_id = ?", (student_id.strip(),))
        conn.commit()


def save_current_draft(sync_cloud: bool = False):
    """현재 세션의 작성 내용을 로컬 DB(+선택 시 구글 시트)에 저장하고 URL 토큰을 유지합니다."""
    if not st.session_state.student_id or not st.session_state.student_name:
        return
    if not st.session_state.draft_token:
        st.session_state.draft_token = uuid.uuid4().hex[:12]

    updated_at = upsert_draft_local(
        student_id=st.session_state.student_id,
        student_name=st.session_state.student_name,
        draft_token=st.session_state.draft_token,
        step=st.session_state.step,
        step1_text=st.session_state.step1_text,
        step2_chat=st.session_state.step2_chat,
        step2_summary=st.session_state.step2_summary,
        step3_text=st.session_state.step3_text,
    )
    st.session_state.last_saved_at = updated_at
    st.query_params["token"] = st.session_state.draft_token

    if sync_cloud and GSHEET_WEBAPP_URL:
        post_to_google_sheet(
            {
                "action": "save_draft",
                "updated_at": updated_at,
                "student_id": st.session_state.student_id,
                "student_name": st.session_state.student_name,
                "draft_token": st.session_state.draft_token,
                "step": st.session_state.step,
                "step1_text": st.session_state.step1_text,
                "step2_chat": json.dumps(st.session_state.step2_chat, ensure_ascii=False),
                "step2_summary": st.session_state.step2_summary,
                "step3_text": st.session_state.step3_text,
            },
            timeout=8,
        )


def save_submission(
    student_id: str,
    student_name: str,
    step1_ricoeur: str,
    step2_factors_summary: str,
    step2_chat_log: list,
    step3_final_essay: str,
) -> tuple[bool, str]:
    now_str = now_kst_str()
    user_turns = sum(1 for m in step2_chat_log if m["role"] == "user")

    payload = {
        "action": "submit",
        "submitted_at": now_str,
        "student_id": student_id.strip(),
        "student_name": student_name.strip(),
        "step1_ricoeur": step1_ricoeur.strip(),
        "user_turns": user_turns,
        "step2_factors_summary": step2_factors_summary.strip(),
        "step2_chat_log": step2_chat_log,
        "step3_final_essay": step3_final_essay.strip(),
    }

    # 1) 구글 스프레드시트 실시간 영구 저장
    synced, sync_msg = post_to_google_sheet(payload, timeout=15)

    # 2) 로컬 SQLite 이중 저장
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO submissions (
                submitted_at, student_id, student_name,
                step1_ricoeur, step2_factors_summary, step2_chat_log,
                step3_final_essay, gsheet_synced
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                now_str,
                payload["student_id"],
                payload["student_name"],
                payload["step1_ricoeur"],
                payload["step2_factors_summary"],
                json.dumps(step2_chat_log, ensure_ascii=False),
                payload["step3_final_essay"],
                1 if synced else 0,
            ),
        )
        conn.commit()

    # 제출 완료 후 로컬 임시저장 삭제
    delete_draft_local(student_id)
    return synced, sync_msg


def mark_submission_synced(sub_id: int):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("UPDATE submissions SET gsheet_synced = 1 WHERE id = ?", (sub_id,))
        conn.commit()


def load_all_submissions() -> list[dict]:
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute("SELECT * FROM submissions ORDER BY id DESC").fetchall()
        return [dict(r) for r in rows]


def load_all_drafts() -> list[dict]:
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute("SELECT * FROM drafts ORDER BY updated_at DESC").fetchall()
        return [dict(r) for r in rows]


def clear_all_submissions():
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("DELETE FROM submissions")
        conn.commit()


# ==========================================
# 4. 엑셀(.xlsx) 생성 함수 (2개 시트)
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
                "구글시트_동기화": "완료" if sub.get("gsheet_synced") else "미전송",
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

        ws1 = writer.sheets["제출답안_종합"]
        col_widths_1 = {
            "A": 10, "B": 20, "C": 14, "D": 12,
            "E": 45, "F": 16, "G": 45, "H": 55, "I": 14,
        }
        for col_letter, width in col_widths_1.items():
            ws1.column_dimensions[col_letter].width = width
        for cell in ws1[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in ws1.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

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
# 5. AI 응답 생성 함수 (OpenAI API / 데모 폴백)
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
            return (
                f"⚠️ OpenAI API 호출 중 오류가 발생했습니다: {e}\n"
                "(담당 교수님께 API 키 설정을 확인해 달라고 요청해 주세요.)"
            )
    else:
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
# 6. 세션 상태 초기화 및 새로고침/튕김 자동 복구
# ==========================================
init_db()

defaults = {
    "step": 0,
    "student_id": "",
    "student_name": "",
    "draft_token": "",
    "step1_text": "",
    "step2_chat": [{"role": "assistant", "content": DEFAULT_GREETING}],
    "step2_summary": "",
    "step3_text": "",
    "last_saved_at": "",
    "restored_notice": False,
    "last_sync_ok": False,
    "last_sync_msg": "",
    "admin_authenticated": False,
    "session_initialized": False,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


def apply_draft_to_session(draft: dict):
    st.session_state.student_id = draft["student_id"]
    st.session_state.student_name = draft["student_name"]
    st.session_state.draft_token = draft["draft_token"]
    st.session_state.step = max(1, min(3, int(draft.get("step", 1))))
    st.session_state.step1_text = draft.get("step1_text", "")
    chat = draft.get("step2_chat") or [{"role": "assistant", "content": DEFAULT_GREETING}]
    st.session_state.step2_chat = chat
    st.session_state.step2_summary = draft.get("step2_summary", "")
    st.session_state.step3_text = draft.get("step3_text", "")
    st.session_state.last_saved_at = draft.get("updated_at", "")
    st.session_state.restored_notice = True
    st.query_params["token"] = draft["draft_token"]


# 새로고침/재접속 시 URL의 ?token=... 으로 자동 복구
if not st.session_state.session_initialized:
    st.session_state.session_initialized = True
    url_token = st.query_params.get("token", "")
    if isinstance(url_token, list):
        url_token = url_token[0] if url_token else ""
    if url_token:
        recovered = load_draft_by_token(url_token)
        if recovered:
            apply_draft_to_session(recovered)


# 텍스트 영역 on_change 자동 저장 콜백
def on_step1_change():
    st.session_state.step1_text = st.session_state.step1_widget
    save_current_draft(sync_cloud=False)


def on_step2_summary_change():
    st.session_state.step2_summary = st.session_state.step2_summary_widget
    save_current_draft(sync_cloud=False)


def on_step3_change():
    st.session_state.step3_text = st.session_state.step3_widget
    save_current_draft(sync_cloud=False)


# ==========================================
# 7. 사이드바 (모드 전환 및 상태 표시)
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

        if st.session_state.step in (1, 2, 3) and st.session_state.last_saved_at:
            st.divider()
            st.caption(f"💾 최근 자동 저장: {st.session_state.last_saved_at}")
            if st.button("☁️ 지금 즉시 백업 저장", use_container_width=True):
                save_current_draft(sync_cloud=True)
                st.success("안전하게 백업되었습니다!")

        st.divider()
        if OPENAI_API_KEY:
            st.success("AI 튜터: 연동됨 (OpenAI)")
        else:
            st.warning("AI 튜터: 데모 모드")

        if GSHEET_WEBAPP_URL:
            st.success("저장소: 구글 시트 영구 저장 연동됨")
        else:
            st.info("저장소: 로컬 DB 저장 (시트 URL 미설정)")


# ==========================================
# 8. 관리자 모드 화면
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
        drafts = load_all_drafts()
        unsynced = [s for s in submissions if not s.get("gsheet_synced")]

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("최종 제출 인원", f"{len(submissions)}명")
        m2.metric("현재 작성 중(임시저장)", f"{len(drafts)}명")
        m3.metric("OpenAI API", "연결됨" if OPENAI_API_KEY else "미설정 (데모)")
        m4.metric("구글 시트 연동", "연결됨" if GSHEET_WEBAPP_URL else "미설정")

        if GSHEET_WEBAPP_URL:
            st.success("구글 스프레드시트 영구 저장이 활성화되어 있습니다. 제출 답안과 임시저장 백업이 실시간 기록됩니다.")
        else:
            st.warning("Streamlit Secrets에 `GSHEET_WEBAPP_URL`을 등록하면 구글 스프레드시트에 영구 저장됩니다.")

        st.divider()

        col_btn1, col_btn2, col_btn3, col_btn4 = st.columns(4)
        with col_btn1:
            if submissions:
                excel_data = build_excel_bytes(submissions)
                filename = f"라쇼몽_기말고사_제출답안_{datetime.now(KST).strftime('%Y%m%d_%H%M')}.xlsx"
                st.download_button(
                    label="📥 전체 답안 엑셀 다운로드",
                    data=excel_data,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )
            else:
                st.info("제출된 답안 없음")

        with col_btn2:
            if st.button("🧪 샘플 답안 추가 (시트 테스트)", use_container_width=True):
                ok, msg = save_submission(
                    student_id="20260001",
                    student_name="김라쇼",
                    step1_ricoeur="폴 리쾨르의 관점에서 인간은 파편화된 기억에 '줄거리 짜기(미토스)'를 적용해 일관된 서사를 구성한다. 다조마루·마사고·가나자와는 각자 자신의 정체성을 방어하는 방향으로 사건을 재구성한다.",
                    step2_factors_summary="1) 덤불 속의 혼란스러운 시지각적 조건과 위치의 한계\n2) 검비위사청이라는 재판 공간과 당대 사회적 명예의 압력\n3) 액자 구조와 무녀를 거치는 다중 매개로 인한 변질",
                    step2_chat_log=[
                        {"role": "assistant", "content": DEFAULT_GREETING},
                        {"role": "user", "content": "사건이 일어난 숲속이 어둡고 혼란스러워서 각자 본 것 자체가 달랐을 것 같습니다."},
                        {"role": "assistant", "content": "지각의 한계를 잘 짚어주셨습니다. 증언하는 장소인 검비위사청의 영향도 생각해 볼까요?"},
                        {"role": "user", "content": "재판관 앞에서 무사의 체면이나 도적의 명성을 지키려다 보니 사회적 시선에 맞춰 기억이 변형되었을 것입니다."},
                    ],
                    step3_final_essay="『덤불 속』과 『라쇼몽』의 엇갈린 증언은 단순한 거짓말의 문제가 아니라, 지각의 물리적 한계, 트라우마에 따른 방어기제, 사회적 시선의 압력, 그리고 리쾨르가 말한 서사적 줄거리 짜기가 중첩된 결과이다.",
                )
                if ok:
                    st.success(f"샘플 추가 완료 + 구글 시트 전송 성공! ({msg})")
                else:
                    st.warning(f"샘플 로컬 추가 완료 (구글 시트 미전송: {msg})")
                st.rerun()

        with col_btn3:
            if st.button(
                f"🔄 미전송 답안 시트 재전송 ({len(unsynced)}건)",
                use_container_width=True,
                disabled=(not GSHEET_WEBAPP_URL or not unsynced),
            ):
                success_cnt = 0
                for sub in unsynced:
                    chat_log = json.loads(sub["step2_chat_log"])
                    payload = {
                        "action": "submit",
                        "submitted_at": sub["submitted_at"],
                        "student_id": sub["student_id"],
                        "student_name": sub["student_name"],
                        "step1_ricoeur": sub["step1_ricoeur"],
                        "user_turns": sum(1 for m in chat_log if m["role"] == "user"),
                        "step2_factors_summary": sub["step2_factors_summary"],
                        "step2_chat_log": chat_log,
                        "step3_final_essay": sub["step3_final_essay"],
                    }
                    ok, _ = post_to_google_sheet(payload)
                    if ok:
                        mark_submission_synced(sub["id"])
                        success_cnt += 1
                st.success(f"{success_cnt}/{len(unsynced)}건의 답안을 구글 시트로 재전송했습니다.")
                st.rerun()

        with col_btn4:
            if st.button("🗑️ 로컬 제출 기록 초기화", use_container_width=True):
                clear_all_submissions()
                st.warning("로컬 제출 기록이 삭제되었습니다. (구글 시트 데이터는 유지됩니다)")
                st.rerun()

        tab_sub, tab_draft = st.tabs(["📋 최종 제출 내역", "✍️ 작성 중(임시저장) 현황"])
        with tab_sub:
            for sub in submissions:
                sync_badge = "☁️ 시트저장됨" if sub.get("gsheet_synced") else "⚠️ 미전송"
                with st.expander(
                    f"[{sub['id']}] {sub['student_name']} ({sub['student_id']}) | {sync_badge} — {sub['submitted_at']}"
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

        with tab_draft:
            if not drafts:
                st.info("현재 임시저장 상태로 작성 중인 학생이 없습니다.")
            for d in drafts:
                with st.expander(
                    f"✍️ {d['student_name']} ({d['student_id']}) | 현재 {d['step']}단계 — 최근 저장: {d['updated_at']}"
                ):
                    st.markdown(f"**1단계 작성분:** {len(d['step1_text'])}자")
                    st.markdown(f"**2단계 정리분:** {len(d['step2_summary'])}자")
                    st.markdown(f"**3단계 작성분:** {len(d['step3_text'])}자")


# ==========================================
# 9. 학생 시험 응시 화면
# ==========================================
else:
    st.progress(st.session_state.step / 4)

    if st.session_state.restored_notice and st.session_state.step in (1, 2, 3):
        st.success(
            f"🔄 **{st.session_state.student_name}({st.session_state.student_id})** 학생의 "
            f"기존 작성 내용(최근 저장: {st.session_state.last_saved_at})이 자동으로 복구되었습니다!"
        )
        st.session_state.restored_notice = False

    # ---------- STEP 0: 응시자 정보 ----------
    if st.session_state.step == 0:
        st.title("일본학특강 기말고사")
        st.subheader("『덤불 속』과 영화 『라쇼몽』: 동일한 사건, 엇갈리는 기억의 현상학")
        st.info(
            "본 시험은 총 3단계로 구성되어 있습니다.\n"
            "1. **1단계:** 폴 리쾨르의 현상학적·서사적 관점에서 기억의 불일치 정리\n"
            "2. **2단계:** AI 튜터와의 대화를 통해 리쾨르 외의 다양한 현상적 요인 스스로 도출\n"
            "3. **3단계:** 앞선 탐구를 종합하여 자신의 관점에서 최종 논술 작성 및 제출\n\n"
            "🛡️ **자동 저장 안내:** 작성 중인 답안과 AI 대화 내용은 단계 이동·입력 완료·대화 시 자동 저장됩니다. "
            "도중에 화면이 새로고침되거나 창이 닫혀도 **같은 학번과 이름**으로 다시 접속하면 이어서 작성할 수 있습니다."
        )

        col1, col2 = st.columns(2)
        with col1:
            sid = st.text_input("학번", value=st.session_state.student_id, placeholder="예: 20261234")
        with col2:
            sname = st.text_input("이름", value=st.session_state.student_name, placeholder="예: 홍길동")

        if st.button("시험 시작 / 이어쓰기 →", type="primary"):
            if not sid.strip() or not sname.strip():
                st.error("학번과 이름을 모두 입력해 주세요.")
            else:
                existing_draft = load_draft_by_student(sid.strip(), sname.strip())
                if existing_draft:
                    apply_draft_to_session(existing_draft)
                else:
                    st.session_state.student_id = sid.strip()
                    st.session_state.student_name = sname.strip()
                    st.session_state.draft_token = uuid.uuid4().hex[:12]
                    st.session_state.step = 1
                    save_current_draft(sync_cloud=True)
                st.rerun()

    # ---------- STEP 1: 리쾨르 관점 정리 ----------
    elif st.session_state.step == 1:
        st.header("1단계. 폴 리쾨르의 현상학적 관점 정리")
        st.markdown(
            "> **문항 1.** 아쿠타가와 류노스케의 『덤불 속』과 구로사와 아키라의 영화 『라쇼몽』에서는 "
            "동일한 사건에 대해 인물들이 서로 모순된 증언을 내놓습니다. "
            "**폴 리쾨르(Paul Ricoeur)의 시간과 서사 이론(파편화된 기억, 줄거리 짜기/미토스, 서사적 정체성 등)**을 "
            "바탕으로, 왜 인물들의 기억과 진술이 달라지는지 정리하여 서술하시오."
        )

        st.session_state.step1_widget = st.session_state.step1_text
        step1_input = st.text_area(
            "1단계 답안 작성 (입력 후 바깥을 클릭하거나 Ctrl+Enter를 누르면 자동 임시저장됩니다)",
            key="step1_widget",
            height=260,
            on_change=on_step1_change,
            placeholder="리쾨르의 '불협화음을 포함한 협화음', '줄거리 짜기(미토스)' 개념과 작품 속 인물(다조마루, 마사고, 가나자와, 나무꾼)을 연결해 정리해 보세요.",
        )
        st.caption(
            f"현재 글자 수: {len(step1_input.strip())}자 | "
            f"마지막 저장: {st.session_state.last_saved_at or '저장 대기 중'}"
        )

        c1, c2, c3 = st.columns([1, 1, 1])
        with c1:
            if st.button("← 이전 (응시자 정보)"):
                st.session_state.step1_text = step1_input
                save_current_draft(sync_cloud=False)
                st.session_state.step = 0
                st.rerun()
        with c2:
            if st.button("💾 임시저장 (클라우드 백업)"):
                st.session_state.step1_text = step1_input
                save_current_draft(sync_cloud=True)
                st.toast("1단계 답안이 안전하게 임시저장되었습니다!", icon="💾")
        with c3:
            if st.button("다음 단계로 (2단계 AI 탐구) →", type="primary"):
                if len(step1_input.strip()) < 30:
                    st.warning("답안을 30자 이상 충실히 작성한 뒤 다음 단계로 이동해 주세요.")
                else:
                    st.session_state.step1_text = step1_input
                    st.session_state.step = 2
                    save_current_draft(sync_cloud=True)
                    st.rerun()

    # ---------- STEP 2: AI 소크라테스식 대화 및 요인 도출 ----------
    elif st.session_state.step == 2:
        st.header("2단계. AI 튜터와 대화를 통한 새로운 현상적 요인 도출")
        st.markdown(
            "> **문항 2.** 기억과 증언의 불일치는 리쾨르의 '서사적 재구성'이나 단순한 '의도적 거짓말'만으로 "
            "모두 설명되지 않습니다. 아래 AI 튜터와 대화를 나누며 **기억이 달라질 수 있는 다양한 현상적 가능성(지각, 심리, 사회적 맥락, 매체적 매개 등)**을 "
            "스스로 도출해 보고, 대화 후 핵심 요인을 정리해 보세요."
        )

        chat_container = st.container(height=360)
        with chat_container:
            for msg in st.session_state.step2_chat:
                with st.chat_message(msg["role"]):
                    st.markdown(msg["content"])

        user_prompt = st.chat_input("AI 튜터에게 떠오른 생각이나 질문을 입력해 보세요...")
        if user_prompt:
            st.session_state.step2_chat.append({"role": "user", "content": user_prompt})
            with st.spinner("AI 튜터가 응답을 생각하고 있습니다..."):
                reply = get_ai_response(st.session_state.step2_chat, st.session_state.step1_text)
            st.session_state.step2_chat.append({"role": "assistant", "content": reply})
            # 대화 1턴마다 즉시 로컬+클라우드 자동 저장
            save_current_draft(sync_cloud=True)
            st.rerun()

        user_turns = sum(1 for m in st.session_state.step2_chat if m["role"] == "user")
        st.caption(f"현재 AI와의 대화 횟수: {user_turns}회 (2회 이상 대화를 권장합니다 · 대화는 매 턴 자동 저장됩니다)")

        st.divider()
        st.session_state.step2_summary_widget = st.session_state.step2_summary
        step2_summary_input = st.text_area(
            "대화에서 도출한 핵심 현상적 요인 정리 (2가지 이상)",
            key="step2_summary_widget",
            height=160,
            on_change=on_step2_summary_change,
            placeholder="AI와의 대화를 통해 발견한 현상적 요인들과 작품 속 장면을 간략히 정리해 두세요.",
        )

        c1, c2, c3 = st.columns([1, 1, 1])
        with c1:
            if st.button("← 이전 (1단계)"):
                st.session_state.step2_summary = step2_summary_input
                st.session_state.step = 1
                save_current_draft(sync_cloud=True)
                st.rerun()
        with c2:
            if st.button("💾 임시저장 (클라우드 백업)"):
                st.session_state.step2_summary = step2_summary_input
                save_current_draft(sync_cloud=True)
                st.toast("2단계 대화와 정리가 안전하게 임시저장되었습니다!", icon="💾")
        with c3:
            if st.button("다음 단계로 (3단계 최종 논술) →", type="primary"):
                if user_turns < 1:
                    st.warning("AI 튜터와 최소 1회 이상 대화를 나눈 뒤 이동해 주세요.")
                elif len(step2_summary_input.strip()) < 20:
                    st.warning("도출한 핵심 현상적 요인을 20자 이상 정리해 주세요.")
                else:
                    st.session_state.step2_summary = step2_summary_input
                    st.session_state.step = 3
                    save_current_draft(sync_cloud=True)
                    st.rerun()

    # ---------- STEP 3: 최종 종합 논술 ----------
    elif st.session_state.step == 3:
        st.header("3단계. 최종 종합 논술 및 제출")
        st.markdown(
            "> **문항 3.** 1단계에서 정리한 리쾨르의 관점과 2단계에서 AI와 함께 도출한 다양한 현상적 요인들을 종합하여, "
            "**동일한 사건에 대해 인간마다 기억과 증언이 달라지는 현상을 자신의 경험을 예시로 들어 논리적으로 정리**하여 제출하시오."
        )

        with st.expander("📌 내가 작성한 1·2단계 내용 참고하기"):
            st.markdown("**[1단계: 리쾨르 관점 정리]**")
            st.write(st.session_state.step1_text)
            st.markdown("**[2단계: 도출한 현상적 요인]**")
            st.write(st.session_state.step2_summary)

        st.session_state.step3_widget = st.session_state.step3_text
        step3_input = st.text_area(
            "3단계 최종 종합 논술 작성 (입력 후 바깥을 클릭하거나 Ctrl+Enter를 누르면 자동 임시저장됩니다)",
            key="step3_widget",
            height=320,
            on_change=on_step3_change,
            placeholder="서론-본론-결론의 구조를 갖추어 자신의 관점을 논리적으로 서술해 주세요.",
        )
        st.caption(
            f"현재 글자 수: {len(step3_input.strip())}자 | "
            f"마지막 저장: {st.session_state.last_saved_at or '저장 대기 중'}"
        )

        c1, c2, c3 = st.columns([1, 1, 1])
        with c1:
            if st.button("← 이전 (2단계)"):
                st.session_state.step3_text = step3_input
                st.session_state.step = 2
                save_current_draft(sync_cloud=True)
                st.rerun()
        with c2:
            if st.button("💾 임시저장 (클라우드 백업)"):
                st.session_state.step3_text = step3_input
                save_current_draft(sync_cloud=True)
                st.toast("3단계 논술이 안전하게 임시저장되었습니다!", icon="💾")
        with c3:
            if st.button("✅ 최종 답안 제출하기", type="primary"):
                if len(step3_input.strip()) < 50:
                    st.warning("최종 논술을 50자 이상 작성해 주세요.")
                else:
                    st.session_state.step3_text = step3_input
                    with st.spinner("답안을 안전하게 저장하고 있습니다..."):
                        ok, msg = save_submission(
                            student_id=st.session_state.student_id,
                            student_name=st.session_state.student_name,
                            step1_ricoeur=st.session_state.step1_text,
                            step2_factors_summary=st.session_state.step2_summary,
                            step2_chat_log=st.session_state.step2_chat,
                            step3_final_essay=st.session_state.step3_text,
                        )
                    st.session_state.last_sync_ok = ok
                    st.session_state.last_sync_msg = msg
                    st.session_state.step = 4
                    if "token" in st.query_params:
                        del st.query_params["token"]
                    st.rerun()

    # ---------- STEP 4: 제출 완료 ----------
    elif st.session_state.step == 4:
        st.balloons()
        st.success(
            f"🎉 {st.session_state.student_name}({st.session_state.student_id}) 학생의 "
            "기말고사 답안이 성공적으로 제출되었습니다!"
        )
        if GSHEET_WEBAPP_URL:
            if st.session_state.last_sync_ok:
                st.info("☁️ 답안과 AI 대화 기록이 교수님 구글 스프레드시트에 실시간으로 안전하게 기록되었습니다.")
            else:
                st.warning("답안은 시험 서버에 정상 저장되었습니다. (구글 시트 동기화 지연 시 교수님이 관리자 모드에서 일괄 전송할 수 있습니다.)")

        with st.expander("제출한 최종 답안 확인"):
            st.markdown("**1단계:**")
            st.write(st.session_state.step1_text)
            st.markdown("**2단계 도출 요인:**")
            st.write(st.session_state.step2_summary)
            st.markdown("**3단계 최종 논술:**")
            st.write(st.session_state.step3_text)

        if st.button("처음 화면으로 돌아가기"):
            for k in [
                "step", "student_id", "student_name", "draft_token",
                "step1_text", "step2_summary", "step3_text",
                "last_saved_at", "last_sync_ok", "last_sync_msg",
            ]:
                st.session_state[k] = defaults[k]
            st.session_state.step2_chat = [{"role": "assistant", "content": DEFAULT_GREETING}]
            if "token" in st.query_params:
                del st.query_params["token"]
            st.rerun()
