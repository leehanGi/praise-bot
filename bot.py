import os
import re
import logging
from collections import Counter
from datetime import datetime, timezone, timedelta
from telegram import Update, ReplyKeyboardMarkup, ReplyKeyboardRemove
from telegram.ext import (
    ApplicationBuilder,
    ContextTypes,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    filters,
)
import gspread
from google.oauth2.service_account import Credentials

# 로깅 설정
logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)

# 한국 표준시 (KST, UTC+9)
KST = timezone(timedelta(hours=9))

# 1. 텔레그램 봇 토큰 및 QR 접근 코드
TOKEN = os.environ.get("BOT_TOKEN")
QR_ACCESS_CODE = "praise2026qr"  # 테스트 중 일반 /start로 바로 열고 싶으면 "" 로 비워두세요

# 2. 구글 인증 정보 및 시트 연동 설정
try:
    cred_json_str = os.environ.get("GOOGLE_CREDENTIALS_JSON")
    if cred_json_str:
        with open("credentials.json", "w", encoding="utf-8") as f:
            f.write(cred_json_str)

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)
    client = gspread.authorize(creds)

    # 구글 시트 이름 연결
    spreadsheet = client.open("찬양부 사진전 접수")
    sheet = spreadsheet.sheet1
except Exception as e:
    print(f"🚨 구글 시트 연동 또는 인증 파일 에러 발생: {e}")

# 대화 단계 정의 (팀 선택 -> 기타 세부팀 -> 이름 -> 사진 번호 -> 이유 -> 최종 확인)
TEAM, OTHER_TEAM, NAME, PHOTO_NUM, REASON, CONFIRM = range(6)

# 선택 가능한 팀 목록 및 '기타' 세부 팀 목록
TEAM_CHOICES = [["주일찬양대", "관현악"], ["수정찬", "수저찬"], ["찬양단", "기타"]]
VALID_TEAMS = {team for row in TEAM_CHOICES for team in row}

OTHER_TEAM_CHOICES = [["작곡팀", "건반팀"], ["운영진", "⬅️ 뒤로가기"]]
VALID_OTHER_TEAMS = {"작곡팀", "건반팀", "운영진"}

CONFIRM_BTN_OK = "✅ 신청 완료하기"
CONFIRM_BTN_PHOTO = "✏️ 사진 번호 수정"
CONFIRM_BTN_REASON = "✏️ 고른 이유 수정"
CONFIRM_BTN_CANCEL = "❌ 취소하기"
CONFIRM_CHOICES = [
    [CONFIRM_BTN_OK],
    [CONFIRM_BTN_PHOTO, CONFIRM_BTN_REASON],
    [CONFIRM_BTN_CANCEL],
]

BACK_BTN = "⬅️ 뒤로가기"
BACK_KEYBOARD = ReplyKeyboardMarkup([[BACK_BTN]], resize_keyboard=True)

# 각 팀 블록의 시작 열 번호 (1=A, 7=G, 13=M, 19=S, 25=Y, 31=AE)
# 블록 구성: [시작열: 신청시간, +1: 팀, +2: 이름, +3: 사진번호, +4: 사진 고른이유], 이후 1열 공백
TEAM_START_COL = {
    "주일찬양대": 1,   # A~E열 (F열 공백)
    "관현악": 7,       # G~K열 (L열 공백)
    "수정찬": 13,      # M~Q열 (R열 공백)
    "수저찬": 19,      # S~W열 (X열 공백)
    "찬양단": 25,      # Y~AC열 (AD열 공백)
    "기타": 31,        # AE~AI열 (시트 열 AI 이상 확보 필요)
}

def col_to_letter(col_num: int) -> str:
    """1 -> 'A', 26 -> 'Z', 27 -> 'AA' 변환"""
    result = ""
    while col_num > 0:
        col_num, remainder = divmod(col_num - 1, 26)
        result = chr(65 + remainder) + result
    return result

def append_team_submission(ws, team: str, name: str, photo_list: list, reason: str):
    """
    해당 팀 블록(5개 열: 신청시간, 팀, 이름, 사진번호, 사진 고른이유)에서 마지막 행을 찾은 뒤,
    - 첫 행: [신청시간, 팀, 이름, 첫 사진번호, 고른이유] 기록 + 5개 칸 전체 연한 노란색 강조
    - 이후 사진 행: [신청시간, 팀, 이름, 다음 사진번호, ""] 형태로 세로 추가
    """
    start_col = TEAM_START_COL["기타"] if team.startswith("기타") else TEAM_START_COL.get(team)
    if not start_col:
        raise ValueError(f"등록되지 않은 팀입니다: {team}")

    block_cols = [ws.col_values(c) for c in range(start_col, start_col + 5)]
    max_len = max((len(col) for col in block_cols), default=1)
    next_row = max(max_len + 1, 2)

    # 신청 시간 포맷: 26/12/01 + 줄바꿈 + 09:35 (24시 형식)
    submitted_at = datetime.now(KST).strftime("%y/%m/%d\n%H:%M")

    first_photo = photo_list[0]
    rest_photos = photo_list[1:]

    start_letter = col_to_letter(start_col)
    end_letter = col_to_letter(start_col + 4)
    first_row_range = f"{start_letter}{next_row}:{end_letter}{next_row}"

    # 1. 첫 번째 사진 행: 신청시간, 팀, 이름, 첫 사진번호, 고른이유 기록
    ws.update(
        range_name=first_row_range,
        values=[[submitted_at, team, name, first_photo, reason]],
        value_input_option="USER_ENTERED"
    )

    # 첫 번째 행 5개 필드(신청시간, 팀, 이름, 사진번호, 고른이유) 전체 노란색 배경 적용
    ws.format(
        first_row_range,
        {
            "backgroundColor": {
                "red": 1.0,
                "green": 0.96,
                "blue": 0.6
            }
        }
    )

    # 2. 두 번째 사진 번호부터: 신청시간, 팀, 이름은 반복 기록하고 고른이유는 비움
    if rest_photos:
        extra_rows = [[submitted_at, team, name, p, ""] for p in rest_photos]
        end_row = next_row + len(rest_photos)
        ws.update(
            range_name=f"{start_letter}{next_row + 1}:{end_letter}{end_row}",
            values=extra_rows,
            value_input_option="USER_ENTERED"
        )

# 사진 번호 문자열을 분리해 리스트로 반환
def parse_photo_numbers(raw_text: str):
    text = raw_text.strip()

    # '1번부터 10번' 또는 '1부터 10' 형태를 '1-10'으로 미리 변환
    text = re.sub(r"(\d+)\s*번?\s*부터\s*(\d+)\s*번?", r"\1-\2", text)

    # '100번 10장', '100 10장', '100(10장)', '100-10장' 형태를 '100*10'으로 미리 변환
    text = re.sub(r"(\d+)\s*(?:번|\(|-|\s)\s*(\d+)\s*장\)?", r"\1*\2", text)

    # 뒤에 남은 단독 '번' 제거 (예: "1번, 2번" -> "1, 2")
    text = re.sub(r"(\d+)\s*번", r"\1", text)

    parts = [p.strip() for p in re.split(r"[,\s/]+", text) if p.strip()]
    parsed = []

    for p in parts:
        # 1) 동일 번호 반복 ('100*10', '100x10')
        repeat_match = re.fullmatch(r"(\d+)\s*[*xX×]\s*(\d+)", p)
        if repeat_match:
            photo_num = int(repeat_match.group(1))
            count = int(repeat_match.group(2))
            if count > 0:
                parsed.extend([photo_num] * count)
            continue

        # 2) 연속 범위 ('1-10', '1~10')
        range_match = re.fullmatch(r"(\d+)\s*[-~～]\s*(\d+)", p)
        if range_match:
            start_num = int(range_match.group(1))
            end_num = int(range_match.group(2))
            if start_num <= end_num:
                parsed.extend(range(start_num, end_num + 1))
            else:
                parsed.extend(range(start_num, end_num - 1, -1))
        elif p.isdigit():
            parsed.append(int(p))
        else:
            parsed.append(p)

    return parsed if parsed else [raw_text.strip()]

def format_photo_summary(photo_list: list) -> str:
    """
    완료/확인 안내용 사진 번호 요약 문자열 생성
    예: [1, 2, 15] -> "1, 2, 15번"
    예: [100, 100, 100] -> "100번(3장)"
    """
    counts = Counter(photo_list)
    items = []
    for num, cnt in counts.items():
        if cnt > 1:
            items.append(f"{num}번({cnt}장)")
        else:
            items.append(f"{num}번")
    return ", ".join(items)

# --- 단계별 질문 함수 (뒤로가기 / 수정 시 재사용) ---

async def ask_team(update: Update):
    reply_markup = ReplyKeyboardMarkup(TEAM_CHOICES, resize_keyboard=True)
    await update.message.reply_text(
        "안녕하세요! **2026 찬양부 사진전 접수 봇**입니다. 📸\n\n"
        "안내에 따라 순서대로 입력하시면 접수가 완료됩니다.\n"
        "*(입력 도중 수정이 필요하면 하단의 **`⬅️ 뒤로가기`** 버튼을 눌러주세요.)*\n\n"
        "먼저 아래에서 소속 **[팀]**을 선택해 주세요!",
        reply_markup=reply_markup,
        parse_mode="Markdown"
    )
    return TEAM

async def ask_other_team(update: Update):
    reply_markup = ReplyKeyboardMarkup(OTHER_TEAM_CHOICES, resize_keyboard=True)
    await update.message.reply_text(
        "선택하신 팀: *기타*\n\n"
        "구체적인 팀을 아래 버튼에서 선택해 주세요!",
        reply_markup=reply_markup,
        parse_mode="Markdown"
    )
    return OTHER_TEAM

async def ask_name(update: Update, team: str):
    await update.message.reply_text(
        f"선택하신 팀: *{team}*\n\n"
        "신청하시는 분의 **[성함]**을 입력해 주세요.",
        reply_markup=BACK_KEYBOARD,
        parse_mode="Markdown"
    )
    return NAME

async def ask_photo_num(update: Update):
    await update.message.reply_text(
        "신청하실 **[사진 번호]**를 입력해 주세요.\n\n"
        "• 여러 장 고를 때: `1, 2, 3` 또는 `1번부터 10번`\n"
        "• 같은 사진 여러 장: `100번 10장` (또는 `100*10`)",
        reply_markup=BACK_KEYBOARD,
        parse_mode="Markdown"
    )
    return PHOTO_NUM

async def ask_reason(update: Update):
    await update.message.reply_text(
        "마지막으로, 이 **[사진을 고른 이유]**나 작품에 담긴 사연을 간단히 적어주세요.",
        reply_markup=BACK_KEYBOARD,
        parse_mode="Markdown"
    )
    return REASON

async def ask_confirm(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_data = context.user_data
    team = user_data.get('team', '')
    name = user_data.get('name', '')
    raw_photo_num = user_data.get('photo_num', '')
    reason = user_data.get('reason', '')

    photo_list = parse_photo_numbers(raw_photo_num)
    photo_summary = format_photo_summary(photo_list)

    reply_markup = ReplyKeyboardMarkup(CONFIRM_CHOICES, resize_keyboard=True)
    await update.message.reply_text(
        "📋 **입력하신 신청 내역을 확인해 주세요.**\n\n"
        f"• **팀:** {team}\n"
        f"• **성함:** {name}\n"
        f"• **신청 사진:** {photo_summary} *(총 {len(photo_list)}건)*\n"
        f"• **고른 이유:** {reason}\n\n"
        "내용이 맞으면 **`✅ 신청 완료하기`**를 눌러 주세요.\n"
        "수정이 필요하면 아래 버튼으로 바로 고칠 수 있습니다.",
        reply_markup=reply_markup,
        parse_mode="Markdown"
    )
    return CONFIRM

# --- 핸들러 함수 ---

# /start 명령어: QR 파라미터 검증 후 첫 번째 단계(팀 선택)로 진입
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if QR_ACCESS_CODE:
        args = context.args or []
        if not args or args[0] != QR_ACCESS_CODE:
            await update.message.reply_text(
                "현장에 비치된 전용 QR 코드를 스캔해 접속해 주세요.",
                reply_markup=ReplyKeyboardRemove()
            )
            return ConversationHandler.END

    context.user_data.clear()
    return await ask_team(update)

# 1단계: 팀 저장 후 -> '기타'면 세부 팀 버튼 표시, 아니면 바로 이름 묻기
async def select_team(update: Update, context: ContextTypes.DEFAULT_TYPE):
    team = update.message.text.strip()
    if team not in VALID_TEAMS:
        reply_markup = ReplyKeyboardMarkup(TEAM_CHOICES, resize_keyboard=True)
        await update.message.reply_text(
            "하단 버튼에서 소속 **[팀]**을 선택해 주세요!",
            reply_markup=reply_markup,
            parse_mode="Markdown"
        )
        return TEAM

    context.user_data['base_team'] = team
    if team == "기타":
        return await ask_other_team(update)

    context.user_data['team'] = team
    return await ask_name(update, team)

# 1-1단계: '기타' 세부 팀 선택 후 -> 이름 묻기
async def select_other_team(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    if text == BACK_BTN:
        return await ask_team(update)

    if text not in VALID_OTHER_TEAMS:
        reply_markup = ReplyKeyboardMarkup(OTHER_TEAM_CHOICES, resize_keyboard=True)
        await update.message.reply_text(
            "하단 버튼에서 *작곡팀*, *건반팀*, *운영진* 중 하나를 선택해 주세요!",
            reply_markup=reply_markup,
            parse_mode="Markdown"
        )
        return OTHER_TEAM

    formatted_team = f"기타 ({text})"
    context.user_data['team'] = formatted_team
    return await ask_name(update, formatted_team)

# 2단계: 이름 저장 후 -> 사진 번호 묻기
async def input_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    if text == BACK_BTN:
        if context.user_data.get('base_team') == "기타":
            return await ask_other_team(update)
        return await ask_team(update)

    context.user_data['name'] = text
    return await ask_photo_num(update)

# 3단계: 사진 번호 저장 후 -> 수정 모드면 최종 확인으로, 아니면 고른 이유 묻기
async def input_photo_num(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    if text == BACK_BTN:
        context.user_data['editing_field'] = None
        return await ask_name(update, context.user_data.get('team', ''))

    context.user_data['photo_num'] = text
    if context.user_data.get('editing_field') == 'photo_num':
        context.user_data['editing_field'] = None
        return await ask_confirm(update, context)

    return await ask_reason(update)

# 4단계: 이유 저장 후 -> 최종 확인 화면으로 이동
async def input_reason(update: Update, context: ContextTypes.DEFAULT_TYPE):
    reason = update.message.text.strip()
    if reason == BACK_BTN:
        context.user_data['editing_field'] = None
        return await ask_photo_num(update)

    context.user_data['reason'] = reason
    context.user_data['editing_field'] = None
    return await ask_confirm(update, context)

# 5단계: 최종 확인 -> 완료 시 시트 저장, 수정 시 해당 항목 입력으로 복귀
async def confirm_submission(update: Update, context: ContextTypes.DEFAULT_TYPE):
    choice = update.message.text.strip()

    if choice == CONFIRM_BTN_PHOTO:
        context.user_data['editing_field'] = 'photo_num'
        return await ask_photo_num(update)

    if choice == CONFIRM_BTN_REASON:
        context.user_data['editing_field'] = 'reason'
        return await ask_reason(update)

    if choice == CONFIRM_BTN_CANCEL:
        return await cancel(update, context)

    if choice != CONFIRM_BTN_OK:
        return await ask_confirm(update, context)

    user_data = context.user_data
    team = user_data.get('team')
    name = user_data.get('name')
    raw_photo_num = user_data.get('photo_num', "")
    reason = user_data.get('reason', "")
    photo_list = parse_photo_numbers(raw_photo_num)
    photo_summary = format_photo_summary(photo_list)

    try:
        append_team_submission(sheet, team, name, photo_list, reason)
    except Exception as e:
        logging.exception("구글 시트 데이터 저장 중 에러 발생")
        await update.message.reply_text(
            f"⚠️ 시트 저장 중 문제가 발생했습니다.\n원인: `{e}`\n관리자에게 문의해 주세요.",
            reply_markup=ReplyKeyboardRemove(),
            parse_mode="Markdown"
        )
        return ConversationHandler.END

    await update.message.reply_text(
        f"🎉 **찬양부 사진전 접수가 완료되었습니다!**\n\n"
        f"• **신청 내역:** {photo_summary} *(총 {len(photo_list)}건)*\n\n"
        f"혹시 신청하신 사진 번호와 다르다면 현장 QR 코드를 다시 스캔해 재접속해 주세요.\n"
        f"소중한 참여 감사합니다. 🙏",
        reply_markup=ReplyKeyboardRemove(),
        parse_mode="Markdown"
    )

    context.user_data.clear()
    return ConversationHandler.END

# 취소 명령어
async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text(
        "접수가 취소되었습니다. 다시 시작하려면 현장 QR 코드를 다시 스캔해 주세요.",
        reply_markup=ReplyKeyboardRemove()
    )
    return ConversationHandler.END

if __name__ == '__main__':
    try:
        if not TOKEN:
            raise ValueError("BOT_TOKEN 환경 변수가 설정되지 않았습니다.")

        application = ApplicationBuilder().token(TOKEN).build()

        conv_handler = ConversationHandler(
            entry_points=[CommandHandler('start', start)],
            states={
                TEAM: [MessageHandler(filters.TEXT & (~filters.COMMAND), select_team)],
                OTHER_TEAM: [MessageHandler(filters.TEXT & (~filters.COMMAND), select_other_team)],
                NAME: [MessageHandler(filters.TEXT & (~filters.COMMAND), input_name)],
                PHOTO_NUM: [MessageHandler(filters.TEXT & (~filters.COMMAND), input_photo_num)],
                REASON: [MessageHandler(filters.TEXT & (~filters.COMMAND), input_reason)],
                CONFIRM: [MessageHandler(filters.TEXT & (~filters.COMMAND), confirm_submission)],
            },
            fallbacks=[
                CommandHandler('cancel', cancel),
                CommandHandler('start', start),
            ],
        )

        application.add_handler(conv_handler)

        print("단계별 접수 봇이 성공적으로 실행되었습니다...")
        application.run_polling()
    except Exception as e:
        print("🚨 봇 실행 중 치명적인 에러 발생:", e)