import json
import os
import re
import sqlite3
from datetime import datetime
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    InputFile,
    KeyboardButton,
    ReplyKeyboardMarkup,
    Update,
)
from telegram.ext import (
    ApplicationBuilder,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

BOT_TOKEN = os.environ.get("BOT_TOKEN", "").strip()
ADMIN_IDS = {
    int(x.strip())
    for x in os.environ.get("ADMIN_IDS", "8737406342").split(",")
    if x.strip().isdigit()
}

ALLOW_SAME_MATCH_MULTIPLE_LEGS = True
MATCHES_PER_PAGE = 8
AMOUNTS = [10000, 30000, 50000, 100000]
MONEY_QUICK_ADDS = [10000, 50000, 100000, 500000]
QUICK_SCORES = ["1-0", "2-1", "1-1", "1-2", "0-1", "2-0"]
ROLLING_RATE = 1.0 # 최근 충전 금액 대비 100% 롤링 기준

MULTI_LEG_BONUS_TIERS: list[tuple[int, float]] = [
    (10, 1.10),
    (7, 1.07),
    (5, 1.05),
    (3, 1.03),
]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "bets.db")
KST = ZoneInfo("Asia/Seoul")

MATCHES: dict[str, dict] = {}

TEXTS = {
    "ko": {
        "lang_name": "한국어",
        "admin_only": "이 명령어는 관리자만 사용할 수 있습니다.",
        "coupon_empty": "현재 선택된 배팅 내역이 비어 있습니다.",
        "use_matches_to_add": "선택된 경기가 없습니다. 경기 목록에서 경기를 추가하세요.",
        "pick_one_first": "먼저 경기를 하나 이상 선택하세요.",
        "closed_msg": "🔒 마감이 되었거나 종료된 경기입니다.",
        "closed_removed": "⛔ 마감/종료된 아래 경기가 배팅 목록에서 제외되었습니다:\n• ",
        "closed_confirm_fail": "⛔ 마감/종료된 경기가 포함되어 배팅이 확정되지 않았습니다:\n• ",
        "duplicate_leg_msg": "⚠️ 동일 경기·동일 마켓은 1개만 선택할 수 있습니다. 기존 픽을 새 선택으로 교체했습니다.",
        "coupon_header": "🎟 **현재 조합 ({count}경기):**",
        "bonus_odds": "🎁 **보너스 배당:** `x{bonus}` (+{pct}%)",
        "total_odds": "📊 **총 배당률:** `{odds}`",
        "rk_bet": "🎟 배팅 시작",
        "rk_profile": "👤 프로필",
        "rk_my_bets": "📝 나의 배팅",
        "sports_title": "🏆 **스포츠 종목 선택**\n원하는 종목을 누르세요:",
        "sport_football": "⚽ 축구",
        "sport_basketball": "🏀 농구",
        "sport_baseball": "⚾ 야구",
        "sport_mma": "🥊 UFC / 격투기",
        "sport_all": "🌐 전체 경기 보기",
        "market_title": "🏆 **{sport_name}**\n조회할 일정을 선택하세요:",
        "market_today": "🕒 오늘 일정 ({count})",
        "market_upcoming": "📅 전체 예정 ({count})",
        "no_sport_matches": "선택한 조건에 맞는 경기가 없습니다.",
        "select_match": "단폴 또는 조합에 넣을 경기를 선택하세요 ({page}/{total_pages}):",
        "btn_prev_page": "⬅️ 이전",
        "btn_next_page": "다음 ➡️",
        "btn_custom_score": "✍️ 스코어 직접 입력 (예: 2-1)",
        "btn_clear_score": "🗑 스코어 초기화 (대기중 복귀)",
        "btn_toggle_close": "🔒/🔓 수동 마감 토글",
        "sec_1x2": "📌 승무패 (1X2)",
        "sec_handicap": "⚖️ 핸디캡",
        "sec_totals": "📊 오버 / 언더",
        "coupon_btn": "🎟 배팅 슬립 ({count} | @{odds})",
        "btn_add_match": "➕ 경기 더 추가",
        "btn_choose_amount": "💰 금액 선택",
        "btn_clear": "🗑 비우기",
        "btn_my_combos": "📋 나의 배팅 내역",
        "btn_back": "⬅️ 뒤로",
        "btn_back_sports": "⬅️ 종목 선택으로",
        "btn_back_coupon": "⬅️ 배팅 목록으로 돌아가기",
        "btn_custom_amt": "✍️ 금액 직접 입력",
        "btn_confirm": "✅ 확정하기",
        "btn_cancel": "❌ 취소",
        "btn_new_coupon": "➕ 새 배팅 만들기",
        "btn_summary": "📊 정산 요약",
        "btn_view_summary": "📊 정산 요약 보기",
        "btn_lang_toggle": "🌐 언어: 한국어 → O‘zbekcha",
        "btn_filter_pending": "⏳ 진행중",
        "btn_filter_settled": "✅ 정산 완료",
        "btn_filter_all": "📋 전체 보기",
        "btn_del_combo": "🗑 내역 삭제 #{cid} ({kind})",
        "combo_deleted_user": "🗑 선택한 배팅 내역(`#{cid}`)이 목록에서 삭제되었습니다.",
        "combo_delete_not_allowed": "⚠️ 진행중인 배팅은 삭제할 수 없습니다.",
        "profile_title": "👤 **프로필**\n\n• **사용자:** `{user}`\n• **ID:** `{uid}`\n• **보유머니:** `{balance}`\n• **언어:** `{lang_label}`\n• **시간대:** `GMT+9 (KST)`\n• **누적 배팅:** `{cnt}`건\n• **누적 접수액:** `{stake}`\n• **롤링 진행 (100%):** `{rolling}`",
        "my_bets_menu": "📝 **나의 배팅**\n• **롤링 진행 (100%):** `{rolling}`\n확인할 상태를 선택하세요:",
        "rolling_done": "✅ 충족 (`{bet}` / `{req}`, `100%`)",
        "rolling_left": "`{pct:.1f}%` (`{bet}` / `{req}`, 잔여 `{rem}`)",
        "cleared": "🗑 선택된 배팅을 비웠습니다.",
        "no_user_combos": "해당 조건의 배팅 내역이 없습니다.",
        "my_combos_title": "📋 **나의 배팅 내역 ({mode})**",
        "mode_all": "전체",
        "mode_pending": "진행중",
        "mode_settled": "정산 완료",
        "won_short": "✅ 적중 ({payout})",
        "half_won_short": "🌓 절반 적중 ({payout})",
        "push_short": "➖ 적특/환급 ({payout})",
        "half_lost_short": "🌗 절반 미적중 ({payout})",
        "lost_short": "❌ 미적중",
        "pending_short": "⏳ 대기중",
        "single": "단폴",
        "express_n": "{n}폴더 조합",
        "express_short_n": "{n}폴더",
        "choose_amt_prompt": "{summary}\n\n• **보유머니:** `{balance}`\n금액을 선택하거나 직접 입력하세요 (총 배당: `{odds}`):",
        "custom_amt_prompt": "✍️ 금액을 숫자로 입력하세요 (보유머니: `{balance}`, 예: `10000`, `30000`, `100000`):",
        "invalid_amt": "올바른 금액이 아닙니다. 0보다 큰 숫자를 입력하세요 (예: `10000` 또는 `50000`):",
        "insufficient_balance": "⛔ 보유머니가 부족합니다.\n• **현재 보유머니:** `{balance}`\n• **시도한 배팅 금액:** `{amount}`\n\n입금 확인 후 관리자에게 보유머니 충전을 요청하세요.",
        "confirm_body": "{summary}\n\n• **보유머니:** `{balance}`\n• **롤링 진행 (100%):** `{rolling}`\n• **금액:** `{amount}`\n• **예상 환급:** `{potential}`\n\n이 배팅을 확정할까요?",
        "no_confirm_data": "확정할 배팅 정보가 없습니다. 경기 목록에서 다시 시작하세요.",
        "accepted_title": "✅ **배팅이 접수되었습니다!**",
        "type_label": "• **구분:** `{kind}`",
        "odds_label": "• **총 배당률:** `{odds}`",
        "amt_label": "• **금액:** `{amount}`",
        "pot_label": "• **예상 환급:** `{potential}`",
        "bal_after_label": "• **남은 보유머니:** `{balance}`",
        "select_pick_for": "**{match}**\n원하는 마켓과 배당을 선택하세요:",
        "added_leg": "✅ 추가됨: **{match}** → **{pick}** (@{odds})\n\n{summary}",
        "settle_select_match": "스코어를 입력하거나 초기화할 경기를 선택하세요:",
        "close_select_match": "수동 마감 상태를 전환할 경기를 선택하세요:",
        "close_toggled": "🔒/🔓 **{match}** 마감 상태가 **{state}**로 변경되었습니다.",
        "settle_select_res": "**{match}**\n최종 스코어(`홈-원정`)를 선택하거나 직접 입력하세요:\n• 스코어 초기화 버튼을 누르면 결과가 삭제되고 다시 대기중 상태로 돌아갑니다.",
        "custom_score_prompt": "✍️ **{match}**\n최종 스코어를 입력하세요 (예: `2-1`, `1-1`, `108-102`):",
        "invalid_score": "올바른 스코어 형식이 아닙니다. `홈-원정` 형태로 입력하세요 (예: `2-1`, `3:0`, `2 1`):",
        "res_saved": "✅ 저장 및 정산 완료: **{match}**\n• **최종 스코어:** `{score}` (1X2: `{x12}`, 합계: `{total_pts}`)\n• **지급 반영:** `{payout_delta}`",
        "res_cleared": "🗑 스코어 초기화 완료: **{match}**\n• 결과가 삭제되어 해당 경기가 다시 **대기중(진행중)** 상태로 돌아갔습니다.\n• **지급 회수/조정:** `{payout_delta}`",
        "no_combos_admin": "아직 접수된 배팅이 없습니다.",
        "no_export_combos": "내보낼 배팅 데이터가 없습니다.",
        "won_detail": "✅ 적중 (+{payout})",
        "half_won_detail": "🌓 절반 적중 (+{payout})",
        "push_detail": "➖ 환급 (+{payout})",
        "half_lost_detail": "🌗 절반 미적중 (+{payout})",
        "lost_detail": "❌ 미적중 (-{amt})",
        "pending_detail": "⏳ 대기중",
        "summary_title": "📊 **전체 정산 요약**",
        "summary_counts": "• 전체 배팅: `{total}`건 (✅ {won} / ❌ {lost} / ⏳ {pending})",
        "summary_stake": "• 총 접수 금액: `{stake}`",
        "summary_payout": "• 총 지급(적중) 금액: `{payout}`",
        "summary_net": "• 순손익 (접수 - 지급): `{net}`",
        "summary_by_coupon": "**배팅별 상세:**",
        "export_caption": "📥 세부 마켓/스코어/총계 정산 엑셀 파일이 생성되었습니다.",
        "lang_switched": "🌐 언어가 **한국어**로 변경되었습니다.",
        "lang_choose": "언어를 선택하세요 / Tilni tanlang:",
        "money_select_user": "💰 **관리자 보유머니 관리**\n대상 이용자를 선택하거나 이용자 `user_id`를 직접 입력하세요:",
        "money_no_users": "등록된 이용자가 없습니다. 이용자 `user_id`를 숫자로 직접 입력하세요 (예: `987654321`).",
        "money_user_detail": "💰 **보유머니 설정**\n\n• **대상:** `{uname}` (`{uid}`)\n• **현재 보유머니:** `{balance}`\n\n충전 버튼을 누르거나 금액을 입력하세요:\n• `10000` → 보유머니를 `10,000`으로 설정\n• `+10000` → 현재 잔액에서 `10,000` 추가\n• `-5000` → 현재 잔액에서 `5,000` 차감 (100% 롤링 확인)",
        "money_invalid_uid": "올바른 숫자 `user_id`를 입력하세요.",
        "money_invalid_val": "올바른 금액을 입력하세요 (예: `50000`, `+10000`, `-5000`). 잔액은 0 이상이어야 합니다.",
        "money_updated": "✅ 보유머니가 반영되었습니다.\n\n• **대상 ID:** `{uid}`\n• **변경 전:** `{old_bal}`\n• **변경 후 보유머니:** `{new_bal}`",
        "picks": {"1": "1 (홈 승)", "X": "X (무승부)", "2": "2 (원정 승)"},
        "pick_labels": {
            "h2h_1": "1 (홈 승)",
            "h2h_X": "X (무승부)",
            "h2h_2": "2 (원정 승)",
            "hdp_home": "홈 핸디 {line:+g}",
            "hdp_away": "원정 핸디 {line:+g}",
            "tot_over": "오버 {point:g}",
            "tot_under": "언더 {point:g}",
        },
        "market_names": {"h2h": "승무패", "spreads": "핸디캡", "totals": "오버/언더"},
        "leg_states": {
            "won": "적중",
            "half_won": "절반 적중",
            "push": "환급",
            "half_lost": "절반 미적중",
            "lost": "미적중",
            "pending": "대기중",
        },
    },
    "uz": {
        "lang_name": "O‘zbekcha",
        "admin_only": "Bu buyruq faqat administrator uchun.",
        "coupon_empty": "Hozircha tanlangan stavkalar bo‘sh.",
        "use_matches_to_add": "Tanlangan o‘yinlar yo‘q. Ro‘yxatdan o‘yin qo‘shing.",
        "pick_one_first": "Avval kamida bitta o‘yin tanlang.",
        "closed_msg": "🔒 Bu o‘yin yopilgan yoki yakunlangan.",
        "closed_removed": "⛔ Quyidagi o‘yin(lar) yopildi/yakunlandi va stavka ro‘yxatidan olib tashlandi:\n• ",
        "closed_confirm_fail": "⛔ Yopilgan/yakunlangan o‘yin(lar) sababli stavka tasdiqlanmadi:\n• ",
        "duplicate_leg_msg": "⚠️ Bir xil o‘yin va marketda faqat 1 ta tanlov mumkin. Oldingi tanlov yangisiga almashtirildi.",
        "coupon_header": "🎟 **Joriy ekspress ({count} ta o‘yin):**",
        "bonus_odds": "🎁 **Bonus koeffitsiyent:** `x{bonus}` (+{pct}%)",
        "total_odds": "📊 **Jami koeffitsiyent:** `{odds}`",
        "rk_bet": "🎟 Stavka boshlash",
        "rk_profile": "👤 Profil",
        "rk_my_bets": "📝 Stavkalarim",
        "sports_title": "🏆 **Sport turini tanlang**\nKerakli bo‘limni bosing:",
        "sport_football": "⚽ Futbol",
        "sport_basketball": "🏀 Basketbol",
        "sport_baseball": "⚾ Beysbol",
        "sport_mma": "🥊 UFC / MMA",
        "sport_all": "🌐 Barcha o‘yinlar",
        "market_title": "🏆 **{sport_name}**\nRo‘yxat turini tanlang:",
        "market_today": "🕒 Bugungi ({count})",
        "market_upcoming": "📅 Barchasi ({count})",
        "no_sport_matches": "Tanlangan filtr bo‘yicha o‘yinlar topilmadi.",
        "select_match": "O‘yinni tanlang ({page}/{total_pages}):",
        "btn_prev_page": "⬅️ Oldingi",
        "btn_next_page": "Keyingi ➡️",
        "btn_custom_score": "✍️ Hisobni qo‘lda yozish (mas: 2-1)",
        "btn_clear_score": "🗑 Hisobni tozalash (Kutilmoqda holati)",
        "btn_toggle_close": "🔒/🔓 Qo‘lda yopish/ochish",
        "sec_1x2": "📌 1X2 (Natija)",
        "sec_handicap": "⚖️ Fora (Handikap)",
        "sec_totals": "📊 Ko‘proq / Kamroq (Total)",
        "coupon_btn": "🎟 Stavka slipi ({count} | @{odds})",
        "btn_add_match": "➕ Yana o‘yin qo‘shish",
        "btn_choose_amount": "💰 Summa tanlash",
        "btn_clear": "🗑 Tozalash",
        "btn_my_combos": "📋 Mening stavkalarim",
        "btn_back": "⬅️ Orqaga",
        "btn_back_sports": "⬅️ Sport turlariga",
        "btn_back_coupon": "⬅️ Stavka ro‘yxatiga qaytish",
        "btn_custom_amt": "✍️ Boshqa summa (qo‘lda kiritish)",
        "btn_confirm": "✅ Tasdiqlash",
        "btn_cancel": "❌ Bekor qilish",
        "btn_new_coupon": "➕ Yangi stavka qilish",
        "btn_summary": "📊 Hisob-kitob xulosasi",
        "btn_view_summary": "📊 Xulosani ko‘rish",
        "btn_lang_toggle": "🌐 Til: O‘zbekcha → 한국어",
        "btn_filter_pending": "⏳ Kutilmoqda",
        "btn_filter_settled": "✅ Yakunlangan",
        "btn_filter_all": "📋 Barchasi",
        "btn_del_combo": "🗑 O‘chirish #{cid} ({kind})",
        "combo_deleted_user": "🗑 Tanlangan stavka (`#{cid}`) ro‘yxatingizdan o‘chirildi.",
        "combo_delete_not_allowed": "⚠️ Kutilayotgan stavkani o‘chirib bo‘lmaydi.",
        "profile_title": "👤 **Profil**\n\n• **Foydalanuvchi:** `{user}`\n• **ID:** `{uid}`\n• **Balans:** `{balance}`\n• **Til:** `{lang_label}`\n• **Vaqt mintaqasi:** `GMT+9 (KST)`\n• **Stavkalar soni:** `{cnt}` ta\n• **Jami summa:** `{stake}`\n• **Rolling (100%):** `{rolling}`",
        "my_bets_menu": "📝 **Stavkalarim**\n• **Rolling (100%):** `{rolling}`\nHolatni tanlang:",
        "rolling_done": "✅ Bajarildi (`{bet}` / `{req}`, `100%`)",
        "rolling_left": "`{pct:.1f}%` (`{bet}` / `{req}`, qoldiq `{rem}`)",
        "cleared": "🗑 Tanlangan stavkalar tozalandi.",
        "no_user_combos": "Bu holat bo‘yicha stavkalar yo‘q.",
        "my_combos_title": "📋 **Stavkalar ({mode})**",
        "mode_all": "Barchasi",
        "mode_pending": "Kutilmoqda",
        "mode_settled": "Yakunlangan",
        "won_short": "✅ Yutdi ({payout})",
        "half_won_short": "🌓 Yarim yutuq ({payout})",
        "push_short": "➖ Qaytarildi ({payout})",
        "half_lost_short": "🌗 Yarim yutqazish ({payout})",
        "lost_short": "❌ Yutqazdi",
        "pending_short": "⏳ Kutilmoqda",
        "single": "Yakkalik",
        "express_n": "{n}-talik ekspress",
        "express_short_n": "{n}-talik",
        "choose_amt_prompt": "{summary}\n\n• **Balans:** `{balance}`\nSummani tanlang yoki qo‘lda kiriting (Jami: `{odds}`):",
        "custom_amt_prompt": "✍️ Summani raqam bilan yozib yuboring (Balans: `{balance}`, masalan: `10000`, `30000`, `100000`):",
        "invalid_amt": "Noto‘g‘ri summa. 0 dan katta son kiriting (masalan: `10000` yoki `50000`):",
        "insufficient_balance": "⛔ Balans yetarli emas.\n• **Joriy balans:** `{balance}`\n• **Kiritilgan summa:** `{amount}`\n\nTo‘lov tasdiqlangach adminga balans to‘ldirishni ayting.",
        "confirm_body": "{summary}\n\n• **Balans:** `{balance}`\n• **Rolling (100%):** `{rolling}`\n• **Summa:** `{amount}`\n• **Kutilayotgan natija:** `{potential}`\n\nUshbu stavkani tasdiqlaysizmi?",
        "no_confirm_data": "Tasdiqlash uchun stavka ma’lumoti topilmadi. Qaytadan boshlang.",
        "accepted_title": "✅ **Stavka qabul qilindi!**",
        "type_label": "• **Turi:** `{kind}`",
        "odds_label": "• **Jami koeffitsiyent:** `{odds}`",
        "amt_label": "• **Summa:** `{amount}`",
        "pot_label": "• **Kutilayotgan natija:** `{potential}`",
        "bal_after_label": "• **Qolgan balans:** `{balance}`",
        "select_pick_for": "**{match}**\nMarket va koeffitsiyentni tanlang:",
        "added_leg": "✅ Qo‘shildi: **{match}** → **{pick}** (@{odds})\n\n{summary}",
        "settle_select_match": "Hisobni kiritish yoki tozalash uchun o‘yinni tanlang:",
        "close_select_match": "Qo‘lda yopish/ochish holatini o‘zgartirish uchun o‘yinni tanlang:",
        "close_toggled": "🔒/🔓 **{match}** holati **{state}** ga o‘zgartirildi.",
        "settle_select_res": "**{match}**\nYakuniy hisobni (`Mezbon-Mehmon`) tanlang yoki yozing:\n• Tozalash tugmasi natijani o‘chiradi va o‘yinni kutilmoqda holatiga qaytaradi.",
        "custom_score_prompt": "✍️ **{match}**\nYakuniy hisobni kiriting (masalan: `2-1`, `1-1`, `108-102`):",
        "invalid_score": "Noto‘g‘ri hisob formati. `Mezbon-Mehmon` ko‘rinishida yozing (masalan: `2-1`, `3:0`, `2 1`):",
        "res_saved": "✅ Saqlandi va hisoblandi: **{match}**\n• **Hisob:** `{score}` (1X2: `{x12}`, Jami: `{total_pts}`)\n• **To‘lov o‘zgarishi:** `{payout_delta}`",
        "res_cleared": "🗑 Hisob tozalandi: **{match}**\n• Natija o‘chirildi va o‘yin yana **Kutilmoqda** holatiga qaytdi.\n• **To‘lov o‘zgarishi:** `{payout_delta}`",
        "no_combos_admin": "Hali qabul qilingan stavkalar yo‘q.",
        "no_export_combos": "Eksport qilish uchun stavka ma’lumotlari topilmadi.",
        "won_detail": "✅ Yutdi (+{payout})",
        "half_won_detail": "🌓 Yarim yutuq (+{payout})",
        "push_detail": "➖ Qaytarildi (+{payout})",
        "half_lost_detail": "🌗 Yarim yutqazish (+{payout})",
        "lost_detail": "❌ Yutqazdi (-{amt})",
        "pending_detail": "⏳ Kutilmoqda",
        "summary_title": "📊 **Umumiy hisob-kitob xulosasi**",
        "summary_counts": "• Jami stavkalar: `{total}` ta (✅ {won} / ❌ {lost} / ⏳ {pending})",
        "summary_stake": "• Jami qabul summa: `{stake}`",
        "summary_payout": "• Jami to‘lov (yutuq): `{payout}`",
        "summary_net": "• Sof natija (Qabul - To‘lov): `{net}`",
        "summary_by_coupon": "**Stavkalar bo‘yicha:**",
        "export_caption": "📥 Batafsil hisob-kitob va jami Excel fayli tayyor.",
        "lang_switched": "🌐 Til o‘zgartirildi: **O‘zbekcha**",
        "lang_choose": "Tilni tanlang / 언어를 선택하세요:",
        "money_select_user": "💰 **Admin balans boshqaruvi**\nFoydalanuvchini tanlang yoki `user_id` kiriting:",
        "money_no_users": "Foydalanuvchilar topilmadi. `user_id` ni raqamda kiriting (masalan: `987654321`).",
        "money_user_detail": "💰 **Balansni belgilash**\n\n• **Foydalanuvchi:** `{uname}` (`{uid}`)\n• **Joriy balans:** `{balance}`\n\nTugmani bosing yoki summa kiriting:\n• `10000` → balansni `10,000` ga o‘rnatish\n• `+10000` → joriy balansga `10,000` qo‘shish\n• `-5000` → joriy balansdan `5,000` ayirish",
        "money_invalid_uid": "To‘g‘ri raqamli `user_id` kiriting.",
        "money_invalid_val": "To‘g‘ri summa kiriting (masalan: `50000`, `+10000`, `-5000`). Balans 0 dan kam bo‘lmasligi kerak.",
        "money_updated": "✅ Balans yangilandi.\n\n• **ID:** `{uid}`\n• **Oldingi:** `{old_bal}`\n• **Yangi balans:** `{new_bal}`",
        "picks": {"1": "1 (Mezbon)", "X": "X (Durang)", "2": "2 (Mehmon)"},
        "pick_labels": {
            "h2h_1": "1 (Mezbon)",
            "h2h_X": "X (Durang)",
            "h2h_2": "2 (Mehmon)",
            "hdp_home": "Mezbon fora {line:+g}",
            "hdp_away": "Mehmon fora {line:+g}",
            "tot_over": "Ko‘proq {point:g}",
            "tot_under": "Kamroq {point:g}",
        },
        "market_names": {"h2h": "1X2", "spreads": "Fora", "totals": "Total"},
        "leg_states": {
            "won": "Yutdi",
            "half_won": "Yarim yutuq",
            "push": "Qaytarildi",
            "half_lost": "Yarim yutqazish",
            "lost": "Yutqazdi",
            "pending": "Kutilmoqda",
        },
    },
}


def now_kst() -> datetime:
    return datetime.now(KST)


def fmt_num(val: float | int) -> str:
    val_f = round(float(val), 2)
    if float(val_f).is_integer():
        return f"{int(val_f):,}"
    return f"{val_f:,.2f}"


def _clean_num(val: float) -> str:
    return fmt_num(val)


def _slugify_key_part(value: str, default: str = "gen") -> str:
    slug = re.sub(r"[^a-z0-9]+", "_", (value or "").strip().lower()).strip("_")
    return slug or default


def build_match_key(
    home_team: str,
    away_team: str,
    kickoff_kst: str = "",
    league: str = "",
    fixture_id: str | int | None = None,
) -> str:
    if fixture_id not in (None, "", 0):
        return f"fx_{_slugify_key_part(str(fixture_id), 'id')}"
    date_part = _slugify_key_part((kickoff_kst or "")[:10], "undated")
    league_part = _slugify_key_part(league, "noleague")
    home_part = _slugify_key_part(home_team, "home")
    away_part = _slugify_key_part(away_team, "away")
    return f"{date_part}__{league_part}__{home_part}_vs_{away_part}"


def get_multi_leg_bonus_multiplier(leg_count: int) -> float:
    for min_legs, multiplier in MULTI_LEG_BONUS_TIERS:
        if leg_count >= min_legs:
            return multiplier
    return 1.0


def calc_total_odds(legs: list[dict]) -> float:
    total = 1.0
    for leg in legs:
        total *= float(leg["odds"])
    bonus_mult = get_multi_leg_bonus_multiplier(len(legs))
    return round(total * bonus_mult, 2)


def get_db_conn() -> sqlite3.Connection:
    return sqlite3.connect(DB_PATH)


def init_db():
    with get_db_conn() as conn:
        cur = conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS matches (
                match_key TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                home_team TEXT NOT NULL,
                away_team TEXT NOT NULL,
                sport TEXT NOT NULL,
                league TEXT NOT NULL,
                kickoff_kst TEXT NOT NULL,
                odds_json TEXT NOT NULL,
                spreads_json TEXT NOT NULL,
                totals_json TEXT NOT NULL,
                closed INTEGER NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS combos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                username TEXT,
                leg_count INTEGER,
                total_odds REAL,
                amount REAL,
                potential_return REAL,
                paid_payout REAL NOT NULL DEFAULT 0.0,
                user_hidden INTEGER NOT NULL DEFAULT 0,
                cycle_id INTEGER,
                legs_json TEXT,
                created_at TEXT
            )
            """
        )
        cur.execute("PRAGMA table_info(combos)")
        combo_cols = {row[1] for row in cur.fetchall()}
        if "paid_payout" not in combo_cols:
            cur.execute("ALTER TABLE combos ADD COLUMN paid_payout REAL NOT NULL DEFAULT 0.0")
        if "user_hidden" not in combo_cols:
            cur.execute("ALTER TABLE combos ADD COLUMN user_hidden INTEGER NOT NULL DEFAULT 0")
        if "cycle_id" not in combo_cols:
            cur.execute("ALTER TABLE combos ADD COLUMN cycle_id INTEGER")

        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS match_results (
                match_key TEXT PRIMARY KEY,
                result TEXT,
                manual_override INTEGER NOT NULL DEFAULT 0,
                updated_at TEXT
            )
            """
        )
        cur.execute("PRAGMA table_info(match_results)")
        cols = {row[1] for row in cur.fetchall()}
        if "manual_override" not in cols:
            cur.execute("ALTER TABLE match_results ADD COLUMN manual_override INTEGER NOT NULL DEFAULT 0")

        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS user_prefs (
                user_id INTEGER PRIMARY KEY,
                lang TEXT NOT NULL DEFAULT 'ko'
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS user_balances (
                user_id INTEGER PRIMARY KEY,
                username TEXT,
                balance REAL NOT NULL DEFAULT 0.0,
                updated_at TEXT
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS rolling_cycles (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                base_charge REAL NOT NULL DEFAULT 0.0,
                status TEXT NOT NULL DEFAULT 'active',
                started_at TEXT NOT NULL,
                closed_at TEXT
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS money_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                cycle_id INTEGER,
                delta REAL NOT NULL,
                kind TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        cur.execute("PRAGMA table_info(money_logs)")
        ml_cols = {row[1] for row in cur.fetchall()}
        if "cycle_id" not in ml_cols:
            cur.execute("ALTER TABLE money_logs ADD COLUMN cycle_id INTEGER")

        # 코드 변경 전 기존 DB 잔액/사용 금액 백필 (1회성 안전 처리)
        existing_logs_cnt = cur.execute("SELECT COUNT(*) FROM money_logs").fetchone()[0]
        if existing_logs_cnt == 0:
            now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
            bal_rows = cur.execute(
                "SELECT user_id, COALESCE(balance, 0), COALESCE(updated_at, ?) FROM user_balances",
                (now_str,),
            ).fetchall()
            for uid, bal, upd_at in bal_rows:
                bal_f = round(float(bal or 0.0), 2)
                bet_sum = round(
                    float(
                        cur.execute(
                            "SELECT COALESCE(SUM(amount), 0) FROM combos WHERE user_id = ?",
                            (uid,),
                        ).fetchone()[0]
                        or 0.0
                    ),
                    2,
                )
                # 기존 사용 금액이 있어도 현재 보유 잔액을 기준으로 레거시 충전 사이클을 설정
                legacy_base = bal_f if bal_f > 0 else 0.0
                if legacy_base > 0 or bet_sum > 0:
                    cur.execute(
                        """
                        INSERT INTO rolling_cycles (user_id, base_charge, status, started_at)
                        VALUES (?, ?, 'active', ?)
                        """,
                        (uid, legacy_base, upd_at or now_str),
                    )
                    cyc_id = cur.lastrowid
                    if legacy_base > 0:
                        cur.execute(
                            """
                            INSERT INTO money_logs (user_id, cycle_id, delta, kind, created_at)
                            VALUES (?, ?, ?, 'legacy_baseline', ?)
                            """,
                            (uid, cyc_id, legacy_base, upd_at or now_str),
                        )
                    cur.execute(
                        "UPDATE combos SET cycle_id = ? WHERE user_id = ? AND cycle_id IS NULL",
                        (cyc_id, uid),
                    )
        conn.commit()


def _get_or_create_active_cycle(cur: sqlite3.Cursor, user_id: int, now_str: str) -> int | None:
    row = cur.execute(
        """
        SELECT id FROM rolling_cycles
        WHERE user_id = ? AND status = 'active'
        ORDER BY id DESC
        LIMIT 1
        """,
        (user_id,),
    ).fetchone()
    return int(row[0]) if row else None


def on_user_charge(cur: sqlite3.Cursor, user_id: int, charge_delta: float, kind: str, now_str: str):
    """새 충전이 들어올 때: 누적 합산이 아니라 '새 충전 금액'을 기준으로 롤링 사이클을 시작/갱신합니다."""
    delta_clean = round(float(charge_delta), 2)
    if delta_clean <= 0:
        return
    active_id = _get_or_create_active_cycle(cur, user_id, now_str)
    if active_id is None:
        cur.execute(
            """
            INSERT INTO rolling_cycles (user_id, base_charge, status, started_at)
            VALUES (?, ?, 'active', ?)
            """,
            (user_id, delta_clean, now_str),
        )
        cycle_id = cur.lastrowid
    else:
        # 기존 활성 사이클이 아직 미충족 상태라면 새 충전 금액만큼 기준을 올리되,
        # 이미 충족된 상태라면 새 충전 금액 단독 기준으로 리셋
        cyc_row = cur.execute(
            "SELECT base_charge, started_at FROM rolling_cycles WHERE id = ?",
            (active_id,),
        ).fetchone()
        old_base = round(float(cyc_row[0] or 0.0), 2) if cyc_row else 0.0
        bet_in_cyc = round(
            float(
                cur.execute(
                    "SELECT COALESCE(SUM(amount), 0) FROM combos WHERE user_id = ? AND cycle_id = ?",
                    (user_id, active_id),
                ).fetchone()[0]
                or 0.0
            ),
            2,
        )
        if bet_in_cyc >= round(old_base * ROLLING_RATE, 2):
            cur.execute(
                "UPDATE rolling_cycles SET status = 'closed', closed_at = ? WHERE id = ?",
                (now_str, active_id),
            )
            cur.execute(
                """
                INSERT INTO rolling_cycles (user_id, base_charge, status, started_at)
                VALUES (?, ?, 'active', ?)
                """,
                (user_id, delta_clean, now_str),
            )
            cycle_id = cur.lastrowid
        else:
            new_base = round(old_base + delta_clean, 2)
            cur.execute(
                "UPDATE rolling_cycles SET base_charge = ? WHERE id = ?",
                (new_base, active_id),
            )
            cycle_id = active_id

    cur.execute(
        """
        INSERT INTO money_logs (user_id, cycle_id, delta, kind, created_at)
        VALUES (?, ?, ?, ?, ?)
        """,
        (user_id, cycle_id, delta_clean, kind, now_str),
    )


def on_user_withdraw(cur: sqlite3.Cursor, user_id: int, withdraw_delta: float, kind: str, now_str: str):
    """환전/차감 발생 시 로그를 남기고 활성 롤링 사이클을 종료해 다음 충전이 0%부터 시작되게 합니다."""
    delta_clean = round(float(withdraw_delta), 2)
    active_id = _get_or_create_active_cycle(cur, user_id, now_str)
    cur.execute(
        """
        INSERT INTO money_logs (user_id, cycle_id, delta, kind, created_at)
        VALUES (?, ?, ?, ?, ?)
        """,
        (user_id, active_id, delta_clean, kind, now_str),
    )
    if active_id is not None:
        cur.execute(
            "UPDATE rolling_cycles SET status = 'closed', closed_at = ? WHERE id = ?",
            (now_str, active_id),
        )


def record_money_log(user_id: int, delta: float, kind: str = "charge"):
    if delta == 0:
        return
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_conn() as conn:
        cur = conn.cursor()
        if delta > 0:
            on_user_charge(cur, user_id, float(delta), kind, now_str)
        else:
            on_user_withdraw(cur, user_id, float(delta), kind, now_str)
        conn.commit()


def get_user_total_charged(user_id: int) -> float:
    with get_db_conn() as conn:
        row = conn.execute(
            "SELECT COALESCE(SUM(delta), 0) FROM money_logs WHERE user_id = ? AND delta > 0",
            (user_id,),
        ).fetchone()
    return round(float(row[0] or 0.0), 2) if row else 0.0


def get_rolling_status(user_id: int) -> dict:
    """
    현재 활성 충전 사이클(최근 충전 기준)의 100% 롤링 달성 여부를 반환합니다.
    환전 후 재충전 시 새 사이클이 열려 0%부터 계산됩니다.
    """
    with get_db_conn() as conn:
        cyc = conn.execute(
            """
            SELECT id, base_charge, started_at
            FROM rolling_cycles
            WHERE user_id = ? AND status = 'active'
            ORDER BY id DESC
            LIMIT 1
            """,
            (user_id,),
        ).fetchone()
        if not cyc:
            return {
                "cycle_id": None,
                "base_charge": 0.0,
                "required_rolling": 0.0,
                "bet_since_charge": 0.0,
                "rolling_pct": 0.0,
                "remaining": 0.0,
                "satisfied": True,
                "since_at": None,
            }
        cycle_id = int(cyc[0])
        base_charge = round(float(cyc[1] or 0.0), 2)
        since_at = str(cyc[2])
        bet_row = conn.execute(
            """
            SELECT COALESCE(SUM(amount), 0)
            FROM combos
            WHERE user_id = ? AND cycle_id = ?
            """,
            (user_id, cycle_id),
        ).fetchone()
    bet_since_charge = round(float(bet_row[0] or 0.0), 2) if bet_row else 0.0
    required_rolling = round(base_charge * ROLLING_RATE, 2)
    remaining = max(0.0, round(required_rolling - bet_since_charge, 2))
    if required_rolling <= 0:
        rolling_pct = 100.0 if bet_since_charge > 0 else 0.0
        satisfied = True
    else:
        rolling_pct = round(bet_since_charge / required_rolling * 100.0, 1)
        satisfied = bet_since_charge >= required_rolling
    return {
        "cycle_id": cycle_id,
        "base_charge": base_charge,
        "required_rolling": required_rolling,
        "bet_since_charge": bet_since_charge,
        "rolling_pct": rolling_pct,
        "remaining": remaining,
        "satisfied": satisfied,
        "since_at": since_at,
    }


def format_user_rolling_text(user_id: int, lang: str) -> str:
    roll = get_rolling_status(user_id)
    bet_s = fmt_num(roll["bet_since_charge"])
    req_s = fmt_num(roll["required_rolling"])
    rem_s = fmt_num(roll["remaining"])
    if roll["required_rolling"] == 0 and roll["bet_since_charge"] == 0:
        return "0.0% (0 / 0, 잔여 0)" if lang == "ko" else "0.0% (0 / 0, qoldiq 0)"
    if roll["satisfied"]:
        return t(lang, "rolling_done", bet=bet_s, req=req_s)
    return t(lang, "rolling_left", pct=roll["rolling_pct"], bet=bet_s, req=req_s, rem=rem_s)


def next_match_key() -> str:
    with get_db_conn() as conn:
        rows = conn.execute("SELECT match_key FROM matches").fetchall()
    max_num = 0
    for (k,) in rows:
        if k.startswith("m") and k[1:].isdigit():
            max_num = max(max_num, int(k[1:]))
    return f"m{max_num + 1}"


def save_match(match_key: str, info: dict):
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    info = dict(info)
    info["event_key"] = build_match_key(
        home_team=info.get("home_team", ""),
        away_team=info.get("away_team", ""),
        kickoff_kst=info.get("kickoff_kst", ""),
        league=info.get("league", ""),
        fixture_id=info.get("fixture_id") or match_key,
    )
    with get_db_conn() as conn:
        conn.execute(
            """
            INSERT INTO matches (
                match_key, name, home_team, away_team, sport, league,
                kickoff_kst, odds_json, spreads_json, totals_json, closed, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(match_key) DO UPDATE SET
                name = excluded.name,
                home_team = excluded.home_team,
                away_team = excluded.away_team,
                sport = excluded.sport,
                league = excluded.league,
                kickoff_kst = excluded.kickoff_kst,
                odds_json = excluded.odds_json,
                spreads_json = excluded.spreads_json,
                totals_json = excluded.totals_json,
                closed = excluded.closed,
                updated_at = excluded.updated_at
            """,
            (
                match_key,
                info["name"],
                info["home_team"],
                info["away_team"],
                info["sport"],
                info["league"],
                info["kickoff_kst"],
                json.dumps(info.get("odds", {}), ensure_ascii=False),
                json.dumps(info.get("spreads", []), ensure_ascii=False),
                json.dumps(info.get("totals", []), ensure_ascii=False),
                1 if info.get("closed") else 0,
                now_str,
            ),
        )
        conn.commit()
    MATCHES[match_key] = info


def load_matches():
    with get_db_conn() as conn:
        rows = conn.execute(
            """
            SELECT match_key, name, home_team, away_team, sport, league,
                   kickoff_kst, odds_json, spreads_json, totals_json, closed
            FROM matches
            ORDER BY kickoff_kst ASC, match_key ASC
            """
        ).fetchall()
    MATCHES.clear()
    for r in rows:
        info = {
            "name": r[1],
            "home_team": r[2],
            "away_team": r[3],
            "sport": r[4],
            "league": r[5],
            "kickoff_kst": r[6],
            "odds": json.loads(r[7] or "{}"),
            "spreads": json.loads(r[8] or "[]"),
            "totals": json.loads(r[9] or "[]"),
            "closed": bool(r[10]),
        }
        info["event_key"] = build_match_key(
            home_team=info["home_team"],
            away_team=info["away_team"],
            kickoff_kst=info["kickoff_kst"],
            league=info["league"],
            fixture_id=r[0],
        )
        MATCHES[r[0]] = info


def delete_match(match_key: str) -> bool:
    with get_db_conn() as conn:
        cur = conn.execute("DELETE FROM matches WHERE match_key = ?", (match_key,))
        conn.execute("DELETE FROM match_results WHERE match_key = ?", (match_key,))
        conn.commit()
    MATCHES.pop(match_key, None)
    return cur.rowcount > 0


def delete_combo_by_admin(combo_id: int, refund_stake: bool = False) -> tuple[bool, str]:
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_conn() as conn:
        cur = conn.cursor()
        cur.execute("BEGIN IMMEDIATE")
        row = cur.execute(
            "SELECT user_id, username, amount, paid_payout FROM combos WHERE id = ?",
            (combo_id,),
        ).fetchone()
        if not row:
            conn.rollback()
            return False, "해당 배팅 내역이 없습니다."
        uid, uname, amt, paid_payout = int(row[0]), row[1] or str(row[0]), float(row[2] or 0.0), float(row[3] or 0.0)
        adjust_delta = 0.0
        if paid_payout > 0:
            adjust_delta -= paid_payout
        if refund_stake:
            adjust_delta += amt
        if adjust_delta != 0.0:
            bal_row = cur.execute("SELECT balance, username FROM user_balances WHERE user_id = ?", (uid,)).fetchone()
            cur_bal = round(float(bal_row[0] or 0.0), 2) if bal_row else 0.0
            final_uname = uname or (bal_row[1] if bal_row and bal_row[1] else str(uid))
            cur.execute(
                """
                INSERT INTO user_balances (user_id, username, balance, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(user_id) DO UPDATE SET
                    username = excluded.username, balance = excluded.balance, updated_at = excluded.updated_at
                """,
                (uid, final_uname, round(cur_bal + adjust_delta, 2), now_str),
            )
        cur.execute("DELETE FROM combos WHERE id = ?", (combo_id,))
        conn.commit()
    msg = f"#{combo_id} 삭제 완료"
    if refund_stake:
        msg += f" (배팅금 {fmt_num(amt)} 환급)"
    return True, msg


def is_admin(user_id: int | None) -> bool:
    return user_id is not None and user_id in ADMIN_IDS


def register_seen_user(user):
    if user is None:
        return
    uname = user.username or user.full_name or str(user.id)
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_conn() as conn:
        conn.execute(
            """
            INSERT INTO user_balances (user_id, username, balance, updated_at)
            VALUES (?, ?, 0.0, ?)
            ON CONFLICT(user_id) DO UPDATE SET username = excluded.username
            """,
            (user.id, uname, now_str),
        )
        conn.commit()


def get_user_balance(user_id: int) -> float:
    with get_db_conn() as conn:
        row = conn.execute("SELECT balance FROM user_balances WHERE user_id = ?", (user_id,)).fetchone()
    return round(float(row[0] or 0.0), 2) if row else 0.0


def set_user_balance(user_id: int, new_balance: float, username: str | None = None, log_charge: bool = True) -> float:
    prev_bal = get_user_balance(user_id)
    bal_clean = round(float(new_balance), 2)
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_conn() as conn:
        cur = conn.cursor()
        existing = cur.execute("SELECT username FROM user_balances WHERE user_id = ?", (user_id,)).fetchone()
        final_name = username or (existing[0] if existing and existing[0] else str(user_id))
        cur.execute(
            """
            INSERT INTO user_balances (user_id, username, balance, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(user_id) DO UPDATE SET
                username = excluded.username,
                balance = excluded.balance,
                updated_at = excluded.updated_at
            """,
            (user_id, final_name, bal_clean, now_str),
        )
        if log_charge and bal_clean > prev_bal:
            on_user_charge(cur, user_id, round(bal_clean - prev_bal, 2), "set_charge", now_str)
        elif bal_clean < prev_bal:
            on_user_withdraw(cur, user_id, round(bal_clean - prev_bal, 2), "withdraw", now_str)
        conn.commit()
    return bal_clean


def adjust_user_balance(user_id: int, delta: float, username: str | None = None, log_charge: bool = True) -> tuple[bool, float]:
    current = get_user_balance(user_id)
    updated = round(current + float(delta), 2)
    if updated < 0:
        return False, current
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_conn() as conn:
        cur = conn.cursor()
        existing = cur.execute("SELECT username FROM user_balances WHERE user_id = ?", (user_id,)).fetchone()
        final_name = username or (existing[0] if existing and existing[0] else str(user_id))
        cur.execute(
            """
            INSERT INTO user_balances (user_id, username, balance, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(user_id) DO UPDATE SET
                username = excluded.username,
                balance = excluded.balance,
                updated_at = excluded.updated_at
            """,
            (user_id, final_name, updated, now_str),
        )
        if float(delta) > 0 and log_charge:
            on_user_charge(cur, user_id, float(delta), "delta_charge", now_str)
        elif float(delta) < 0:
            on_user_withdraw(cur, user_id, float(delta), "withdraw", now_str)
        conn.commit()
    return True, updated


def get_recent_users(limit: int = 12) -> list[tuple[int, str, float]]:
    with get_db_conn() as conn:
        rows = conn.execute(
            """
            SELECT user_id, COALESCE(username, CAST(user_id AS TEXT)), COALESCE(balance, 0)
            FROM user_balances
            ORDER BY updated_at DESC, user_id DESC
            LIMIT ?
            """,
            (limit,),
        ).fetchall()
    return [(int(r[0]), str(r[1]), round(float(r[2] or 0.0), 2)) for r in rows]


def search_users(query_str: str = "") -> list[tuple[int, str, float]]:
    q = (query_str or "").strip().lower()
    with get_db_conn() as conn:
        rows = conn.execute(
            """
            SELECT user_id, COALESCE(username, CAST(user_id AS TEXT)), COALESCE(balance, 0)
            FROM user_balances
            ORDER BY user_id ASC
            """
        ).fetchall()
    results = []
    for uid, uname, bal in rows:
        uid_i = int(uid)
        uname_s = str(uname)
        if not q or q in str(uid_i) or q in uname_s.lower():
            results.append((uid_i, uname_s, round(float(bal or 0.0), 2)))
    return results


def get_user_lang(user_id: int | None, context: ContextTypes.DEFAULT_TYPE | None = None) -> str:
    if context is not None and context.user_data.get("lang") in TEXTS:
        return context.user_data["lang"]
    if user_id is not None:
        with get_db_conn() as conn:
            row = conn.execute("SELECT lang FROM user_prefs WHERE user_id = ?", (user_id,)).fetchone()
        if row and row[0] in TEXTS:
            if context is not None:
                context.user_data["lang"] = row[0]
            return row[0]
    return "ko"


def set_user_lang(user_id: int, lang: str, context: ContextTypes.DEFAULT_TYPE | None = None):
    if lang not in TEXTS:
        return
    with get_db_conn() as conn:
        conn.execute(
            """
            INSERT INTO user_prefs (user_id, lang) VALUES (?, ?)
            ON CONFLICT(user_id) DO UPDATE SET lang = excluded.lang
            """,
            (user_id, lang),
        )
        conn.commit()
    if context is not None:
        context.user_data["lang"] = lang


def t(lang: str, key: str, **kwargs) -> str:
    pack = TEXTS.get(lang, TEXTS["ko"])
    val = pack.get(key, TEXTS["ko"].get(key, key))
    return val.format(**kwargs) if isinstance(val, str) and kwargs else val


def pick_label(lang: str, leg: dict) -> str:
    m_type = leg.get("market", "h2h")
    pick_code = leg.get("pick", "")
    labels = TEXTS.get(lang, TEXTS["ko"])["pick_labels"]
    if m_type == "h2h":
        return labels.get(f"h2h_{pick_code}", TEXTS.get(lang, TEXTS["ko"])["picks"].get(pick_code, pick_code))
    if m_type == "spreads":
        line_val = float(leg.get("line", 0.0))
        display_line = line_val if pick_code == "home" else -line_val
        tmpl = labels.get("hdp_home" if pick_code == "home" else "hdp_away", "{line:+g}")
        return tmpl.format(line=display_line)
    if m_type == "totals":
        point_val = float(leg.get("line", 0.0))
        return labels.get("tot_over" if pick_code == "over" else "tot_under", "{point:g}").format(point=point_val)
    return pick_code


def get_bottom_keyboard(lang: str) -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        [
            [KeyboardButton(t(lang, "rk_bet"))],
            [KeyboardButton(t(lang, "rk_profile")), KeyboardButton(t(lang, "rk_my_bets"))],
        ],
        resize_keyboard=True,
    )


def get_results() -> dict[str, str]:
    with get_db_conn() as conn:
        rows = conn.execute(
            "SELECT match_key, result FROM match_results WHERE result IS NOT NULL AND result != ''"
        ).fetchall()
    return {k: v for k, v in rows}


def resolve_leg_result(results: dict[str, str], leg: dict) -> str | None:
    m_key = str(leg.get("match_key", ""))
    if m_key in results:
        return results[m_key]
    ev_key = leg.get("event_key")
    if ev_key and ev_key in results:
        return results[ev_key]
    info = MATCHES.get(m_key)
    if info:
        built = build_match_key(
            home_team=info.get("home_team", ""),
            away_team=info.get("away_team", ""),
            kickoff_kst=info.get("kickoff_kst", ""),
            league=info.get("league", ""),
            fixture_id=m_key,
        )
        if built in results:
            return results[built]
    return None


def set_match_result(match_key: str, result: str, manual_override: int = 1):
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    keys_to_save = [match_key]
    info = MATCHES.get(match_key)
    if info:
        ev_key = info.get("event_key") or build_match_key(
            home_team=info.get("home_team", ""),
            away_team=info.get("away_team", ""),
            kickoff_kst=info.get("kickoff_kst", ""),
            league=info.get("league", ""),
            fixture_id=match_key,
        )
        if ev_key not in keys_to_save:
            keys_to_save.append(ev_key)
    with get_db_conn() as conn:
        for k in keys_to_save:
            conn.execute(
                """
                INSERT INTO match_results (match_key, result, manual_override, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(match_key) DO UPDATE SET
                    result = excluded.result,
                    manual_override = excluded.manual_override,
                    updated_at = excluded.updated_at
                """,
                (k, result, manual_override, now_str),
            )
        conn.commit()


def clear_match_result(match_key: str):
    keys_to_del = [match_key]
    info = MATCHES.get(match_key)
    if info:
        ev_key = info.get("event_key") or build_match_key(
            home_team=info.get("home_team", ""),
            away_team=info.get("away_team", ""),
            kickoff_kst=info.get("kickoff_kst", ""),
            league=info.get("league", ""),
            fixture_id=match_key,
        )
        if ev_key not in keys_to_del:
            keys_to_del.append(ev_key)
    with get_db_conn() as conn:
        for k in keys_to_del:
            conn.execute("DELETE FROM match_results WHERE match_key = ?", (k,))
        conn.commit()


def parse_score_input(raw_text: str) -> tuple[float, float, str] | None:
    cleaned = raw_text.strip()
    for sep in ("-", ":", "/", " "):
        if sep in cleaned:
            parts = [p.strip() for p in cleaned.split(sep) if p.strip()]
            if len(parts) == 2:
                try:
                    h_val, a_val = float(parts[0]), float(parts[1])
                    if h_val < 0 or a_val < 0:
                        return None
                    h_disp = int(h_val) if h_val.is_integer() else round(h_val, 2)
                    a_disp = int(a_val) if a_val.is_integer() else round(a_val, 2)
                    return h_val, a_val, f"{h_disp}-{a_disp}"
                except ValueError:
                    return None
    return None


def _extract_scores_from_result(raw_res: str) -> tuple[float, float] | None:
    if not raw_res:
        return None
    parsed = parse_score_input(raw_res)
    return (parsed[0], parsed[1]) if parsed else None


def describe_score_outcomes(raw_res: str) -> tuple[str, str]:
    scores = _extract_scores_from_result(raw_res)
    if not scores:
        return raw_res, "-"
    h_val, a_val = scores
    x12 = "1" if h_val > a_val else ("2" if a_val > h_val else "X")
    tot_sum = h_val + a_val
    tot_disp = int(tot_sum) if float(tot_sum).is_integer() else round(float(tot_sum), 2)
    return x12, str(tot_disp)


def _eval_half_line(leg: dict, line_val: float, raw_res: str) -> float | None:
    m_type = leg.get("market", "h2h")
    pick = leg.get("pick", "")
    scores = _extract_scores_from_result(raw_res)
    if scores is None:
        return None
    h_goals, a_goals = scores
    if m_type == "h2h":
        if pick == "1":
            return 1.0 if h_goals > a_goals else -1.0
        if pick == "2":
            return 1.0 if a_goals > h_goals else -1.0
        if pick == "X":
            return 1.0 if h_goals == a_goals else -1.0
        return None
    if m_type == "spreads":
        diff = ((h_goals + line_val) - a_goals) if pick == "home" else ((a_goals - line_val) - h_goals)
        return 1.0 if diff > 0 else (0.0 if diff == 0 else -1.0)
    if m_type == "totals":
        tot = h_goals + a_goals
        if pick == "over":
            return 1.0 if tot > line_val else (0.0 if tot == line_val else -1.0)
        return 1.0 if tot < line_val else (0.0 if tot == line_val else -1.0)
    return None


def evaluate_leg(leg: dict, raw_res: str | None) -> dict:
    if not raw_res:
        return {"state": "pending", "factor": 0.0}
    m_type = leg.get("market", "h2h")
    if m_type == "h2h":
        w = _eval_half_line(leg, 0.0, raw_res)
        if w is None:
            return {"state": "pending", "factor": 0.0}
        return {"state": "won" if w > 0 else "lost", "factor": 1.0 if w > 0 else 0.0}

    line_val = float(leg.get("line", 0.0))
    frac = round(abs(line_val) % 1.0, 2)
    if frac in {0.25, 0.75}:
        w1 = _eval_half_line(leg, round(line_val - 0.25, 2), raw_res)
        w2 = _eval_half_line(leg, round(line_val + 0.25, 2), raw_res)
        if w1 is None or w2 is None:
            return {"state": "pending", "factor": 0.0}
        avg_w = (w1 + w2) / 2.0
    else:
        w = _eval_half_line(leg, line_val, raw_res)
        if w is None:
            return {"state": "pending", "factor": 0.0}
        avg_w = w

    if avg_w == 1.0:
        return {"state": "won", "factor": 1.0}
    if avg_w == 0.5:
        return {"state": "half_won", "factor": 0.5}
    if avg_w == 0.0:
        return {"state": "push", "factor": None}
    if avg_w == -0.5:
        return {"state": "half_lost", "factor": 0.0}
    return {"state": "lost", "factor": 0.0}


def evaluate_combo(legs: list[dict], amount: float, results: dict[str, str]) -> dict:
    has_pending = has_half_won = has_half_lost = has_push = False
    effective_odds = 1.0
    for leg in legs:
        ev_leg = evaluate_leg(leg, resolve_leg_result(results, leg))
        st = ev_leg["state"]
        if st == "pending":
            has_pending = True
            continue
        if st == "lost":
            return {"status": "lost", "payout": 0.0, "user_net": round(-amount, 2), "house_net": round(amount, 2)}
        if st == "push":
            has_push = True
        elif st == "half_won":
            has_half_won = True
            effective_odds *= (0.5 * float(leg["odds"]) + 0.5)
        elif st == "half_lost":
            has_half_lost = True
            effective_odds *= 0.5
        elif st == "won":
            effective_odds *= float(leg["odds"])

    if has_pending:
        return {"status": "pending", "payout": 0.0, "user_net": 0.0, "house_net": 0.0}

    bonus_mult = get_multi_leg_bonus_multiplier(len(legs))
    payout = round(effective_odds * bonus_mult * amount, 2)
    status = (
        "half_won"
        if has_half_won
        else ("half_lost" if has_half_lost else ("push" if has_push and payout == round(amount, 2) else "won"))
    )
    return {"status": status, "payout": payout, "user_net": round(payout - amount, 2), "house_net": round(amount - payout, 2)}


def recalculate_and_apply_payouts() -> float:
    results = get_results()
    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    total_delta_paid = 0.0
    with get_db_conn() as conn:
        cur = conn.cursor()
        cur.execute("BEGIN IMMEDIATE")
        rows = cur.execute("SELECT id, user_id, username, amount, paid_payout, legs_json FROM combos ORDER BY id ASC").fetchall()
        for cid, uid, uname, amt, paid_payout, legs_json in rows:
            legs = json.loads(legs_json)
            ev = evaluate_combo(legs, float(amt), results)
            target_payout = round(float(ev["payout"]), 2) if ev["status"] != "pending" else 0.0
            prev_paid = round(float(paid_payout or 0.0), 2)
            diff = round(target_payout - prev_paid, 2)
            if diff != 0.0:
                bal_row = cur.execute("SELECT balance, username FROM user_balances WHERE user_id = ?", (uid,)).fetchone()
                cur_bal = round(float(bal_row[0] or 0.0), 2) if bal_row else 0.0
                final_uname = uname or (bal_row[1] if bal_row and bal_row[1] else str(uid))
                cur.execute(
                    """
                    INSERT INTO user_balances (user_id, username, balance, updated_at)
                    VALUES (?, ?, ?, ?)
                    ON CONFLICT(user_id) DO UPDATE SET
                        username = excluded.username, balance = excluded.balance, updated_at = excluded.updated_at
                    """,
                    (uid, final_uname, round(cur_bal + diff, 2), now_str),
                )
                cur.execute("UPDATE combos SET paid_payout = ? WHERE id = ?", (target_payout, cid))
                total_delta_paid = round(total_delta_paid + diff, 2)
        conn.commit()
    return total_delta_paid


def hide_user_combo_for_user(combo_id: int, user_id: int) -> bool:
    with get_db_conn() as conn:
        row = conn.execute(
            "SELECT legs_json, amount FROM combos WHERE id = ? AND user_id = ? AND COALESCE(user_hidden, 0) = 0",
            (combo_id, user_id),
        ).fetchone()
        if not row:
            return False
        ev = evaluate_combo(json.loads(row[0]), float(row[1]), get_results())
        if ev["status"] == "pending":
            return False
        cur = conn.execute(
            "UPDATE combos SET user_hidden = 1 WHERE id = ? AND user_id = ?",
            (combo_id, user_id),
        )
        conn.commit()
        return cur.rowcount > 0


def hide_combos_before_date(cutoff_date: str) -> int:
    cutoff_ts = f"{cutoff_date.strip()} 00:00:00"
    with get_db_conn() as conn:
        cur = conn.execute(
            "UPDATE combos SET user_hidden = 1 WHERE created_at < ? AND COALESCE(user_hidden, 0) = 0",
            (cutoff_ts,),
        )
        conn.commit()
        return cur.rowcount


def is_match_closed(match_key: str) -> bool:
    info = MATCHES.get(match_key)
    if not info:
        return True
    if info.get("closed"):
        return True
    kickoff_str = info.get("kickoff_kst")
    if kickoff_str:
        kickoff_dt = datetime.strptime(kickoff_str, "%Y-%m-%d %H:%M").replace(tzinfo=KST)
        if now_kst() >= kickoff_dt:
            return True
    return False


def format_match_label(match_key: str, fallback_name: str = "") -> str:
    info = MATCHES.get(match_key, {})
    kickoff = info.get("kickoff_kst", "")
    short_time = kickoff[5:] if len(kickoff) >= 16 else kickoff
    league = info.get("league", "")
    name = info.get("name") or fallback_name or match_key
    prefix = f"[{league}] " if league else ""
    return f"{prefix}{name} ({short_time})" if short_time else f"{prefix}{name}"


def _get_home_away_names(match_key: str) -> tuple[str, str]:
    info = MATCHES.get(match_key, {})
    home, away = info.get("home_team"), info.get("away_team")
    if home and away:
        return str(home), str(away)
    raw = str(info.get("name", match_key))
    if " vs " in raw:
        h, a = raw.split(" vs ", 1)
        return h.strip(), a.strip()
    return raw, ""


async def send_or_edit(update: Update, text: str, reply_markup=None, parse_mode: str | None = None, from_message: bool = False):
    if from_message and update.message:
        await update.message.reply_text(text, reply_markup=reply_markup, parse_mode=parse_mode)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup, parse_mode=parse_mode)
    elif update.message:
        await update.message.reply_text(text, reply_markup=reply_markup, parse_mode=parse_mode)


def format_coupon_summary(legs: list[dict], lang: str) -> str:
    if not legs:
        return t(lang, "coupon_empty")
    lines = [t(lang, "coupon_header", count=len(legs))]
    for idx, leg in enumerate(legs, start=1):
        lines.append(f"{idx}. {leg['match_name']} → **{pick_label(lang, leg)}** (@{leg['odds']})")
    bonus_mult = get_multi_leg_bonus_multiplier(len(legs))
    if bonus_mult > 1.0:
        bonus_pct = int(round((bonus_mult - 1.0) * 100))
        lines.append(t(lang, "bonus_odds", bonus=f"{bonus_mult:.2f}", pct=bonus_pct))
    lines.append(t(lang, "total_odds", odds=calc_total_odds(legs)))
    return "\n".join(lines)


def save_combo(user, legs: list[dict], amount: float) -> tuple[bool, float, str, str]:
    leg_count = len(legs)
    total_odds = calc_total_odds(legs)
    potential = round(total_odds * float(amount), 2)
    amt_f = round(float(amount), 2)
    with get_db_conn() as conn:
        cur = conn.cursor()
        cur.execute("BEGIN IMMEDIATE")
        row = cur.execute("SELECT balance FROM user_balances WHERE user_id = ?", (user.id,)).fetchone()
        cur_bal = round(float(row[0] or 0.0), 2) if row else 0.0
        if cur_bal < amt_f:
            conn.rollback()
            return False, total_odds, fmt_num(potential), fmt_num(cur_bal)
        new_bal = round(cur_bal - amt_f, 2)
        uname = user.username or user.full_name or str(user.id)
        now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        active_cycle_id = _get_or_create_active_cycle(cur, user.id, now_str)
        cur.execute(
            """
            INSERT INTO user_balances (user_id, username, balance, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(user_id) DO UPDATE SET
                username = excluded.username, balance = excluded.balance, updated_at = excluded.updated_at
            """,
            (user.id, uname, new_bal, now_str),
        )
        cur.execute(
            """
            INSERT INTO combos (user_id, username, leg_count, total_odds, amount, potential_return, paid_payout, user_hidden, cycle_id, legs_json, created_at)
            VALUES (?, ?, ?, ?, ?, ?, 0.0, 0, ?, ?, ?)
            """,
            (user.id, uname, leg_count, total_odds, amt_f, potential, active_cycle_id, json.dumps(legs, ensure_ascii=False), now_str),
        )
        conn.commit()
    return True, total_odds, fmt_num(potential), fmt_num(new_bal)


def get_coupon_keyboard(has_legs: bool, lang: str) -> InlineKeyboardMarkup:
    rows = [[InlineKeyboardButton(t(lang, "btn_add_match"), callback_data="menu_sports")]]
    if has_legs:
        rows.append([
            InlineKeyboardButton(t(lang, "btn_choose_amount"), callback_data="choose_amount"),
            InlineKeyboardButton(t(lang, "btn_clear"), callback_data="clear_coupon"),
        ])
    rows.append([InlineKeyboardButton(t(lang, "btn_my_combos"), callback_data="my_bets_menu")])
    rows.append([InlineKeyboardButton(t(lang, "btn_lang_toggle"), callback_data="toggle_lang")])
    return InlineKeyboardMarkup(rows)


def build_admin_panel() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("➕ 버튼으로 경기 등록", callback_data="adm_wizard_start")],
        [
            InlineKeyboardButton("📋 등록 경기 목록", callback_data="adm_list|0"),
            InlineKeyboardButton("🗑 경기 삭제", callback_data="adm_del_list|0"),
        ],
        [
            InlineKeyboardButton("🔒/🔓 마감 토글", callback_data="adm_close_list"),
            InlineKeyboardButton("⚽ 스코어 정산/초기화", callback_data="adm_settle_list"),
        ],
        [
            InlineKeyboardButton("🔍 경기별 배팅 조회", callback_data="adm_mbets_sports"),
            InlineKeyboardButton("🔎 이용자 검색", callback_data="adm_user_search"),
        ],
        [
            InlineKeyboardButton("📊 정산 요약", callback_data="admin_summary"),
            InlineKeyboardButton("💰 머니/환전 관리", callback_data="money_menu"),
        ],
        [
            InlineKeyboardButton("🗑 배팅 내역 삭제", callback_data="adm_del_users|0"),
            InlineKeyboardButton("🧹 이전 내역 숨김", callback_data="adm_hide_before"),
        ],
    ])


async def admin_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    register_seen_user(user)
    if not is_admin(user.id):
        await update.message.reply_text("관리자 전용입니다.")
        return
    context.user_data.pop("adm_wizard", None)
    context.user_data.pop("awaiting_hide_before_date", None)
    context.user_data.pop("awaiting_user_search", None)
    context.user_data.pop("pending_force_withdraw", None)
    await update.message.reply_text("🛠 **관리자 패널**", reply_markup=build_admin_panel(), parse_mode="Markdown")


async def start_admin_wizard(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["adm_wizard"] = {"step": "sport", "data": {}}
    kb = InlineKeyboardMarkup([
        [
            InlineKeyboardButton("⚽ 축구", callback_data="adm_sport|football"),
            InlineKeyboardButton("🏀 농구", callback_data="adm_sport|basketball"),
        ],
        [
            InlineKeyboardButton("⚾ 야구", callback_data="adm_sport|baseball"),
            InlineKeyboardButton("🥊 UFC/MMA", callback_data="adm_sport|mma"),
        ],
        [InlineKeyboardButton("❌ 취소", callback_data="adm_cancel")],
    ])
    await send_or_edit(update, "1/5 단계: **종목**을 버튼으로 선택하세요.", reply_markup=kb, parse_mode="Markdown")


def _format_status_badge(ev: dict, amt: float, lang: str, detail: bool = False) -> str:
    st, payout_str, amt_str = ev["status"], fmt_num(ev["payout"]), fmt_num(amt)
    key_map = {
        ("won", True): "won_detail", ("won", False): "won_short",
        ("half_won", True): "half_won_detail", ("half_won", False): "half_won_short",
        ("push", True): "push_detail", ("push", False): "push_short",
        ("half_lost", True): "half_lost_detail", ("half_lost", False): "half_lost_short",
        ("lost", True): "lost_detail", ("lost", False): "lost_short",
    }
    k = key_map.get((st, detail), "pending_detail" if detail else "pending_short")
    return t(lang, k, payout=payout_str, amt=amt_str)


def _format_user_combo_card(cid: int, leg_cnt: int, t_odds: float, amt: float, pot: float, legs: list[dict], ev: dict, dt: str, lang: str) -> str:
    kind = t(lang, "single") if leg_cnt == 1 else t(lang, "express_n", n=leg_cnt)
    leg_lines = [f" • {l.get('match_name', '')} → **{pick_label(lang, l)}** (@{l.get('odds', '-')})" for l in legs]
    status_line = f"{t(lang, 'pending_short')} | `{dt}`" if ev["status"] == "pending" else f"{_format_status_badge(ev, amt, lang)} | `{dt}`"
    bonus_mult = get_multi_leg_bonus_multiplier(len(legs))
    bonus_pct = int(round((bonus_mult - 1.0) * 100))
    if lang == "uz":
        extra = [f"• **Bonus koeffitsiyent** : `x{bonus_mult:.2f} (+{bonus_pct}%)`"] if bonus_mult > 1.0 else []
        return "\n".join([
            f"`#{cid}` **{kind}** : `{len(legs)} ta o‘yin`",
            *leg_lines,
            *extra,
            f"• **Koeffitsiyent** : `@{t_odds}`",
            f"• **Stavka summasi** : `{fmt_num(amt)}`",
            f"• **Yutuq summasi** : `{fmt_num(pot)}`",
            "",
            status_line,
        ])
    extra = [f"• **보너스 배당** : `x{bonus_mult:.2f} (+{bonus_pct}%)`"] if bonus_mult > 1.0 else []
    return "\n".join([
        f"`#{cid}` **{kind}** : `{len(legs)}경기`",
        *leg_lines,
        *extra,
        f"• **배당** : `@{t_odds}`",
        f"• **배팅금액** : `{fmt_num(amt)}`",
        f"• **당첨금액** : `{fmt_num(pot)}`",
        "",
        status_line,
    ])


async def show_admin_user_search_prompt(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["awaiting_user_search"] = True
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("📋 전체 이용자 목록 보기", callback_data="adm_usearch_list|0|")],
        [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
    ])
    await send_or_edit(
        update,
        "🔎 **이용자 검색**\n• **사용자 ID** 또는 **닉네임**을 입력하세요.\n• 아무것도 입력하지 않고 전체 목록 버튼을 누르면 **전체 이용자**가 표시됩니다.",
        reply_markup=kb,
        parse_mode="Markdown",
    )


async def show_admin_user_search_results(update: Update, context: ContextTypes.DEFAULT_TYPE, query_str: str = "", page: int = 0, from_message: bool = False):
    users = search_users(query_str)
    q_label = query_str.strip() if query_str.strip() else "전체"
    if not users:
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("🔄 다시 검색", callback_data="adm_user_search")],
            [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
        ])
        await send_or_edit(update, f"🔎 검색어 `{q_label}`에 해당하는 이용자가 없습니다.", reply_markup=kb, parse_mode="Markdown", from_message=from_message)
        return

    per_page = 8
    total_pages = max(1, (len(users) + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))
    chunk = users[page * per_page : (page + 1) * per_page]

    kb_rows: list[list[InlineKeyboardButton]] = []
    for uid, uname, bal in chunk:
        roll = get_rolling_status(uid)
        kb_rows.append([
            InlineKeyboardButton(
                f"👤 {uname} ({uid}) | 보유 {fmt_num(bal)} | 롤링 {roll['rolling_pct']:.0f}%",
                callback_data=f"adm_udash|{uid}|{query_str}",
            )
        ])
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("⬅️ 이전", callback_data=f"adm_usearch_list|{page-1}|{query_str}"))
    if page < total_pages - 1:
        nav.append(InlineKeyboardButton("다음 ➡️", callback_data=f"adm_usearch_list|{page+1}|{query_str}"))
    if nav:
        kb_rows.append(nav)
    kb_rows.append([
        InlineKeyboardButton("🔎 다시 검색", callback_data="adm_user_search"),
        InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel"),
    ])
    await send_or_edit(
        update,
        f"🔎 **이용자 검색 결과 ({q_label})** — 총 `{len(users)}`명 ({page+1}/{total_pages})",
        reply_markup=InlineKeyboardMarkup(kb_rows),
        parse_mode="Markdown",
        from_message=from_message,
    )


async def show_admin_user_dashboard(update: Update, context: ContextTypes.DEFAULT_TYPE, target_uid: int, back_query: str = ""):
    results = get_results()
    bal_row = get_db_conn().execute(
        "SELECT COALESCE(username, CAST(user_id AS TEXT)), COALESCE(balance, 0) FROM user_balances WHERE user_id = ?",
        (target_uid,),
    ).fetchone()
    uname = bal_row[0] if bal_row else str(target_uid)
    cur_balance = round(float(bal_row[1] or 0.0), 2) if bal_row else 0.0
    charged_total = get_user_total_charged(target_uid)
    roll = get_rolling_status(target_uid)

    rows = get_db_conn().execute(
        "SELECT id, leg_count, total_odds, amount, potential_return, legs_json, created_at FROM combos WHERE user_id = ? ORDER BY id DESC",
        (target_uid,),
    ).fetchall()

    total_cnt = len(rows)
    pending_cnt = settled_cnt = won_cnt = lost_cnt = 0
    total_stake = total_payout = total_loss = 0.0
    pending_cards = []
    settled_cards = []

    for cid, leg_cnt, t_odds, amt, pot, legs_json, dt in rows:
        legs = json.loads(legs_json or "[]")
        amt_f = float(amt or 0.0)
        total_stake += amt_f
        ev = evaluate_combo(legs, amt_f, results)
        card = _format_user_combo_card(cid, leg_cnt, t_odds, amt_f, float(pot or 0.0), legs, ev, dt, "ko")
        if ev["status"] == "pending":
            pending_cnt += 1
            pending_cards.append(card)
        else:
            settled_cnt += 1
            if ev["status"] in {"won", "half_won", "push", "half_lost"}:
                won_cnt += 1
                total_payout += float(ev["payout"])
                if ev["payout"] < amt_f:
                    total_loss += round(amt_f - float(ev["payout"]), 2)
            else:
                lost_cnt += 1
                total_loss += amt_f
            settled_cards.append(card)

    win_rate = (won_cnt / settled_cnt * 100.0) if settled_cnt > 0 else 0.0
    user_net = round(total_payout - total_stake, 2)
    house_net = round(total_stake - total_payout, 2)
    roll_badge = "✅ 충족" if roll["satisfied"] else f"⚠️ 미달 (부족 {fmt_num(roll['remaining'])})"

    lines = [
        f"👤 **이용자 총괄 대시보드 — {uname}** (`{target_uid}`)",
        "",
        f"• **현재 보유머니:** `{fmt_num(cur_balance)}`",
        f"• **누적 충전액:** `{fmt_num(charged_total)}`",
        f"• **기준 충전 롤링 (100%):** `{fmt_num(roll['bet_since_charge'])}` / `{fmt_num(roll['required_rolling'])}` (`{roll['rolling_pct']:.1f}%` · {roll_badge})",
        f"• **전체 배팅:** `{total_cnt}`건 (진행중 `{pending_cnt}` / 완료 `{settled_cnt}`)",
        f"• **총 배팅금액:** `{fmt_num(total_stake)}`",
        f"• **총 당첨/환급액:** `{fmt_num(total_payout)}`",
        f"• **총 손실금액:** `{fmt_num(total_loss)}`",
        f"• **승률 (적중/완료):** `{win_rate:.1f}%` (`{won_cnt}`/`{settled_cnt}`)",
        f"• **이용자 순손익:** `{user_net:+}` (하우스 기준 `{house_net:+}`)",
    ]
    if pending_cards:
        lines.append("\n⏳ **진행중 배팅 (최근 3건)**")
        lines.append("\n────────────\n".join(pending_cards[:3]))
    if settled_cards:
        lines.append("\n✅ **과거/완료 배팅 (최근 4건)**")
        lines.append("\n────────────\n".join(settled_cards[:4]))

    kb = InlineKeyboardMarkup([
        [
            InlineKeyboardButton("💰 머니/환전 조정", callback_data=f"money_pick|{target_uid}"),
            InlineKeyboardButton("🗑 배팅 내역 삭제", callback_data=f"adm_ucombos|{target_uid}|0"),
        ],
        [
            InlineKeyboardButton("⬅️ 검색 목록", callback_data=f"adm_usearch_list|0|{back_query}"),
            InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel"),
        ],
    ])
    await send_or_edit(update, "\n".join(lines), reply_markup=kb, parse_mode="Markdown")


async def show_sports_menu(update: Update, context: ContextTypes.DEFAULT_TYPE, from_message: bool = False):
    user = update.effective_user
    register_seen_user(user)
    lang = get_user_lang(user.id, context)
    context.user_data["awaiting_custom_amount"] = False
    context.user_data.pop("awaiting_score_match", None)
    coupon = context.user_data.get("coupon", [])
    rows = [
        [InlineKeyboardButton(t(lang, "sport_football"), callback_data="sport|football"), InlineKeyboardButton(t(lang, "sport_basketball"), callback_data="sport|basketball")],
        [InlineKeyboardButton(t(lang, "sport_baseball"), callback_data="sport|baseball"), InlineKeyboardButton(t(lang, "sport_mma"), callback_data="sport|mma")],
        [InlineKeyboardButton(t(lang, "sport_all"), callback_data="sport|all")],
    ]
    if coupon:
        rows.append([InlineKeyboardButton(t(lang, "coupon_btn", count=len(coupon), odds=calc_total_odds(coupon)), callback_data="view_coupon")])
    rows.append([InlineKeyboardButton(t(lang, "btn_lang_toggle"), callback_data="toggle_lang")])
    if from_message and update.message:
        await update.message.reply_text(t(lang, "sports_title"), reply_markup=get_bottom_keyboard(lang), parse_mode="Markdown")
        await update.message.reply_text("👇", reply_markup=InlineKeyboardMarkup(rows))
    else:
        await send_or_edit(update, t(lang, "sports_title"), reply_markup=InlineKeyboardMarkup(rows), parse_mode="Markdown", from_message=from_message)


async def show_market_menu(update: Update, context: ContextTypes.DEFAULT_TYPE, sport_code: str, from_message: bool = False):
    lang = get_user_lang(update.effective_user.id, context)
    today_str = now_kst().strftime("%Y-%m-%d")
    sport_matches = [k for k, v in MATCHES.items() if not is_match_closed(k) and (sport_code == "all" or v.get("sport") == sport_code)]
    today_matches = [k for k in sport_matches if MATCHES[k].get("kickoff_kst", "").startswith(today_str)]
    sport_label_map = {
        "football": t(lang, "sport_football"),
        "basketball": t(lang, "sport_basketball"),
        "baseball": t(lang, "sport_baseball"),
        "mma": t(lang, "sport_mma"),
        "all": t(lang, "sport_all"),
    }
    rows = [
        [
            InlineKeyboardButton(t(lang, "market_today", count=len(today_matches)), callback_data=f"matches_list|{sport_code}|today|0"),
            InlineKeyboardButton(t(lang, "market_upcoming", count=len(sport_matches)), callback_data=f"matches_list|{sport_code}|all|0"),
        ],
        [InlineKeyboardButton(t(lang, "btn_back_sports"), callback_data="menu_sports")],
    ]
    await send_or_edit(update, t(lang, "market_title", sport_name=sport_label_map.get(sport_code, sport_code)), reply_markup=InlineKeyboardMarkup(rows), parse_mode="Markdown", from_message=from_message)


async def show_matches(update: Update, context: ContextTypes.DEFAULT_TYPE, sport_code: str = "all", scope: str = "all", page: int = 0, from_message: bool = False):
    lang = get_user_lang(update.effective_user.id, context)
    coupon = context.user_data.get("coupon", [])
    today_str = now_kst().strftime("%Y-%m-%d")
    sport_icons = {"football": "⚽", "basketball": "🏀", "baseball": "⚾", "mma": "🥊"}
    target_keys = [
        k for k, v in MATCHES.items()
        if (sport_code == "all" or v.get("sport") == sport_code)
        and (scope != "today" or v.get("kickoff_kst", "").startswith(today_str))
        and not is_match_closed(k)
    ]
    total_pages = max(1, (len(target_keys) + MATCHES_PER_PAGE - 1) // MATCHES_PER_PAGE)
    page = max(0, min(page, total_pages - 1))
    page_keys = target_keys[page * MATCHES_PER_PAGE : (page + 1) * MATCHES_PER_PAGE]
    keyboard = []
    for key in page_keys:
        info = MATCHES[key]
        icon = sport_icons.get(info.get("sport", ""), "🏟")
        picked = [pick_label(lang, leg) for leg in coupon if leg["match_key"] == key]
        mark = f" [{', '.join(picked)}]" if picked else ""
        keyboard.append([InlineKeyboardButton(f"{icon} {format_match_label(key)}{mark}", callback_data=f"match|{key}|{sport_code}|{scope}|{page}")])
    if not keyboard:
        keyboard.append([InlineKeyboardButton(t(lang, "sport_all"), callback_data="matches_list|all|all|0")])
    if len(target_keys) > MATCHES_PER_PAGE:
        keyboard.append([
            InlineKeyboardButton(t(lang, "btn_prev_page"), callback_data=f"matches_list|{sport_code}|{scope}|{max(0, page-1)}"),
            InlineKeyboardButton(f"{page+1} / {total_pages}", callback_data=f"matches_list|{sport_code}|{scope}|{page}"),
            InlineKeyboardButton(t(lang, "btn_next_page"), callback_data=f"matches_list|{sport_code}|{scope}|{min(total_pages-1, page+1)}"),
        ])
    bottom_row = []
    if coupon:
        bottom_row.append(InlineKeyboardButton(t(lang, "coupon_btn", count=len(coupon), odds=calc_total_odds(coupon)), callback_data="view_coupon"))
    bottom_row.append(InlineKeyboardButton(t(lang, "btn_my_combos"), callback_data="my_bets_menu"))
    keyboard.append(bottom_row)
    keyboard.append([InlineKeyboardButton(t(lang, "btn_back"), callback_data=f"sport|{sport_code}")])
    await send_or_edit(update, t(lang, "select_match", page=page + 1, total_pages=total_pages) if target_keys else t(lang, "no_sport_matches"), reply_markup=InlineKeyboardMarkup(keyboard), from_message=from_message)


async def show_match_markets(update: Update, context: ContextTypes.DEFAULT_TYPE, match_key: str, sport_code: str = "all", scope: str = "all", page: int = 0):
    lang = get_user_lang(update.effective_user.id, context)
    if is_match_closed(match_key) or match_key not in MATCHES:
        kb = InlineKeyboardMarkup([[InlineKeyboardButton(t(lang, "btn_back"), callback_data=f"matches_list|{sport_code}|{scope}|{page}")]])
        await update.callback_query.edit_message_text(t(lang, "closed_msg"), reply_markup=kb)
        return
    info = MATCHES[match_key]
    home_team, away_team = _get_home_away_names(match_key)
    odds = info.get("odds", {})
    spreads = info.get("spreads", [])
    totals = info.get("totals", [])
    rows: list[list[InlineKeyboardButton]] = []

    def _team_header_row():
        return [InlineKeyboardButton(home_team, callback_data="noop"), InlineKeyboardButton(away_team, callback_data="noop")] if home_team and away_team else None

    h2h_row = [InlineKeyboardButton(f"{t(lang, 'picks')[code]} @{odds[code]}", callback_data=f"addleg|{match_key}|h2h|{code}|0|{odds[code]}") for code in ("1", "X", "2") if odds.get(code, 0) > 0]
    if h2h_row:
        rows.append([InlineKeyboardButton(t(lang, "sec_1x2"), callback_data="noop")])
        if hdr := _team_header_row():
            rows.append(hdr)
        rows.append(h2h_row)
    if spreads and info.get("sport") != "mma":
        rows.append([InlineKeyboardButton(t(lang, "sec_handicap"), callback_data="noop")])
        if hdr := _team_header_row():
            rows.append(hdr)
        for sp in spreads:
            lv = float(sp["line"])
            rows.append([
                InlineKeyboardButton(f"1 ({lv:+g}) @{sp['home_odds']}", callback_data=f"addleg|{match_key}|spreads|home|{lv}|{sp['home_odds']}"),
                InlineKeyboardButton(f"2 ({-lv:+g}) @{sp['away_odds']}", callback_data=f"addleg|{match_key}|spreads|away|{lv}|{sp['away_odds']}"),
            ])
    if totals and info.get("sport") != "mma":
        rows.append([InlineKeyboardButton(t(lang, "sec_totals"), callback_data="noop")])
        if hdr := _team_header_row():
            rows.append(hdr)
        over_txt, under_txt = ("O", "U") if lang == "ko" else ("K", "KM")
        for tot in totals:
            pt = float(tot["point"])
            rows.append([
                InlineKeyboardButton(f"{over_txt} {pt:g} @{tot['over_odds']}", callback_data=f"addleg|{match_key}|totals|over|{pt}|{tot['over_odds']}"),
                InlineKeyboardButton(f"{under_txt} {pt:g} @{tot['under_odds']}", callback_data=f"addleg|{match_key}|totals|under|{pt}|{tot['under_odds']}"),
            ])
    rows.append([InlineKeyboardButton(t(lang, "btn_back"), callback_data=f"matches_list|{sport_code}|{scope}|{page}")])
    await update.callback_query.edit_message_text(t(lang, "select_pick_for", match=format_match_label(match_key)), reply_markup=InlineKeyboardMarkup(rows), parse_mode="Markdown")


async def show_profile(update: Update, context: ContextTypes.DEFAULT_TYPE, from_message: bool = False):
    user = update.effective_user
    register_seen_user(user)
    lang = get_user_lang(user.id, context)
    with get_db_conn() as conn:
        cnt, total_amt = conn.execute("SELECT COUNT(*), COALESCE(SUM(amount), 0) FROM combos WHERE user_id = ?", (user.id,)).fetchone()
    rolling_str = format_user_rolling_text(user.id, lang)
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton(t(lang, "btn_lang_toggle"), callback_data="toggle_lang")],
        [InlineKeyboardButton(t(lang, "btn_back_sports"), callback_data="menu_sports")],
    ])
    await send_or_edit(
        update,
        t(
            lang,
            "profile_title",
            user=user.username or user.full_name,
            uid=user.id,
            balance=_clean_num(get_user_balance(user.id)),
            lang_label=t(lang, "lang_name"),
            cnt=cnt,
            stake=fmt_num(total_amt or 0),
            rolling=rolling_str,
        ),
        reply_markup=kb,
        parse_mode="Markdown",
        from_message=from_message,
    )


async def show_my_bets_menu(update: Update, context: ContextTypes.DEFAULT_TYPE, from_message: bool = False):
    user_id = update.effective_user.id
    lang = get_user_lang(user_id, context)
    rolling_str = format_user_rolling_text(user_id, lang)
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton(t(lang, "btn_filter_pending"), callback_data="my_combos|pending"), InlineKeyboardButton(t(lang, "btn_filter_settled"), callback_data="my_combos|settled")],
        [InlineKeyboardButton(t(lang, "btn_filter_all"), callback_data="my_combos|all")],
        [InlineKeyboardButton(t(lang, "btn_back_sports"), callback_data="menu_sports")],
    ])
    await send_or_edit(update, t(lang, "my_bets_menu", rolling=rolling_str), reply_markup=kb, parse_mode="Markdown", from_message=from_message)


async def show_my_combos_list(update: Update, context: ContextTypes.DEFAULT_TYPE, mode: str = "all", from_message: bool = False):
    user_id = update.effective_user.id
    lang = get_user_lang(user_id, context)
    results = get_results()
    with get_db_conn() as conn:
        rows = conn.execute(
            """
            SELECT id, leg_count, total_odds, amount, potential_return, legs_json, created_at
            FROM combos
            WHERE user_id = ? AND COALESCE(user_hidden, 0) = 0
            ORDER BY id DESC
            LIMIT 25
            """,
            (user_id,),
        ).fetchall()
    filtered = []
    for cid, leg_cnt, t_odds, amt, pot, legs_json, dt in rows:
        legs = json.loads(legs_json)
        ev = evaluate_combo(legs, float(amt), results)
        if mode == "pending" and ev["status"] != "pending":
            continue
        if mode == "settled" and ev["status"] == "pending":
            continue
        filtered.append((cid, leg_cnt, t_odds, float(amt), float(pot), legs, ev, dt))

    shown = filtered[:10]
    text = (
        t(lang, "no_user_combos")
        if not shown
        else (t(lang, "my_combos_title", mode=t(lang, f"mode_{mode}")) + "\n\n" + "\n\n────────────\n\n".join(_format_user_combo_card(*x, lang) for x in shown))
    )
    kb_rows: list[list[InlineKeyboardButton]] = []
    del_btns = [
        InlineKeyboardButton(
            t(lang, "btn_del_combo", cid=cid, kind=t(lang, "single") if leg_cnt == 1 else t(lang, "express_short_n", n=leg_cnt)),
            callback_data=f"del_my_combo|{cid}|{mode}",
        )
        for cid, leg_cnt, _, _, _, _, ev, _ in shown
        if ev["status"] != "pending"
    ]
    for i in range(0, len(del_btns), 2):
        kb_rows.append(del_btns[i : i + 2])
    kb_rows.append([
        InlineKeyboardButton(t(lang, "btn_back"), callback_data="my_bets_menu"),
        InlineKeyboardButton(t(lang, "btn_back_sports"), callback_data="menu_sports"),
    ])
    await send_or_edit(update, text, reply_markup=InlineKeyboardMarkup(kb_rows), parse_mode="Markdown", from_message=from_message)


async def show_admin_delete_users_list(update: Update, context: ContextTypes.DEFAULT_TYPE, page: int = 0):
    rows = get_db_conn().execute(
        """
        SELECT user_id, COALESCE(username, CAST(user_id AS TEXT)), COUNT(*), COALESCE(SUM(amount), 0)
        FROM combos
        GROUP BY user_id
        ORDER BY MAX(id) DESC
        """
    ).fetchall()
    if not rows:
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")]])
        await send_or_edit(update, "배팅 내역이 있는 이용자가 없습니다.", reply_markup=kb)
        return

    per_page = 8
    total_pages = max(1, (len(rows) + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))
    chunk = rows[page * per_page : (page + 1) * per_page]

    kb_rows: list[list[InlineKeyboardButton]] = []
    for uid, uname, cnt, total_amt in chunk:
        kb_rows.append([
            InlineKeyboardButton(
                f"👤 {uname} ({uid}) | {cnt}건 · {fmt_num(total_amt)}",
                callback_data=f"adm_ucombos|{uid}|0",
            )
        ])

    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("⬅️ 이전", callback_data=f"adm_del_users|{page-1}"))
    if page < total_pages - 1:
        nav.append(InlineKeyboardButton("다음 ➡️", callback_data=f"adm_del_users|{page+1}"))
    if nav:
        kb_rows.append(nav)
    kb_rows.append([InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")])

    await send_or_edit(
        update,
        f"🗑 **배팅 내역 삭제 — 이용자 선택** ({page+1}/{total_pages})\n내역을 조회·삭제할 이용자를 선택하세요:",
        reply_markup=InlineKeyboardMarkup(kb_rows),
        parse_mode="Markdown",
    )


async def show_admin_user_combos_list(update: Update, context: ContextTypes.DEFAULT_TYPE, target_uid: int, page: int = 0):
    results = get_results()
    rows = get_db_conn().execute(
        "SELECT id, username, leg_count, total_odds, amount, legs_json, created_at FROM combos WHERE user_id = ? ORDER BY id DESC",
        (target_uid,),
    ).fetchall()
    if not rows:
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("⬅️ 이용자 목록", callback_data="adm_del_users|0")],
            [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
        ])
        await send_or_edit(update, f"이용자(`{target_uid}`)의 남은 배팅 내역이 없습니다.", reply_markup=kb, parse_mode="Markdown")
        return

    uname = rows[0][1] or str(target_uid)
    per_page = 5
    total_pages = max(1, (len(rows) + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))
    chunk = rows[page * per_page : (page + 1) * per_page]

    lines = [f"🗑 **{uname}** (`{target_uid}`) 배팅 내역 ({page+1}/{total_pages})\n"]
    kb_rows: list[list[InlineKeyboardButton]] = []
    for cid, _, leg_cnt, t_odds, amt, legs_json, dt in chunk:
        legs = json.loads(legs_json)
        ev = evaluate_combo(legs, float(amt), results)
        st_txt = "대기중" if ev["status"] == "pending" else ev["status"]
        legs_summary = " / ".join(f"{l.get('match_name', '')}({pick_label('ko', l)})" for l in legs)
        lines.append(f"• `#{cid}` [{st_txt}] @{t_odds} · {fmt_num(amt)} (`{dt}`)\n └ {legs_summary}")
        kb_rows.append([
            InlineKeyboardButton(f"🗑 #{cid} 삭제", callback_data=f"adm_del_combo|{target_uid}|{cid}|{page}"),
            InlineKeyboardButton(f"💸 #{cid} 삭제+환급", callback_data=f"adm_del_combo_ref|{target_uid}|{cid}|{page}"),
        ])

    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("⬅️ 이전", callback_data=f"adm_ucombos|{target_uid}|{page-1}"))
    if page < total_pages - 1:
        nav.append(InlineKeyboardButton("다음 ➡️", callback_data=f"adm_ucombos|{target_uid}|{page+1}"))
    if nav:
        kb_rows.append(nav)
    kb_rows.append([
        InlineKeyboardButton("⬅️ 이용자 목록", callback_data="adm_del_users|0"),
        InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel"),
    ])
    await send_or_edit(update, "\n".join(lines), reply_markup=InlineKeyboardMarkup(kb_rows), parse_mode="Markdown")


def _infer_sport_for_match(match_key: str, fallback_name: str = "") -> str:
    info = MATCHES.get(match_key)
    if info and info.get("sport"):
        return str(info["sport"])
    low = f"{match_key} {fallback_name}".lower()
    if any(k in low for k in ("ufc", "mma", "격투")):
        return "mma"
    if any(k in low for k in ("nba", "kbl", "농구", "basketball")):
        return "basketball"
    if any(k in low for k in ("kbo", "mlb", "야구", "baseball")):
        return "baseball"
    return "football"


def _collect_all_bet_matches() -> dict[str, dict]:
    registry: dict[str, dict] = {}
    for mk, info in MATCHES.items():
        registry[mk] = {
            "match_key": mk,
            "sport": info.get("sport") or _infer_sport_for_match(mk, info.get("name", "")),
            "name": format_match_label(mk),
            "kickoff_kst": info.get("kickoff_kst", ""),
            "deleted": False,
            "count": 0,
            "stake": 0.0,
        }

    rows = get_db_conn().execute("SELECT amount, legs_json FROM combos ORDER BY id DESC").fetchall()
    for amt, legs_json in rows:
        legs = json.loads(legs_json or "[]")
        seen_keys = set()
        for leg in legs:
            mk = str(leg.get("match_key", ""))
            if not mk:
                continue
            if mk not in registry:
                leg_name = leg.get("match_name") or mk
                registry[mk] = {
                    "match_key": mk,
                    "sport": _infer_sport_for_match(mk, leg_name),
                    "name": f"{leg_name} [삭제됨]",
                    "kickoff_kst": "",
                    "deleted": True,
                    "count": 0,
                    "stake": 0.0,
                }
            if mk not in seen_keys:
                seen_keys.add(mk)
                registry[mk]["count"] += 1
                registry[mk]["stake"] += float(amt or 0.0)
    return registry


def _get_combos_for_match(match_key: str) -> list[tuple]:
    target_info = MATCHES.get(match_key, {})
    target_ev_key = target_info.get("event_key")
    rows = get_db_conn().execute(
        "SELECT id, user_id, username, leg_count, total_odds, amount, potential_return, legs_json, created_at FROM combos ORDER BY id DESC"
    ).fetchall()
    matched = []
    for row in rows:
        legs = json.loads(row[7] or "[]")
        hit = False
        for leg in legs:
            if str(leg.get("match_key")) == str(match_key):
                hit = True
                break
            if target_ev_key and leg.get("event_key") == target_ev_key:
                hit = True
                break
        if hit:
            matched.append((*row[:7], legs, row[8]))
    return matched


async def show_admin_match_bets_sports(update: Update, context: ContextTypes.DEFAULT_TYPE):
    registry = _collect_all_bet_matches()
    counts = {s: 0 for s in ("football", "basketball", "baseball", "mma")}
    for item in registry.values():
        sp = item.get("sport", "football")
        if sp in counts:
            counts[sp] += 1
    kb = InlineKeyboardMarkup([
        [
            InlineKeyboardButton(f"⚽ 축구 ({counts['football']})", callback_data="adm_mbets_matches|football|0"),
            InlineKeyboardButton(f"🏀 농구 ({counts['basketball']})", callback_data="adm_mbets_matches|basketball|0"),
        ],
        [
            InlineKeyboardButton(f"⚾ 야구 ({counts['baseball']})", callback_data="adm_mbets_matches|baseball|0"),
            InlineKeyboardButton(f"🥊 UFC/MMA ({counts['mma']})", callback_data="adm_mbets_matches|mma|0"),
        ],
        [InlineKeyboardButton(f"🌐 전체 경기 ({len(registry)})", callback_data="adm_mbets_matches|all|0")],
        [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
    ])
    await send_or_edit(
        update,
        "🔍 **경기별 배팅 조회 — 종목 선택**\n진행중·완료·삭제된 경기까지 모두 포함됩니다. 종목을 선택하세요:",
        reply_markup=kb,
        parse_mode="Markdown",
    )


async def show_admin_match_bets_matches(update: Update, context: ContextTypes.DEFAULT_TYPE, sport_code: str = "all", page: int = 0):
    registry = _collect_all_bet_matches()
    results = get_results()
    items = [v for v in registry.values() if sport_code == "all" or v.get("sport") == sport_code]
    items.sort(key=lambda x: (x.get("kickoff_kst") or "9999-99-99", x["match_key"]), reverse=True)

    sport_names = {
        "football": "⚽ 축구",
        "basketball": "🏀 농구",
        "baseball": "⚾ 야구",
        "mma": "🥊 UFC/MMA",
        "all": "🌐 전체",
    }
    title_sport = sport_names.get(sport_code, sport_code)

    if not items:
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("⬅️ 종목 선택", callback_data="adm_mbets_sports")],
            [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
        ])
        await send_or_edit(update, f"{title_sport} 종목에 해당하는 배팅/경기 기록이 없습니다.", reply_markup=kb)
        return

    per_page = 8
    total_pages = max(1, (len(items) + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))
    chunk = items[page * per_page : (page + 1) * per_page]

    kb_rows: list[list[InlineKeyboardButton]] = []
    for item in chunk:
        mk = item["match_key"]
        score = results.get(mk)
        status_tag = f"[{score}]" if score else ("🔒" if is_match_closed(mk) else "🔓")
        kb_rows.append([
            InlineKeyboardButton(
                f"{status_tag} {item['name']} ({item['count']}건)",
                callback_data=f"adm_mbets_users|{mk}|0|{sport_code}",
            )
        ])

    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("⬅️ 이전", callback_data=f"adm_mbets_matches|{sport_code}|{page-1}"))
    if page < total_pages - 1:
        nav.append(InlineKeyboardButton("다음 ➡️", callback_data=f"adm_mbets_matches|{sport_code}|{page+1}"))
    if nav:
        kb_rows.append(nav)
    kb_rows.append([
        InlineKeyboardButton("⬅️ 종목 선택", callback_data="adm_mbets_sports"),
        InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel"),
    ])

    await send_or_edit(
        update,
        f"🔍 **경기별 배팅 조회 — {title_sport}** ({page+1}/{total_pages})\n배팅 내역을 확인할 경기를 선택하세요:",
        reply_markup=InlineKeyboardMarkup(kb_rows),
        parse_mode="Markdown",
    )


async def show_admin_match_bets_users(update: Update, context: ContextTypes.DEFAULT_TYPE, match_key: str, page: int = 0, sport_code: str = "all"):
    matched_combos = _get_combos_for_match(match_key)
    fallback_name = ""
    for c in matched_combos:
        for leg in c[7]:
            if str(leg.get("match_key")) == str(match_key) and leg.get("match_name"):
                fallback_name = leg["match_name"]
                break
        if fallback_name:
            break
    m_label = format_match_label(match_key, fallback_name=fallback_name)
    results = get_results()
    score_txt = f" · 스코어 `{results[match_key]}`" if match_key in results else ""

    if not matched_combos:
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("⬅️ 경기 목록", callback_data=f"adm_mbets_matches|{sport_code}|0")],
            [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
        ])
        await send_or_edit(update, f"🏟 **{m_label}**{score_txt}\n이 경기에 배팅한 이용자가 없습니다.", reply_markup=kb, parse_mode="Markdown")
        return

    user_agg: dict[int, dict] = {}
    total_match_stake = 0.0
    for cid, uid, uname, leg_cnt, t_odds, amt, pot, legs, dt in matched_combos:
        uid_i = int(uid)
        total_match_stake += float(amt)
        if uid_i not in user_agg:
            user_agg[uid_i] = {"uname": uname or str(uid_i), "count": 0, "stake": 0.0}
        user_agg[uid_i]["count"] += 1
        user_agg[uid_i]["stake"] += float(amt)

    user_list = list(user_agg.items())
    per_page = 8
    total_pages = max(1, (len(user_list) + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))
    chunk = user_list[page * per_page : (page + 1) * per_page]

    kb_rows: list[list[InlineKeyboardButton]] = []
    for uid_i, info in chunk:
        kb_rows.append([
            InlineKeyboardButton(
                f"👤 {info['uname']} ({uid_i}) | {info['count']}건 · {fmt_num(info['stake'])}",
                callback_data=f"adm_mbets_detail|{match_key}|{uid_i}|{sport_code}",
            )
        ])

    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("⬅️ 이전", callback_data=f"adm_mbets_users|{match_key}|{page-1}|{sport_code}"))
    if page < total_pages - 1:
        nav.append(InlineKeyboardButton("다음 ➡️", callback_data=f"adm_mbets_users|{match_key}|{page+1}|{sport_code}"))
    if nav:
        kb_rows.append(nav)
    kb_rows.append([
        InlineKeyboardButton("⬅️ 경기 목록", callback_data=f"adm_mbets_matches|{sport_code}|0"),
        InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel"),
    ])

    header = (
        f"🏟 **{m_label}**{score_txt}\n"
        f"• 배팅 인원: `{len(user_list)}`명 / 총 `{len(matched_combos)}`건 / 총액 `{fmt_num(total_match_stake)}`\n"
        f"상세 배팅을 볼 이용자를 선택하세요 ({page+1}/{total_pages}):"
    )
    await send_or_edit(update, header, reply_markup=InlineKeyboardMarkup(kb_rows), parse_mode="Markdown")


async def show_admin_match_user_detail(update: Update, context: ContextTypes.DEFAULT_TYPE, match_key: str, target_uid: int, sport_code: str = "all"):
    matched_combos = [c for c in _get_combos_for_match(match_key) if int(c[1]) == int(target_uid)]
    m_label = format_match_label(match_key)
    results = get_results()
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("⬅️ 배팅 이용자 목록", callback_data=f"adm_mbets_users|{match_key}|0|{sport_code}")],
        [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
    ])
    if not matched_combos:
        await send_or_edit(update, "해당 이용자의 배팅 내역이 없습니다.", reply_markup=kb)
        return

    uname = matched_combos[0][2] or str(target_uid)
    cards = []
    for cid, _, _, leg_cnt, t_odds, amt, pot, legs, dt in matched_combos:
        ev = evaluate_combo(legs, float(amt), results)
        cards.append(_format_user_combo_card(cid, leg_cnt, t_odds, float(amt), float(pot), legs, ev, dt, "ko"))

    text = (
        f"🔍 **경기별 상세 배팅 내역**\n"
        f"• **경기:** {m_label}\n"
        f"• **이용자:** `{uname}` (`{target_uid}`)\n\n"
        + "\n\n────────────\n\n".join(cards[:10])
    )
    await send_or_edit(update, text, reply_markup=kb, parse_mode="Markdown")


async def build_confirm_message(update: Update, context: ContextTypes.DEFAULT_TYPE, amount: float, from_message: bool = False):
    user = update.effective_user
    lang = get_user_lang(user.id, context)
    coupon = context.user_data.get("coupon", [])
    if not coupon:
        await send_or_edit(update, t(lang, "use_matches_to_add"), from_message=from_message)
        return
    closed_legs = [leg["match_name"] for leg in coupon if is_match_closed(leg["match_key"])]
    if closed_legs:
        context.user_data["coupon"] = [leg for leg in coupon if not is_match_closed(leg["match_key"])]
        await send_or_edit(update, t(lang, "closed_removed") + "\n• ".join(closed_legs), from_message=from_message)
        return
    cur_bal = get_user_balance(user.id)
    if float(amount) > cur_bal:
        await send_or_edit(update, t(lang, "insufficient_balance", balance=_clean_num(cur_bal), amount=fmt_num(amount)), reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(t(lang, "btn_back_coupon"), callback_data="view_coupon")]]), parse_mode="Markdown", from_message=from_message)
        return
    context.user_data["combo_amount"] = amount
    total_odds = calc_total_odds(coupon)
    potential = round(total_odds * float(amount), 2)
    rolling_str = format_user_rolling_text(user.id, lang)
    kb = InlineKeyboardMarkup([[InlineKeyboardButton(t(lang, "btn_confirm"), callback_data="confirm"), InlineKeyboardButton(t(lang, "btn_cancel"), callback_data="view_coupon")]])
    await send_or_edit(
        update,
        t(
            lang,
            "confirm_body",
            summary=format_coupon_summary(coupon, lang),
            balance=_clean_num(cur_bal),
            rolling=rolling_str,
            amount=fmt_num(amount),
            potential=fmt_num(potential),
        ),
        reply_markup=kb,
        parse_mode="Markdown",
        from_message=from_message,
    )


async def show_money_user_menu(update: Update, context: ContextTypes.DEFAULT_TYPE, from_message: bool = False):
    user = update.effective_user
    register_seen_user(user)
    lang = get_user_lang(user.id, context)
    if not is_admin(user.id):
        await send_or_edit(update, t(lang, "admin_only"), from_message=from_message)
        return
    context.user_data["awaiting_money_user_id"] = True
    context.user_data.pop("money_target_uid", None)
    context.user_data.pop("pending_force_withdraw", None)
    rows = [[InlineKeyboardButton(f"{uname} ({uid}) | {_clean_num(bal)}", callback_data=f"money_pick|{uid}")] for uid, uname, bal in get_recent_users(limit=12)]
    rows.append([InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")])
    await send_or_edit(update, t(lang, "money_select_user") if len(rows) > 1 else t(lang, "money_no_users"), reply_markup=InlineKeyboardMarkup(rows), parse_mode="Markdown", from_message=from_message)


async def show_money_target_panel(update: Update, context: ContextTypes.DEFAULT_TYPE, target_uid: int, from_message: bool = False):
    lang = get_user_lang(update.effective_user.id, context)
    row = get_db_conn().execute("SELECT username FROM user_balances WHERE user_id = ?", (target_uid,)).fetchone()
    uname = row[0] if row and row[0] else str(target_uid)
    roll = get_rolling_status(target_uid)
    context.user_data["awaiting_money_user_id"] = False
    context.user_data["money_target_uid"] = target_uid
    context.user_data.pop("pending_force_withdraw", None)
    rows = [
        [InlineKeyboardButton(f"+{fmt_num(v)}", callback_data=f"money_delta|{target_uid}|{v}") for v in MONEY_QUICK_ADDS],
        [InlineKeyboardButton("0으로 초기화(환전)", callback_data=f"money_set|{target_uid}|0"), InlineKeyboardButton("⬅️ 이용자 목록", callback_data="money_menu")],
    ]
    roll_badge = "✅ 충족" if roll["satisfied"] else f"⚠️ 부족 {fmt_num(roll['remaining'])}"
    roll_line = (
        f"• **기준 충전 롤링 (100%):** `{fmt_num(roll['bet_since_charge'])}` / `{fmt_num(roll['required_rolling'])}` "
        f"(`{roll['rolling_pct']:.1f}%` · {roll_badge})"
    )
    body = t(lang, "money_user_detail", uname=uname, uid=target_uid, balance=_clean_num(get_user_balance(target_uid))) + "\n" + roll_line
    await send_or_edit(update, body, reply_markup=InlineKeyboardMarkup(rows), parse_mode="Markdown", from_message=from_message)


async def _apply_admin_money_input(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    target_uid: int,
    raw_expr: str,
    from_message: bool = False,
    force_withdraw: bool = False,
):
    lang = get_user_lang(update.effective_user.id, context)
    cleaned = raw_expr.strip().replace(",", "")
    is_delta = cleaned.startswith(("+", "-"))
    try:
        num_val = float(cleaned)
    except ValueError:
        await send_or_edit(update, t(lang, "money_invalid_val"), parse_mode="Markdown", from_message=from_message)
        return
    cur_bal = get_user_balance(target_uid)
    old_bal = _clean_num(cur_bal)

    if is_delta:
        if num_val < 0:
            target_bal = round(cur_bal + num_val, 2)
            if target_bal < 0:
                await send_or_edit(update, t(lang, "money_invalid_val"), parse_mode="Markdown", from_message=from_message)
                return
            roll = get_rolling_status(target_uid)
            if not roll["satisfied"] and not force_withdraw:
                context.user_data["pending_force_withdraw"] = {"uid": target_uid, "expr": raw_expr.strip()}
                kb = InlineKeyboardMarkup([
                    [InlineKeyboardButton("⚠️ 강제 환전 (롤링 무시)", callback_data=f"money_force_wd|{target_uid}")],
                    [InlineKeyboardButton("❌ 취소", callback_data=f"money_pick|{target_uid}")],
                ])
                warn_text = (
                    f"⛔ **롤링 미달 경고 — 환전 제한됨**\n\n"
                    f"• **대상 ID:** `{target_uid}`\n"
                    f"• **기준 충전액:** `{fmt_num(roll['base_charge'])}`\n"
                    f"• **롤링 진행:** `{fmt_num(roll['bet_since_charge'])}` / `{fmt_num(roll['required_rolling'])}` (`{roll['rolling_pct']:.1f}%`)\n"
                    f"• **부족 금액:** `{fmt_num(roll['remaining'])}`\n\n"
                    f"충전 후 100% 롤링이 완료되지 않았습니다. 강제 환전하려면 아래 버튼을 누르세요."
                )
                await send_or_edit(update, warn_text, reply_markup=kb, parse_mode="Markdown", from_message=from_message)
                return
        ok, new_raw = adjust_user_balance(target_uid, num_val, log_charge=True)
        if not ok:
            await send_or_edit(update, t(lang, "money_invalid_val"), parse_mode="Markdown", from_message=from_message)
            return
        new_bal = _clean_num(new_raw)
    else:
        if num_val < 0:
            await send_or_edit(update, t(lang, "money_invalid_val"), parse_mode="Markdown", from_message=from_message)
            return
        if num_val < cur_bal:
            roll = get_rolling_status(target_uid)
            if not roll["satisfied"] and not force_withdraw:
                context.user_data["pending_force_withdraw"] = {"uid": target_uid, "expr": str(num_val)}
                kb = InlineKeyboardMarkup([
                    [InlineKeyboardButton("⚠️ 강제 환전 (롤링 무시)", callback_data=f"money_force_wd|{target_uid}")],
                    [InlineKeyboardButton("❌ 취소", callback_data=f"money_pick|{target_uid}")],
                ])
                warn_text = (
                    f"⛔ **롤링 미달 경고 — 환전 제한됨**\n\n"
                    f"• **대상 ID:** `{target_uid}`\n"
                    f"• **기준 충전액:** `{fmt_num(roll['base_charge'])}`\n"
                    f"• **롤링 진행:** `{fmt_num(roll['bet_since_charge'])}` / `{fmt_num(roll['required_rolling'])}` (`{roll['rolling_pct']:.1f}%`)\n"
                    f"• **부족 금액:** `{fmt_num(roll['remaining'])}`\n\n"
                    f"충전 후 100% 롤링이 완료되지 않았습니다. 강제 환전하려면 아래 버튼을 누르세요."
                )
                await send_or_edit(update, warn_text, reply_markup=kb, parse_mode="Markdown", from_message=from_message)
                return
        new_bal = _clean_num(set_user_balance(target_uid, num_val, log_charge=True))

    context.user_data["awaiting_money_user_id"] = False
    context.user_data.pop("money_target_uid", None)
    context.user_data.pop("pending_force_withdraw", None)
    prefix = "⚠️ **[강제 환전 반영]**\n\n" if force_withdraw else ""
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("👤 이용자 대시보드", callback_data=f"adm_udash|{target_uid}|")],
        [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
    ])
    await send_or_edit(update, prefix + t(lang, "money_updated", uid=target_uid, old_bal=old_bal, new_bal=new_bal), reply_markup=kb, parse_mode="Markdown", from_message=from_message)


async def _apply_score_result(update: Update, context: ContextTypes.DEFAULT_TYPE, m_key: str, raw_score: str, from_message: bool = False):
    lang = get_user_lang(update.effective_user.id, context)
    parsed = parse_score_input(raw_score)
    if not parsed:
        await send_or_edit(update, t(lang, "invalid_score"), parse_mode="Markdown", from_message=from_message)
        return
    _, _, norm_score = parsed
    set_match_result(m_key, norm_score, manual_override=1)
    if m_key in MATCHES:
        MATCHES[m_key]["closed"] = True
        save_match(m_key, MATCHES[m_key])
    delta_paid = recalculate_and_apply_payouts()
    x12, tot_pts = describe_score_outcomes(norm_score)
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton(t(lang, "btn_view_summary"), callback_data="admin_summary")],
        [InlineKeyboardButton("⬅️ 스코어 목록", callback_data="adm_settle_list")],
    ])
    await send_or_edit(update, t(lang, "res_saved", match=format_match_label(m_key), score=norm_score, x12=x12, total_pts=tot_pts, payout_delta=f"{fmt_num(delta_paid):+}" if delta_paid != 0 else "0"), reply_markup=kb, parse_mode="Markdown", from_message=from_message)


async def _clear_score_and_reopen(update: Update, context: ContextTypes.DEFAULT_TYPE, m_key: str):
    lang = get_user_lang(update.effective_user.id, context)
    clear_match_result(m_key)
    if m_key in MATCHES:
        MATCHES[m_key]["closed"] = False
        save_match(m_key, MATCHES[m_key])
    delta_paid = recalculate_and_apply_payouts()
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("⬅️ 스코어 정산/초기화 목록", callback_data="adm_settle_list")],
        [InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")],
    ])
    await send_or_edit(update, t(lang, "res_cleared", match=format_match_label(m_key), payout_delta=f"{fmt_num(delta_paid):+}" if delta_paid != 0 else "0"), reply_markup=kb, parse_mode="Markdown", from_message=False)


async def summary_report(update: Update, context: ContextTypes.DEFAULT_TYPE):
    lang = get_user_lang(update.effective_user.id, context)
    if not is_admin(update.effective_user.id):
        await send_or_edit(update, t(lang, "admin_only"), from_message=bool(update.message))
        return
    results = get_results()
    rows = get_db_conn().execute("SELECT id, username, leg_count, total_odds, amount, legs_json, COALESCE(user_hidden, 0) FROM combos ORDER BY id ASC").fetchall()
    kb_back = InlineKeyboardMarkup([[InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")]])
    if not rows:
        await send_or_edit(update, t(lang, "no_combos_admin"), reply_markup=kb_back, from_message=bool(update.message))
        return
    total_stake = total_payout = won_count = lost_count = pending_count = 0.0
    lines = []
    for cid, uname, leg_cnt, t_odds, amt, legs_json, u_hidden in rows:
        ev = evaluate_combo(json.loads(legs_json), float(amt), results)
        total_stake += float(amt)
        if ev["status"] in {"won", "half_won", "push", "half_lost"}:
            won_count += 1
            total_payout += ev["payout"]
        elif ev["status"] == "lost":
            lost_count += 1
        else:
            pending_count += 1
        kind = t(lang, "single") if leg_cnt == 1 else t(lang, "express_short_n", n=leg_cnt)
        hidden_mark = " [숨김]" if u_hidden else ""
        lines.append(f"#{cid}{hidden_mark} {uname} [{kind} @{t_odds}] {fmt_num(amt)} → {_format_status_badge(ev, float(amt), lang, detail=True)}")
    text = "\n".join([
        t(lang, "summary_title"),
        "",
        t(lang, "summary_counts", total=len(rows), won=int(won_count), lost=int(lost_count), pending=int(pending_count)),
        t(lang, "summary_stake", stake=fmt_num(total_stake)),
        t(lang, "summary_payout", payout=fmt_num(total_payout)),
        t(lang, "summary_net", net=fmt_num(round(total_stake - total_payout, 2))),
        "",
        t(lang, "summary_by_coupon"),
        *lines[-20:],
    ])
    await send_or_edit(update, text, reply_markup=kb_back, parse_mode="Markdown", from_message=bool(update.message))


async def export_settlement(update: Update, context: ContextTypes.DEFAULT_TYPE):
    lang = get_user_lang(update.effective_user.id, context)
    if not is_admin(update.effective_user.id):
        await update.message.reply_text(t(lang, "admin_only"))
        return
    results = get_results()
    rows = get_db_conn().execute("SELECT id, user_id, username, leg_count, total_odds, amount, potential_return, legs_json, created_at FROM combos ORDER BY id ASC").fetchall()
    if not rows:
        await update.message.reply_text(t(lang, "no_export_combos"))
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Coupon_Details"
    ws.append(["coupon_id", "user_id", "username", "type", "leg_count", "total_odds", "amount", "potential_return", "status", "payout", "user_net", "house_net", "created_at"])
    for cid, uid, uname, leg_cnt, t_odds, amt, pot_ret, legs_json, dt in rows:
        ev = evaluate_combo(json.loads(legs_json), float(amt), results)
        ws.append([cid, uid, uname, "single" if leg_cnt == 1 else "express", leg_cnt, t_odds, float(amt), pot_ret, ev["status"], ev["payout"], ev["user_net"], ev["house_net"], dt])
    filename = os.path.join(BASE_DIR, f"settlement_report_{now_kst().strftime('%Y%m%d_%H%M%S')}.xlsx")
    wb.save(filename)
    try:
        with open(filename, "rb") as f:
            await update.message.reply_document(document=InputFile(f, filename=os.path.basename(filename)), caption=t(lang, "export_caption"))
    finally:
        if os.path.exists(filename):
            os.remove(filename)


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    register_seen_user(user)
    user_id = user.id
    lang = get_user_lang(user_id, context)
    text_in = (update.message.text or "").strip()

    if text_in in {TEXTS["ko"]["rk_bet"], TEXTS["uz"]["rk_bet"]}:
        await show_sports_menu(update, context, from_message=True)
        return
    if text_in in {TEXTS["ko"]["rk_profile"], TEXTS["uz"]["rk_profile"]}:
        await show_profile(update, context, from_message=True)
        return
    if text_in in {TEXTS["ko"]["rk_my_bets"], TEXTS["uz"]["rk_my_bets"]}:
        await show_my_bets_menu(update, context, from_message=True)
        return

    if is_admin(user_id):
        if context.user_data.get("awaiting_user_search"):
            context.user_data.pop("awaiting_user_search", None)
            await show_admin_user_search_results(update, context, query_str=text_in, page=0, from_message=True)
            return

        if context.user_data.get("awaiting_hide_before_date"):
            try:
                datetime.strptime(text_in, "%Y-%m-%d")
            except ValueError:
                await update.message.reply_text("날짜 형식이 올바르지 않습니다. `YYYY-MM-DD` 형식으로 입력하세요 (예: `2026-12-18`).", parse_mode="Markdown")
                return
            context.user_data.pop("awaiting_hide_before_date", None)
            hidden_cnt = hide_combos_before_date(text_in)
            await update.message.reply_text(
                f"✅ `{text_in}` 이전 이용자 배팅 내역 **{hidden_cnt}건**이 이용자 화면에서 숨김 처리되었습니다.\n(관리자 정산 요약 및 엑셀에서는 계속 조회됩니다.)",
                reply_markup=build_admin_panel(),
                parse_mode="Markdown",
            )
            return

        wizard = context.user_data.get("adm_wizard")
        if wizard:
            step = wizard["step"]
            data = wizard["data"]
            if step == "teams":
                if " vs " not in text_in and "/" not in text_in:
                    await update.message.reply_text("`홈팀 vs 원정팀` 형식으로 입력하세요. 예: `Arsenal vs Chelsea`", parse_mode="Markdown")
                    return
                sep = " vs " if " vs " in text_in else "/"
                h_team, a_team = [p.strip() for p in text_in.split(sep, 1)]
                data["home_team"], data["away_team"], data["name"] = h_team, a_team, f"{h_team} vs {a_team}"
                wizard["step"] = "league"
                await update.message.reply_text("2/5 단계: **리그명**을 입력하세요. 예: `EPL`, `NBA`, `KBO`", parse_mode="Markdown")
                return
            if step == "league":
                data["league"] = text_in
                wizard["step"] = "kickoff"
                await update.message.reply_text("3/5 단계: **경기 시작시간(KST)**을 입력하세요. 예: `2026-12-21 04:00`", parse_mode="Markdown")
                return
            if step == "kickoff":
                try:
                    datetime.strptime(text_in, "%Y-%m-%d %H:%M")
                except ValueError:
                    await update.message.reply_text("형식이 틀렸습니다. `YYYY-MM-DD HH:MM`으로 입력하세요.", parse_mode="Markdown")
                    return
                data["kickoff_kst"] = text_in
                wizard["step"] = "odds"
                await update.message.reply_text("4/5 단계: **승무패 배당**을 입력하세요.\n• 축구(무승부 있음): `1.85 3.50 4.20`\n• 농구/야구/MMA(무승부 없음): `1.75 0 2.10`", parse_mode="Markdown")
                return
            if step == "odds":
                parts = text_in.split()
                if len(parts) != 3:
                    await update.message.reply_text("숫자 3개를 입력하세요. 예: `1.85 3.50 4.20`", parse_mode="Markdown")
                    return
                try:
                    o1, ox, o2 = float(parts[0]), float(parts[1]), float(parts[2])
                except ValueError:
                    await update.message.reply_text("숫자만 입력하세요.")
                    return
                data["odds"] = {"1": o1, "X": ox, "2": o2}
                data["spreads"] = []
                data["totals"] = []
                data["closed"] = False
                wizard["step"] = "extra"
                kb = InlineKeyboardMarkup([
                    [InlineKeyboardButton("➕ 핸디캡 추가", callback_data="adm_add_hdp"), InlineKeyboardButton("➕ 오버/언더 추가", callback_data="adm_add_tot")],
                    [InlineKeyboardButton("✅ 이대로 등록 완료", callback_data="adm_save_match")],
                ])
                await update.message.reply_text("5/5 단계: 핸디캡/오버언더를 버튼으로 추가하거나 바로 등록하세요.", reply_markup=kb)
                return
            if step == "hdp":
                parts = text_in.split()
                if len(parts) != 3:
                    await update.message.reply_text("예시: `-0.5 1.85 1.98`")
                    return
                data["spreads"].append({"line": float(parts[0]), "home_odds": float(parts[1]), "away_odds": float(parts[2])})
                wizard["step"] = "extra"
                kb = InlineKeyboardMarkup([
                    [InlineKeyboardButton("➕ 핸디캡 또 추가", callback_data="adm_add_hdp"), InlineKeyboardButton("➕ 오버/언더 추가", callback_data="adm_add_tot")],
                    [InlineKeyboardButton("✅ 등록 완료", callback_data="adm_save_match")],
                ])
                await update.message.reply_text(f"핸디캡 추가됨 ({len(data['spreads'])}개).", reply_markup=kb)
                return
            if step == "tot":
                parts = text_in.split()
                if len(parts) != 3:
                    await update.message.reply_text("예시: `2.5 1.90 1.92`")
                    return
                data["totals"].append({"point": float(parts[0]), "over_odds": float(parts[1]), "under_odds": float(parts[2])})
                wizard["step"] = "extra"
                kb = InlineKeyboardMarkup([
                    [InlineKeyboardButton("➕ 핸디캡 추가", callback_data="adm_add_hdp"), InlineKeyboardButton("➕ 오버/언더 또 추가", callback_data="adm_add_tot")],
                    [InlineKeyboardButton("✅ 등록 완료", callback_data="adm_save_match")],
                ])
                await update.message.reply_text(f"오버/언더 추가됨 ({len(data['totals'])}개).", reply_markup=kb)
                return

        if context.user_data.get("money_target_uid") is not None:
            await _apply_admin_money_input(update, context, int(context.user_data["money_target_uid"]), text_in, from_message=True)
            return
        if context.user_data.get("awaiting_money_user_id"):
            try:
                await show_money_target_panel(update, context, int(text_in), from_message=True)
            except ValueError:
                await update.message.reply_text(t(lang, "money_invalid_uid"), parse_mode="Markdown")
            return
        if context.user_data.get("awaiting_score_match"):
            m_key = context.user_data.pop("awaiting_score_match")
            await _apply_score_result(update, context, m_key, text_in, from_message=True)
            return

    if context.user_data.get("awaiting_custom_amount"):
        try:
            amount = float(text_in.replace(",", ""))
            if amount <= 0:
                raise ValueError()
            amount = int(amount) if amount.is_integer() else round(amount, 2)
        except ValueError:
            await update.message.reply_text(t(lang, "invalid_amt"), parse_mode="Markdown")
            return
        context.user_data["awaiting_custom_amount"] = False
        await build_confirm_message(update, context, amount, from_message=True)


async def handle_button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data
    user = query.from_user
    register_seen_user(user)
    user_id = user.id
    lang = get_user_lang(user_id, context)
    coupon = context.user_data.setdefault("coupon", [])

    if data == "noop":
        return
    if data == "adm_panel":
        context.user_data.pop("awaiting_hide_before_date", None)
        context.user_data.pop("awaiting_user_search", None)
        context.user_data.pop("pending_force_withdraw", None)
        await query.edit_message_text("🛠 **관리자 패널**", reply_markup=build_admin_panel(), parse_mode="Markdown")
        return
    if data == "adm_cancel":
        context.user_data.pop("adm_wizard", None)
        context.user_data.pop("awaiting_hide_before_date", None)
        context.user_data.pop("awaiting_user_search", None)
        context.user_data.pop("pending_force_withdraw", None)
        await query.edit_message_text("취소되었습니다.", reply_markup=build_admin_panel())
        return
    if data == "adm_user_search" and is_admin(user_id):
        await show_admin_user_search_prompt(update, context)
        return
    if data == "adm_wizard_start":
        await start_admin_wizard(update, context)
        return
    if data == "adm_hide_before" and is_admin(user_id):
        context.user_data["awaiting_hide_before_date"] = True
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("❌ 취소", callback_data="adm_cancel")]])
        await query.edit_message_text(
            "🧹 **이전 배팅 내역 숨김 (이용자 화면 전용)**\n기준 날짜를 `YYYY-MM-DD` 형식으로 입력하세요.\n• 예: `2026-12-18` 입력 시 해당 날짜 이전 내역이 이용자 목록에서 숨겨집니다.\n• 관리자 정산 요약 및 엑셀 데이터는 그대로 유지됩니다.",
            reply_markup=kb,
            parse_mode="Markdown",
        )
        return
    if data.startswith("adm_sport|"):
        sport_code = data.split("|", 1)[1]
        context.user_data["adm_wizard"] = {"step": "teams", "data": {"sport": sport_code}}
        await query.edit_message_text("선택됨. **홈팀 vs 원정팀**을 입력하세요. 예: `Arsenal vs Chelsea`", parse_mode="Markdown")
        return
    if data == "adm_add_hdp":
        context.user_data["adm_wizard"]["step"] = "hdp"
        await query.edit_message_text("핸디캡 입력: `기준 홈배당 원정배당` (예: `-0.5 1.85 1.98`)", parse_mode="Markdown")
        return
    if data == "adm_add_tot":
        context.user_data["adm_wizard"]["step"] = "tot"
        await query.edit_message_text("오버/언더 입력: `기준점 오버배당 언더배당` (예: `2.5 1.90 1.92`)", parse_mode="Markdown")
        return
    if data == "adm_save_match":
        wizard = context.user_data.pop("adm_wizard", None)
        if not wizard or not wizard["data"].get("name"):
            await query.edit_message_text("등록할 경기 정보가 없습니다.", reply_markup=build_admin_panel())
            return
        m_key = next_match_key()
        save_match(m_key, wizard["data"])
        await query.edit_message_text(f"✅ 등록 완료: `[{m_key}]` {format_match_label(m_key)}", reply_markup=build_admin_panel(), parse_mode="Markdown")
        return
    if data.startswith("adm_list|"):
        page = int(data.split("|", 1)[1])
        keys = list(MATCHES.keys())
        chunk = keys[page * 8 : (page + 1) * 8]
        lines = [f"• `{k}` {format_match_label(k)} ({'🔒' if MATCHES[k].get('closed') else '🔓'})" for k in chunk] or ["등록된 경기 없음"]
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")]])
        await query.edit_message_text("\n".join(lines), reply_markup=kb, parse_mode="Markdown")
        return
    if data.startswith("adm_del_list|"):
        rows = [[InlineKeyboardButton(f"🗑 {k} {format_match_label(k)}", callback_data=f"adm_del|{k}")] for k in list(MATCHES.keys())[:12]]
        rows.append([InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")])
        await query.edit_message_text("삭제할 경기를 누르세요:", reply_markup=InlineKeyboardMarkup(rows))
        return
    if data.startswith("adm_del|"):
        m_key = data.split("|", 1)[1]
        ok = delete_match(m_key)
        await query.edit_message_text(f"{'삭제됨' if ok else '없음'}: `{m_key}`", reply_markup=build_admin_panel(), parse_mode="Markdown")
        return
    if data == "adm_close_list":
        rows = [[InlineKeyboardButton(f"{'🔒' if v.get('closed') else '🔓'} {format_match_label(k)}", callback_data=f"toggleclose|{k}")] for k, v in MATCHES.items()]
        rows.append([InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")])
        await query.edit_message_text(t(lang, "close_select_match"), reply_markup=InlineKeyboardMarkup(rows))
        return
    if data == "adm_settle_list":
        results = get_results()
        rows = [[InlineKeyboardButton(f"{format_match_label(k)} [{results.get(k, '-')}]", callback_data=f"setmatch|{k}")] for k in MATCHES]
        rows.append([InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")])
        await query.edit_message_text(t(lang, "settle_select_match"), reply_markup=InlineKeyboardMarkup(rows))
        return

    if data == "money_menu":
        await show_money_user_menu(update, context, from_message=False)
        return
    if data == "toggle_lang":
        next_lang = "ko" if lang == "uz" else "uz"
        set_user_lang(user_id, next_lang, context)
        await query.message.reply_text(t(next_lang, "lang_switched"), reply_markup=get_bottom_keyboard(next_lang), parse_mode="Markdown")
        await show_sports_menu(update, context, from_message=False)
        return
    if data == "menu_sports":
        await show_sports_menu(update, context, from_message=False)
        return
    if data == "my_bets_menu":
        await show_my_bets_menu(update, context, from_message=False)
        return
    if data == "closed":
        await query.edit_message_text(t(lang, "closed_msg"))
        return
    if data == "clear_coupon":
        context.user_data["coupon"] = []
        await query.edit_message_text(t(lang, "cleared"), reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(t(lang, "btn_back_sports"), callback_data="menu_sports")]]))
        return
    if data == "view_coupon":
        await query.edit_message_text(format_coupon_summary(coupon, lang), reply_markup=get_coupon_keyboard(bool(coupon), lang), parse_mode="Markdown")
        return
    if data == "choose_amount":
        if not coupon:
            await query.edit_message_text(t(lang, "pick_one_first"), reply_markup=get_coupon_keyboard(False, lang))
            return
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton(fmt_num(a), callback_data=f"amt|{a}") for a in AMOUNTS],
            [InlineKeyboardButton(t(lang, "btn_custom_amt"), callback_data="custom_amt")],
            [InlineKeyboardButton(t(lang, "btn_back_coupon"), callback_data="view_coupon")],
        ])
        await query.edit_message_text(t(lang, "choose_amt_prompt", summary=format_coupon_summary(coupon, lang), balance=_clean_num(get_user_balance(user_id)), odds=calc_total_odds(coupon)), reply_markup=kb, parse_mode="Markdown")
        return
    if data == "custom_amt":
        context.user_data["awaiting_custom_amount"] = True
        await query.edit_message_text(t(lang, "custom_amt_prompt", balance=_clean_num(get_user_balance(user_id))), reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(t(lang, "btn_back"), callback_data="choose_amount")]]), parse_mode="Markdown")
        return
    if data == "admin_summary":
        await summary_report(update, context)
        return
    if data == "adm_mbets_sports" and is_admin(user_id):
        await show_admin_match_bets_sports(update, context)
        return

    parts = data.split("|")
    action = parts[0]

    if action == "adm_usearch_list" and is_admin(user_id):
        page = int(parts[1])
        q_str = "|".join(parts[2:]) if len(parts) > 2 else ""
        await show_admin_user_search_results(update, context, query_str=q_str, page=page, from_message=False)
    elif action == "adm_udash" and is_admin(user_id):
        target_uid = int(parts[1])
        q_str = "|".join(parts[2:]) if len(parts) > 2 else ""
        await show_admin_user_dashboard(update, context, target_uid=target_uid, back_query=q_str)

    elif action == "adm_del_users" and is_admin(user_id):
        await show_admin_delete_users_list(update, context, page=int(parts[1]))
    elif action == "adm_ucombos" and is_admin(user_id):
        await show_admin_user_combos_list(update, context, target_uid=int(parts[1]), page=int(parts[2]))
    elif action == "adm_del_combo" and is_admin(user_id):
        target_uid, cid, page = int(parts[1]), int(parts[2]), int(parts[3])
        ok, msg = delete_combo_by_admin(cid, refund_stake=False)
        await query.message.reply_text(f"{'✅' if ok else '⚠️'} {msg}")
        await show_admin_user_combos_list(update, context, target_uid=target_uid, page=page)
    elif action == "adm_del_combo_ref" and is_admin(user_id):
        target_uid, cid, page = int(parts[1]), int(parts[2]), int(parts[3])
        ok, msg = delete_combo_by_admin(cid, refund_stake=True)
        await query.message.reply_text(f"{'✅' if ok else '⚠️'} {msg}")
        await show_admin_user_combos_list(update, context, target_uid=target_uid, page=page)

    elif action == "adm_mbets_matches" and is_admin(user_id):
        await show_admin_match_bets_matches(update, context, sport_code=parts[1], page=int(parts[2]))
    elif action == "adm_mbets_users" and is_admin(user_id):
        sport_code = parts[3] if len(parts) > 3 else "all"
        await show_admin_match_bets_users(update, context, match_key=parts[1], page=int(parts[2]), sport_code=sport_code)
    elif action == "adm_mbets_detail" and is_admin(user_id):
        sport_code = parts[3] if len(parts) > 3 else "all"
        await show_admin_match_user_detail(update, context, match_key=parts[1], target_uid=int(parts[2]), sport_code=sport_code)

    elif action == "money_pick" and is_admin(user_id):
        await show_money_target_panel(update, context, int(parts[1]), from_message=False)
    elif action == "money_delta" and is_admin(user_id):
        await _apply_admin_money_input(update, context, int(parts[1]), f"+{parts[2]}", from_message=False)
    elif action == "money_set" and is_admin(user_id):
        await _apply_admin_money_input(update, context, int(parts[1]), parts[2], from_message=False)
    elif action == "money_force_wd" and is_admin(user_id):
        target_uid = int(parts[1])
        pending = context.user_data.get("pending_force_withdraw")
        if pending and int(pending.get("uid", -1)) == target_uid:
            await _apply_admin_money_input(update, context, target_uid, str(pending["expr"]), from_message=False, force_withdraw=True)
        else:
            await _apply_admin_money_input(update, context, target_uid, "0", from_message=False, force_withdraw=True)

    elif action == "sport":
        await show_market_menu(update, context, parts[1], from_message=False)
    elif action == "matches_list":
        await show_matches(update, context, sport_code=parts[1], scope=parts[2], page=int(parts[3]), from_message=False)
    elif action == "my_combos":
        await show_my_combos_list(update, context, mode=parts[1], from_message=False)
    elif action == "del_my_combo":
        cid = int(parts[1])
        mode = parts[2] if len(parts) > 2 else "settled"
        ok = hide_user_combo_for_user(cid, user_id)
        if not ok:
            await query.message.reply_text(t(lang, "combo_delete_not_allowed"))
            return
        await show_my_combos_list(update, context, mode=mode, from_message=False)
    elif action == "toggleclose" and is_admin(user_id):
        m_key = parts[1]
        if m_key in MATCHES:
            MATCHES[m_key]["closed"] = not bool(MATCHES[m_key].get("closed"))
            save_match(m_key, MATCHES[m_key])
            state_str = "마감 (🔒)" if MATCHES[m_key]["closed"] else "진행 가능 (🔓)"
            kb = InlineKeyboardMarkup([[InlineKeyboardButton("⬅️ 관리자 패널", callback_data="adm_panel")]])
            await query.edit_message_text(t(lang, "close_toggled", match=format_match_label(m_key), state=state_str), reply_markup=kb, parse_mode="Markdown")
    elif action == "setmatch" and is_admin(user_id):
        m_key = parts[1]
        rows = [[InlineKeyboardButton(sc, callback_data=f"savescore|{m_key}|{sc}") for sc in QUICK_SCORES[i:i+3]] for i in range(0, len(QUICK_SCORES), 3)]
        rows.append([InlineKeyboardButton(t(lang, "btn_custom_score"), callback_data=f"customscore|{m_key}")])
        rows.append([InlineKeyboardButton(t(lang, "btn_clear_score"), callback_data=f"clearscore|{m_key}")])
        rows.append([InlineKeyboardButton("⬅️ 스코어 목록", callback_data="adm_settle_list")])
        await query.edit_message_text(t(lang, "settle_select_res", match=format_match_label(m_key)), reply_markup=InlineKeyboardMarkup(rows), parse_mode="Markdown")
    elif action == "clearscore" and is_admin(user_id):
        await _clear_score_and_reopen(update, context, parts[1])
    elif action == "customscore" and is_admin(user_id):
        context.user_data["awaiting_score_match"] = parts[1]
        await query.edit_message_text(t(lang, "custom_score_prompt", match=format_match_label(parts[1])), parse_mode="Markdown")
    elif action == "savescore" and is_admin(user_id):
        await _apply_score_result(update, context, parts[1], parts[2], from_message=False)
    elif action == "match":
        await show_match_markets(update, context, parts[1], parts[2], parts[3], int(parts[4]))
    elif action == "addleg":
        match_key = parts[1]
        if is_match_closed(match_key):
            await query.edit_message_text(t(lang, "closed_msg"))
            return
        m_info = MATCHES.get(match_key, {})
        ev_key = m_info.get("event_key") or build_match_key(
            home_team=m_info.get("home_team", ""),
            away_team=m_info.get("away_team", ""),
            kickoff_kst=m_info.get("kickoff_kst", ""),
            league=m_info.get("league", ""),
            fixture_id=match_key,
        )
        leg_obj = {
            "match_key": match_key,
            "event_key": ev_key,
            "match_name": format_match_label(match_key),
            "market": parts[2],
            "pick": parts[3],
            "line": float(parts[4]),
            "odds": float(parts[5]),
        }
        replaced = False
        if ALLOW_SAME_MATCH_MULTIPLE_LEGS:
            target_market = leg_obj["market"]
            replaced = any(leg.get("match_key") == match_key and leg.get("market", "h2h") == target_market for leg in coupon)
            coupon = [leg for leg in coupon if not (leg.get("match_key") == match_key and leg.get("market", "h2h") == target_market)]
        else:
            replaced = any(leg.get("match_key") == match_key for leg in coupon)
            coupon = [leg for leg in coupon if leg.get("match_key") != match_key]
        coupon.append(leg_obj)
        context.user_data["coupon"] = coupon
        prefix = f"{t(lang, 'duplicate_leg_msg')}\n\n" if replaced else ""
        await query.edit_message_text(
            prefix + t(lang, "added_leg", match=leg_obj["match_name"], pick=pick_label(lang, leg_obj), odds=leg_obj["odds"], summary=format_coupon_summary(coupon, lang)),
            reply_markup=get_coupon_keyboard(True, lang),
            parse_mode="Markdown",
        )
    elif action == "amt":
        amount = float(parts[1])
        amount = int(amount) if amount.is_integer() else amount
        await build_confirm_message(update, context, amount, from_message=False)
    elif action == "confirm":
        amount = context.user_data.get("combo_amount")
        if not coupon or amount is None:
            await query.edit_message_text(t(lang, "no_confirm_data"))
            return
        ok_bal, total_odds, potential_str, bal_after_str = save_combo(user, coupon, amount)
        if not ok_bal:
            await query.edit_message_text(t(lang, "insufficient_balance", balance=bal_after_str, amount=fmt_num(amount)), parse_mode="Markdown")
            return
        leg_cnt = len(coupon)
        context.user_data["coupon"] = []
        context.user_data.pop("combo_amount", None)
        kind = t(lang, "single") if leg_cnt == 1 else t(lang, "express_n", n=leg_cnt)
        kb = InlineKeyboardMarkup([[InlineKeyboardButton(t(lang, "btn_new_coupon"), callback_data="menu_sports")], [InlineKeyboardButton(t(lang, "btn_my_combos"), callback_data="my_bets_menu")]])
        await query.edit_message_text("\n".join([t(lang, "accepted_title"), "", t(lang, "type_label", kind=kind), t(lang, "odds_label", odds=total_odds), t(lang, "amt_label", amount=fmt_num(amount)), t(lang, "pot_label", potential=potential_str), t(lang, "bal_after_label", balance=bal_after_str)]), reply_markup=kb, parse_mode="Markdown")


def main():
    if not BOT_TOKEN:
        raise RuntimeError("환경변수 BOT_TOKEN을 먼저 설정하세요.")
    init_db()
    load_matches()
    recalculate_and_apply_payouts()

    app = ApplicationBuilder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler(["start", "matches"], lambda u, c: show_sports_menu(u, c, from_message=True)))
    app.add_handler(CommandHandler("admin", admin_command))
    app.add_handler(CommandHandler("money", lambda u, c: show_money_user_menu(u, c, from_message=True)))
    app.add_handler(CommandHandler("summary", summary_report))
    app.add_handler(CommandHandler("export", export_settlement))
    app.add_handler(CallbackQueryHandler(handle_button))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    print("Bot polling started (manual mode, no Odds API)...")
    app.run_polling()


if __name__ == "__main__":
    main()
