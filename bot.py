# bot.py - সম্পূর্ণ অ্যাসিঙ্ক ভার্সন (সব select ইম্পোর্ট ও datetime ফিক্সসহ)

import os
import pathlib
import pytz
import asyncio
from datetime import datetime, timezone
from io import BytesIO
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove
from telegram.ext import (ApplicationBuilder, CommandHandler, MessageHandler, filters,
                          CallbackContext, CallbackQueryHandler, ConversationHandler)
from sqlalchemy import select, func, delete  # ← গ্লোবালি ইম্পোর্ট করা হলো

from models_async import (
    get_async_db, User, Task, Submission, PendingTask, WithdrawRequest,
    TransactionLog, ContactMessage, PlatformEarnings, AdminSMSLog, init_db
)

# গ্লোবাল সাজেস্টেড পার্সেন্টেজ
TASK_COMMISSION_PCT = 0.10
WITHDRAW_FEE_PCT = 0.03

load_dotenv()
BOT_TOKEN = os.getenv("BOT_TOKEN")
ADMIN_ID = int(os.getenv("ADMIN_ID", "0"))
REVIEW_CHAT = os.getenv("REVIEW_CHAT_ID")
MIN_WITHDRAW = float(os.getenv("MIN_WITHDRAW", "50"))
REFER_BONUS = float(os.getenv("REFER_BONUS", 5.0))
BKASH_NOS = os.getenv("BKASH_NUMBERS", "নম্বর সেট করা নেই")
NAGAD_NOS = os.getenv("NAGAD_NUMBERS", "নম্বর সেট করা নেই")
CRYPTO_ADDR = os.getenv("CRYPTO_ADDRESS", "অ্যাড্রেস সেট করা নেই")
BACKUP_CHAT = os.getenv("BACKUP_CHAT_ID")
DAILY_BONUS_STATUS = os.getenv("DAILY_BONUS_STATUS", "on").lower()

if not BOT_TOKEN:
    raise ValueError("BOT_TOKEN missing in .env file")
if not ADMIN_ID:
    raise ValueError("ADMIN_ID missing in .env")

sub_admins_raw = os.getenv("SUB_ADMINS", "")
SUB_ADMIN_LIST = [int(i.strip()) for i in sub_admins_raw.split(",") if i.strip()]

def is_admin(user_id):
    return user_id == ADMIN_ID

def is_any_admin(user_id):
    return user_id == ADMIN_ID or user_id in SUB_ADMIN_LIST

# কনভারসেশন স্টেটস
(TITLE, REWARD, LIMIT, INSTR, PROOF,
 UTITLE, UREWARD, ULIMIT, UINSTR, UPAY_METHOD,
 REJECT_REASON, ADMIN_SEND_PAY_INFO,
 EDIT_FIELD, EDIT_VALUE, UTRANSACTION,
 MOBILE_INPUT, MESSAGE_INPUT, APPLY_REJECT_REASON,
 SEND_USER_ID, SEND_MESSAGE_CONTENT) = range(20)

async def cancel_conversation(update: Update, context: CallbackContext):
    await update.message.reply_text("❌ প্রক্রিয়া বাতিল করা হয়েছে।", reply_markup=ReplyKeyboardRemove())
    return ConversationHandler.END

async def add_log(db, tg_id, action_type, amount=0.0, reason=None, balance_after=None):
    result = await db.execute(select(User).where(User.tg_id == tg_id))
    user = result.scalar_one_or_none()
    log = TransactionLog(
        user_id=user.id if user else None,
        tg_id=tg_id,
        action_type=action_type,
        amount=amount,
        reason=reason,
        balance_after=balance_after
    )
    db.add(log)

async def get_user(db, tg_user):
    result = await db.execute(select(User).where(User.tg_id == tg_user.id))
    user = result.scalar_one_or_none()
    if not user:
        user = User(tg_id=tg_user.id, username=tg_user.username, balance=0.0)
        db.add(user)
        await db.commit()
        await db.refresh(user)
        await add_log(db, tg_user.id, "register", balance_after=0.0)
        await db.commit()
    return user

# ------------------- WELCOME TEXT -------------------
WELCOME_TEXT = """
<b>🌟━━━━━━━━━━━━━━━━━━━━━━━━🌟</b>
<b>      ✦  @Revenue_by_telegrambot  ✦      </b>
<b>🌟━━━━━━━━━━━━━━━━━━━━━━━━🌟</b>

<b>✨ Hello, {name} ✨</b>

━━━━━━━━━━━━━━━━━━━━
<b>🪄 𝟏) Quick Access</b>
• 🟢 /tasks — চলমান task দেখুন
• 🔵 /balance — balance চেক করুন
• 🟣 /refer — referral link নিন
• 🟡 /claim — daily bonus claim করুন
• 🟠 /withdraw — withdraw request দিন
• 🔴 /history — transaction history দেখুন
• ⚪ /contactadmin — support নিন

━━━━━━━━━━━━━━━━━━━━
<b>💎 𝟐) User Benefits</b>
• 🧡 কাজ সহজে বুঝতে পারবেন
• 🎁 Reward আগে থেকেই clear থাকবে
• 🚀 Bonus and referral smooth থাকবে
• 🌈 Support flow organized থাকবে
• ✨ Clean interface trust build করবে
• 🔒 Secure handling feel পাবেন

━━━━━━━━━━━━━━━━━━━━
<b>🎁 𝟑) Creator Benefits</b>
• ✨ Task সুন্দরভাবে highlight হবে
• 📌 Reward, limit, instruction clear থাকবে
• 🔥 Active users-এর সামনে বেশি চোখে পড়বে
• 💼 Professional campaign look তৈরি হবে
• ⚡ Fast approval flow থাকবে
• 🧾 Offer publish করা সহজ হবে
• 🎯 Better presentation = better engagement
• 💰 Campaign value আরও strong দেখাবে

━━━━━━━━━━━━━━━━━━━━
<b>🎨 𝟒) Platform Features</b>
• 🌟 Daily bonus system
• 💸 Withdraw system
• 👥 Referral system
• 📈 Balance tracking
• 🧾 History tracking
• 🛠️ Admin support
• 🎯 Task submission flow
• ✅ Approve / reject management

━━━━━━━━━━━━━━━━━━━━
<b>🚀 𝟓) Get Started</b>
• 🟩 /tasks লিখে শুরু করুন
• 🟦 /balance দিয়ে balance দেখুন
• 🟪 /refer দিয়ে referral link নিন
• 🟨 /claim দিয়ে bonus claim করুন

━━━━━━━━━━━━━━━━━━━━
<b>💫 Welcome aboard!</b>
"""

async def start(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        tgid = update.effective_user.id
        username = update.effective_user.username
        first_name = update.effective_user.first_name or "User"

        result = await db.execute(select(User).where(User.tg_id == tgid))
        user = result.scalar_one_or_none()
        if not user:
            referrerid = None
            if context.args:
                try:
                    refid = int(context.args[0])
                    if refid != tgid:
                        referrerid = refid
                except:
                    pass

            user = User(
                tg_id=tgid,
                username=username,
                referred_by=referrerid,
                balance=0.0
            )
            db.add(user)
            await db.commit()
            await db.refresh(user)
            await add_log(db, tgid, "register", balance_after=0.0)
            await db.commit()

    await update.message.reply_text(
        WELCOME_TEXT.format(name=first_name),
        parse_mode="HTML",
        disable_web_page_preview=True
    )

async def send_mass_bonus(update: Update, context: CallbackContext):
    if update.effective_user.id != ADMIN_ID:
        await update.message.reply_text("❌ এই কমান্ডটি ব্যবহার করার অনুমতি শুধু মেইন অ্যাডমিনের আছে!")
        return

    if not context.args or len(context.args) < 2:
        await update.message.reply_text("⚠️ সঠিক ফরম্যাট: <code>/eidbonus [টাকার_পরিমাণ] [আপনার_বার্তা]</code>\n\n<b>উদাহরণ:</b> <code>/eidbonus 5 ঈদ মোবারক! সবাইকে ৫ টাকা ঈদ বোনাস দেওয়া হলো।</code>", parse_mode='HTML')
        return

    try:
        bonus_amount = float(context.args[0])
    except ValueError:
        await update.message.reply_text("❌ টাকার পরিমাণটি অবশ্যই সংখ্যায় হতে হবে!")
        return

    custom_message = " ".join(context.args[1:])

    async with get_async_db() as db:
        result = await db.execute(select(User))
        users = result.scalars().all()
        if not users:
            await update.message.reply_text("❌ বটে কোনো মেম্বার পাওয়া যায়নি।")
            return

        await update.message.reply_text(f"⏳ মোট {len(users)} জন মেম্বারকে {bonus_amount:.2f}৳ বোনাস পাঠানো শুরু হয়েছে... দয়া করে অপেক্ষা করুন।")

        success_count = 0
        for idx, u in enumerate(users):
            try:
                u.balance += bonus_amount
                await add_log(db, u.tg_id, "eid_bonus", amount=bonus_amount, reason="Bonus Received", balance_after=u.balance)
                notification_text = (
                    f"🎁 <b>Admin স্পেশাল বোনাস!</b> 🎁\n"
                    f"━━━━━━━━━━━━━━━━━━━\n"
                    f"{custom_message}\n\n"
                    f"💰 আপনার অ্যাকাউন্টে <b>+{bonus_amount:.2f}৳</b> যোগ করা হয়েছে।\n"
                    f"📊 বর্তমান ব্যালেন্স: {u.balance:.2f}৳\n"
                    f"━━━━━━━━━━━━━━━━━━━\n"
                    f"📝 বিবরণ দেখতে /history কমান্ড দিন।"
                )
                await context.bot.send_message(chat_id=u.tg_id, text=notification_text, parse_mode='HTML')
                success_count += 1
                if (idx + 1) % 20 == 0:
                    await asyncio.sleep(0.5)
            except Exception as user_err:
                print(f"Could not send bonus to {u.tg_id}: {user_err}")
                continue
        await db.commit()
        await update.message.reply_text(f"✅ <b>বোনাস সফলভাবে সম্পন্ন!</b>\n\n📊 মোট {success_count} জন মেম্বার বোনাস ও নোটিফিকেশন পেয়েছেন।")

async def leaderboard_cmd(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        current_user_tg_id = update.effective_user.id
        result = await db.execute(select(User).order_by(User.balance.desc()).limit(5))
        top_earners = result.scalars().all()
        result_all = await db.execute(select(User))
        all_users = result_all.scalars().all()
        refer_counts = []
        for u in all_users:
            cnt = await db.execute(select(func.count()).where(User.referred_by == u.tg_id))
            count = cnt.scalar_one()
            if count > 0:
                refer_counts.append({'user': u, 'count': count})
        top_referrers = sorted(refer_counts, key=lambda x: x['count'], reverse=True)[:5]

        msg = "🏆 <b>বটের সেরা মেম্বারদের লিডারবোর্ড</b> 🏆\n━━━━━━━━━━━━━━━━━━━━\n\n"
        medals = ["🥇", "🥈", "🥉", "4️⃣", "5️⃣"]

        def mask_id(tg_id):
            if tg_id == current_user_tg_id:
                return f"<code>{tg_id}</code> (You)"
            id_str = str(tg_id)
            if len(id_str) > 7:
                return f"<code>{id_str[:4]}***{id_str[-3:]}</code>"
            else:
                return f"<code>{id_str[:3]}***</code>"

        msg += "💰 <b>শীর্ষ ৫ জন সর্বোচ্চ আয়কারী:</b>\n"
        for idx, u in enumerate(top_earners):
            msg += f"{medals[idx]} ID: {mask_id(u.tg_id)} — <b>{u.balance:.2f}৳</b>\n"
        msg += "\n━━━━━━━━━━━━━━━━━━━━\n\n"
        msg += "👥 <b>শীর্ষ ৫ জন সফল রেফারার:</b>\n"
        if not top_referrers:
            msg += "<i>বর্তমানে কোনো রেফারার রেকর্ড নেই।</i>\n"
        else:
            for idx, item in enumerate(top_referrers):
                u = item['user']
                count = item['count']
                msg += f"{medals[idx]} ID: {mask_id(u.tg_id)} — <b>{count} জন</b>\n"
        msg += "\n━━━━━━━━━━━━━━━━━━━━\n<i>কঠোর পরিশ্রম করুন এবং লিডারবোর্ডের শীর্ষে চলে আসুন! 🚀</i>"
        await update.message.reply_text(msg, parse_mode='HTML')

async def history_cmd(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        tg_id = update.effective_user.id
        result = await db.execute(select(TransactionLog).where(TransactionLog.tg_id == tg_id).order_by(TransactionLog.timestamp.desc()).limit(7))
        logs = result.scalars().all()
        if not logs:
            await update.message.reply_text("ℹ️ <b>আপনার অ্যাকাউন্টে এখনও কোনো লেনদেনের ইতিহাস নেই।</b>\n\nডেইলি বোনাস বা টাস্ক কমপ্লিট করলে এখানে হিস্টোরি দেখতে পাবেন।", parse_mode='HTML')
            return
        msg = f"📝 <b>আপনার শেষ {len(logs)}টি লেনদেনের বিবরণী</b>\n━━━━━━━━━━━━━━━━━━━━━\n\n"
        for log in logs:
            date_str = log.timestamp.strftime("%Y-%m-%d %H:%M")
            action = log.action_type
            emoji = "ℹ️"
            action_title = action.replace("_", " ").title()
            if "bonus" in action:
                emoji = "🎁"
                action_title = "ডেইলি বোনাস"
            elif "referral_bonus_lvl1" in action:
                emoji = "👥"
                action_title = "রেফার বোনাস (লেভেল ১)"
            elif "referral_bonus_lvl2" in action:
                emoji = "👥"
                action_title = "রেফার বোনাস (লেভেল ২)"
            elif "task" in action or "approve" in action:
                emoji = "✅"
                action_title = "টাস্ক রিওয়ার্ড"
            elif "withdraw" in action:
                emoji = "💸"
                action_title = "উইথড্র"
            elif "addmoney" in action:
                emoji = "💰"
                action_title = "অ্যাড মানি (Admin)"
            elif "cutmoney" in action:
                emoji = "✂️"
                action_title = "কাট মানি (Admin)"
            elif action == "register":
                emoji = "📱"
                action_title = "অ্যাকাউন্ট রেজিস্ট্রেশন"
            sign = "-" if "withdraw" in action or "cutmoney" in action else "+"
            msg += f"{emoji} <b>{action_title}</b>\n"
            if log.reason:
                msg += f"   └ 💬 <i>{log.reason}</i>\n"
            msg += f"   └ 💵 পরিমাণ: <b>{sign}{log.amount:.2f}৳</b>\n"
            if log.balance_after is not None:
                msg += f"   └ 📊 ব্যালেন্স: {log.balance_after:.2f}৳\n"
            msg += f"   └ 🕒 সময়: <code>{date_str}</code>\n─────────────────────\n"
        msg += f"\n💡 নিয়মিত কাজ করুন এবং সৎভাবে আয় করুন! 🚀"
        await update.message.reply_text(msg, parse_mode='HTML')

async def balance_cmd(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        user = await get_user(db, update.effective_user)
        tg_id = update.effective_user.id
        bot_info = await context.bot.get_me()
        refer_link = f"https://t.me/{bot_info.username}?start={tg_id}"
        msg = (
            f"💰 <b>আপনার প্রোফাইল ও ব্যালেন্স</b>\n━━━━━━━━━━━━━━━━━━\n"
            f"💵 <b>বর্তমান ব্যালেন্স:</b> <code>{user.balance}</code>৳\n\n"
            f"📢 <b>রেফারেল বোনাস নীতি:</b>\nআপনার লিঙ্কে কেউ জয়েন করে <b>প্রথম কাজ সফলভাবে সম্পন্ন করলে</b> আপনি {REFER_BONUS}৳ বোনাস পাবেন।\n\n"
            f"🔗 <b>আপনার রেফারেল লিঙ্ক:</b>\n<code>{refer_link}</code>\n━━━━━━━━━━━━━━━━━━"
        )
        await update.message.reply_text(msg, parse_mode='HTML')

async def daily_bonus_cmd(update: Update, context: CallbackContext):
    if DAILY_BONUS_STATUS != "on":
        await update.message.reply_text("⚠️ দুঃখিত, বর্তমানে ডেইলি বোনাস অফারটি বন্ধ রয়েছে।")
        return
    async with get_async_db() as db:
        user = await get_user(db, update.effective_user)
        now = datetime.now(timezone.utc)
        
        if user.daily_bonus_count >= 7:
            await update.message.reply_text("❌ আপনি ইতিমধ্যে আপনার ৭ দিনের ডেইলি বোনাস সম্পূর্ণ করে ফেলেছেন! এই অফারটি আপনার জন্য আর উপলব্ধ নেই।")
            return
            
        if user.last_bonus_claim:
            last_claim = user.last_bonus_claim
            if last_claim.tzinfo is None:
                last_claim = last_claim.replace(tzinfo=timezone.utc)
            time_passed = now - last_claim
            if time_passed.total_seconds() < 86400:
                remaining_seconds = 86400 - time_passed.total_seconds()
                hours = int(remaining_seconds // 3600)
                minutes = int((remaining_seconds % 3600) // 60)
                await update.message.reply_text(f"⏳ আপনি আজ ইতিমধ্যে বোনাস ক্লেম করেছেন! আবার <b>{hours} ঘণ্টা {minutes} মিনিট</b> পর ক্লেম করতে পারবেন।", parse_mode='HTML')
                return
                
        next_day = user.daily_bonus_count + 1
        bonus_amount = next_day * 0.50
        user.balance += bonus_amount
        user.daily_bonus_count = next_day
        user.last_bonus_claim = now
        await db.commit()
        
        await add_log(db, user.tg_id, "daily_bonus", amount=bonus_amount, reason=f"Day {next_day} Claim", balance_after=user.balance)
        await db.commit()
        
        msg = (
            f"🎁 <b>ডেইলি বোনাস ক্লেম সফল!</b>\n━━━━━━━━━━━━━━━━━━\n"
            f"📅 <b>আজকের দিন:</b> দিন {next_day}/৭\n"
            f"💰 <b>প্রাপ্ত বোনাস:</b> <code>{bonus_amount:.2f}</code>৳\n"
            f"💵 <b>বর্তমান মোট ব্যালেন্স:</b> <code>{user.balance:.2f}</code>৳\n━━━━━━━━━━━━━━━━━━\n"
            f"<i>আগামীকাল আবার ক্লেম করতে /claim কমান্ড দিন। ৭ দিন পূর্ণ হওয়ার পর এই বোনাসটি চিরতরে বন্ধ হয়ে যাবে।</i>"
        )
        await update.message.reply_text(msg, parse_mode='HTML')

async def tasks_cmd(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        user = await get_user(db, update.effective_user)
        result = await db.execute(select(Task).where(Task.active == True))
        tasks = result.scalars().all()
        chat_id = update.effective_chat.id
        sent = False
        
        for t in tasks:
            sub_result = await db.execute(
                select(Submission).where(Submission.task_id == t.id, Submission.user_id == user.id)
                .order_by(Submission.submitted_at.desc())
            )
            sub = sub_result.scalar_one_or_none()
            
            if not sub or sub.status == "rejected":
                if t.limit > 0 and t.completed_count >= t.limit:
                    continue
                due_text = f"\n📊 <b>লিমিট:</b> {t.limit} | ✅ <b>কমপ্লিট:</b> {t.completed_count} | ⏳ <b>বাকি:</b> {t.limit - t.completed_count}" if t.limit > 0 else "\n📊 <b>লিমিট:</b> আনলিমিটেড"
                btn = InlineKeyboardMarkup([[InlineKeyboardButton("সাবমিট প্রুফ", callback_data=f"submit:{t.id}")]])
                msg = f"🆔 <b>টাস্ক নং: {t.id}</b>\n📌 <b>{t.title}</b>\n💰 <b>পুরষ্কার:</b> {t.reward}৳\n📝 <b>নির্দেশিকা:</b> {t.instructions}{due_text}"
                await context.bot.send_message(chat_id=chat_id, text=msg, reply_markup=btn, parse_mode='HTML')
                sent = True
                
        if not sent:
            text = "বর্তমানে আপনার জন্য কোনো কাজ নেই।"
            if update.message:
                await update.message.reply_text(text)
            elif update.callback_query:
                await update.callback_query.message.reply_text(text)

# ------------------- পেন্ডিং কমান্ড -------------------
async def pending_cmd(update: Update, context: CallbackContext):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("❌ এই কমান্ডটি শুধু অ্যাডমিনদের জন্য।")
        return

    async with get_async_db() as db:
        pending_subs_count = await db.execute(select(func.count()).select_from(Submission).where(Submission.status == "pending"))
        pending_subs_count = pending_subs_count.scalar_one()
        pending_withdraws_count = await db.execute(select(func.count()).select_from(WithdrawRequest).where(WithdrawRequest.status == "pending"))
        pending_withdraws_count = pending_withdraws_count.scalar_one()
        pending_apps_count = await db.execute(select(func.count()).select_from(PendingTask))
        pending_apps_count = pending_apps_count.scalar_one()

        keyboard = []
        if pending_subs_count > 0:
            keyboard.append([InlineKeyboardButton(f"📝 টাস্ক সাবমিশন ({pending_subs_count})", callback_data="pending_cat:submissions")])
        if pending_withdraws_count > 0:
            keyboard.append([InlineKeyboardButton(f"💰 উইথড্র রিকোয়েস্ট ({pending_withdraws_count})", callback_data="pending_cat:withdrawals")])
        if pending_apps_count > 0:
            keyboard.append([InlineKeyboardButton(f"📢 টাস্ক আবেদন ({pending_apps_count})", callback_data="pending_cat:applications")])

        if not keyboard:
            await update.message.reply_text("🎉 বর্তমানে কোনো পেন্ডিং আইটেম নেই!")
            return

        keyboard.append([InlineKeyboardButton("🔙 বন্ধ করুন", callback_data="pending_close")])
        reply_markup = InlineKeyboardMarkup(keyboard)

        await update.message.reply_text(
            "📋 <b>পেন্ডিং আইটেম লিস্ট</b>\nনিচের ক্যাটাগরি থেকে নির্বাচন করুন:",
            parse_mode='HTML',
            reply_markup=reply_markup
        )

async def show_pending_category(update: Update, context: CallbackContext, category: str):
    query = update.callback_query
    await query.answer()

    page = context.user_data.get('pending_page', 0)
    items_per_page = 5

    async with get_async_db() as db:
        if category == "submissions":
            result = await db.execute(select(Submission).where(Submission.status == "pending"))
            items = result.scalars().all()
            title = "📝 পেন্ডিং টাস্ক সাবমিশন"
            empty_msg = "কোনো পেন্ডিং সাবমিশন নেই।"
            def make_button(item):
                return InlineKeyboardButton(
                    f"#{item.id} - টাস্ক {item.task_id} (ইউজার {item.user_id})",
                    callback_data=f"pending_view:submission:{item.id}"
                )
        elif category == "withdrawals":
            result = await db.execute(select(WithdrawRequest).where(WithdrawRequest.status == "pending"))
            items = result.scalars().all()
            title = "💰 পেন্ডিং উইথড্র রিকোয়েস্ট"
            empty_msg = "কোনো পেন্ডিং উইথড্র রিকোয়েস্ট নেই।"
            def make_button(item):
                return InlineKeyboardButton(
                    f"#{item.id} - {item.amount}৳ ({item.tg_id})",
                    callback_data=f"pending_view:withdrawal:{item.id}"
                )
        elif category == "applications":
            result = await db.execute(select(PendingTask))
            items = result.scalars().all()
            title = "📢 পেন্ডিং টাস্ক আবেদন"
            empty_msg = "কোনো পেন্ডিং টাস্ক আবেদন নেই।"
            def make_button(item):
                return InlineKeyboardButton(
                    f"#{item.id} - {item.title} (ইউজার {item.tg_id})",
                    callback_data=f"pending_view:application:{item.id}"
                )
        else:
            await query.edit_message_text("❌ ভুল ক্যাটাগরি!")
            return

        if not items:
            await query.edit_message_text(f"{empty_msg}\n\n🔙 ব্যাক করতে /pending দিন।")
            return

        start = page * items_per_page
        end = start + items_per_page
        page_items = items[start:end]

        keyboard = []
        for item in page_items:
            keyboard.append([make_button(item)])

        nav_buttons = []
        if page > 0:
            nav_buttons.append(InlineKeyboardButton("◀ আগের পৃষ্ঠা", callback_data=f"pending_cat:{category}:prev"))
        if end < len(items):
            nav_buttons.append(InlineKeyboardButton("পরের পৃষ্ঠা ▶", callback_data=f"pending_cat:{category}:next"))
        if nav_buttons:
            keyboard.append(nav_buttons)

        keyboard.append([InlineKeyboardButton("🔙 মূল মেনুতে ফিরুন", callback_data="pending_main")])

        total_pages = (len(items) + items_per_page - 1) // items_per_page
        text = f"📋 <b>{title}</b> (পৃষ্ঠা {page+1}/{total_pages})\n━━━━━━━━━━━━━━━━━━━━\nনিচের একটি আইটেম সিলেক্ট করুন:"

        await query.edit_message_text(text, parse_mode='HTML', reply_markup=InlineKeyboardMarkup(keyboard))

async def show_pending_item(update: Update, context: CallbackContext, item_type: str, item_id: int):
    query = update.callback_query
    await query.answer()

    async with get_async_db() as db:
        if item_type == "submission":
            result = await db.execute(select(Submission).where(Submission.id == item_id, Submission.status == "pending"))
            sub = result.scalar_one_or_none()
            if not sub:
                await query.edit_message_text("❌ এই সাবমিশনটি আর পেন্ডিং নেই বা মুছে ফেলা হয়েছে।")
                return
            task_result = await db.execute(select(Task).where(Task.id == sub.task_id))
            task = task_result.scalar_one_or_none()
            user_result = await db.execute(select(User).where(User.id == sub.user_id))
            user = user_result.scalar_one_or_none()
            if not task or not user:
                await query.edit_message_text("❌ সংশ্লিষ্ট টাস্ক বা ইউজার পাওয়া যায়নি।")
                return

            msg_text = (
                f"📌 <b>সাবমিশন বিস্তারিত</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━\n"
                f"🆔 সাবমিশন আইডি: <code>{sub.id}</code>\n"
                f"👤 ইউজার আইডি: <code>{user.tg_id}</code> (@{user.username or 'No_Username'})\n"
                f"📌 টাস্ক: {task.title} (ID: {task.id})\n"
                f"💰 রিওয়ার্ড: {task.reward}৳\n"
                f"📅 জমা: {sub.submitted_at.strftime('%Y-%m-%d %H:%M:%S') if sub.submitted_at else 'N/A'}\n"
            )
            if sub.proof:
                msg_text += f"📄 প্রুফ: <code>{sub.proof[:200]}</code>\n"

            keyboard = InlineKeyboardMarkup([
                [InlineKeyboardButton("✅ অ্যাপ্রুভ", callback_data=f"sapp:{sub.id}"),
                 InlineKeyboardButton("❌ রিজেক্ট (কারণসহ)", callback_data=f"srej_reason:{sub.id}")],
                [InlineKeyboardButton("🔙 পেন্ডিং লিস্টে ফিরুন", callback_data=f"pending_cat:submissions")]
            ])

            if sub.photo_file_id:
                try:
                    await query.message.reply_photo(photo=sub.photo_file_id, caption=msg_text, reply_markup=keyboard, parse_mode='HTML')
                    await query.delete_message()
                except Exception as e:
                    await query.edit_message_text(f"{msg_text}\n⚠️ ছবি লোড করতে সমস্যা।\n{str(e)}", reply_markup=keyboard, parse_mode='HTML')
            else:
                await query.edit_message_text(msg_text, reply_markup=keyboard, parse_mode='HTML')

        elif item_type == "withdrawal":
            result = await db.execute(select(WithdrawRequest).where(WithdrawRequest.id == item_id, WithdrawRequest.status == "pending"))
            w = result.scalar_one_or_none()
            if not w:
                await query.edit_message_text("❌ এই উইথড্র রিকোয়েস্ট আর পেন্ডিং নেই।")
                return
            user_result = await db.execute(select(User).where(User.id == w.user_id))
            user = user_result.scalar_one_or_none()
            msg_text = (
                f"💰 <b>উইথড্র রিকোয়েস্ট বিস্তারিত</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━\n"
                f"🆔 রিকোয়েস্ট আইডি: <code>{w.id}</code>\n"
                f"👤 ইউজার আইডি: <code>{w.tg_id}</code> (@{user.username if user else 'N/A'})\n"
                f"💵 পরিমাণ: <b>{w.amount}৳</b>\n"
                f"🏦 মেথড: <code>{w.method}</code>\n"
                f"📅 আবেদনের সময়: {w.requested_at.strftime('%Y-%m-%d %H:%M:%S')}\n"
            )
            keyboard = InlineKeyboardMarkup([
                [InlineKeyboardButton("✅ পেমেন্ট কমপ্লিট", callback_data=f"wpay:{w.id}"),
                 InlineKeyboardButton("❌ রিজেক্ট", callback_data=f"wrej:{w.id}")],
                [InlineKeyboardButton("🔙 পেন্ডিং লিস্টে ফিরুন", callback_data=f"pending_cat:withdrawals")]
            ])
            await query.edit_message_text(msg_text, reply_markup=keyboard, parse_mode='HTML')

        elif item_type == "application":
            result = await db.execute(select(PendingTask).where(PendingTask.id == item_id))
            app = result.scalar_one_or_none()
            if not app:
                await query.edit_message_text("❌ এই টাস্ক আবেদনটি আর উপলব্ধ নেই।")
                return
            user_result = await db.execute(select(User).where(User.tg_id == app.tg_id))
            user = user_result.scalar_one_or_none()
            total_cost = float(app.reward) * int(app.limit)
            msg_text = (
                f"📢 <b>টাস্ক আবেদন বিস্তারিত</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━\n"
                f"🆔 আবেদন আইডি: <code>{app.id}</code>\n"
                f"👤 আবেদনকারী আইডি: <code>{app.tg_id}</code> (@{user.username if user else 'N/A'})\n"
                f"📌 টাস্ক: {app.title}\n"
                f"📝 নির্দেশনা: {app.instructions}\n"
                f"💰 প্রতি কাজের রেট: {app.reward}৳\n"
                f"👥 লিমিট: {app.limit} জন\n"
                f"💵 মোট বিল: <b>{total_cost:.2f}৳</b>\n"
                f"🏦 পেমেন্ট মেথড: {app.method}\n"
                f"🔑 TxID: <code>{app.payment_details}</code>\n"
                f"📅 জমা: {app.created_at.strftime('%Y-%m-%d %H:%M:%S')}\n"
            )
            keyboard = InlineKeyboardMarkup([
                [InlineKeyboardButton("✅ লাইভ করুন", callback_data=f"uapp:{app.tg_id}"),
                 InlineKeyboardButton("❌ রিজেক্ট (কারণসহ)", callback_data=f"urej_reason:{app.tg_id}")],
                [InlineKeyboardButton("🔙 পেন্ডিং লিস্টে ফিরুন", callback_data=f"pending_cat:applications")]
            ])
            await query.edit_message_text(msg_text, reply_markup=keyboard, parse_mode='HTML')

# ------------------- উইথড্র -------------------
async def withdraw_cmd(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        user = await get_user(db, update.effective_user)
        tg_id = update.effective_user.id

        result = await db.execute(select(WithdrawRequest).where(WithdrawRequest.tg_id == tg_id, WithdrawRequest.status == "pending"))
        existing_pending = result.scalar_one_or_none()
        if existing_pending:
            await update.message.reply_text("⚠️ আপনার ইতিমধ্যে একটি পেন্ডিং উইথড্র রিকোয়েস্ট আছে। সেটি প্রসেস হওয়া পর্যন্ত নতুন রিকোয়েস্ট করতে পারবেন না।")
            return

        if len(context.args) < 3:
            await update.message.reply_text(
                f"❌ ভুল ফরমেট! সঠিক নিয়ম: <code>/withdraw পরিমাণ মেথড নাম্বার</code>\n"
                f"উদাহরণ: <code>/withdraw {int(MIN_WITHDRAW)} bKash 017xxxxxxxx</code>", 
                parse_mode='HTML'
            )
            return
            
        try:
            amount = float(context.args[0])
        except ValueError:
            await update.message.reply_text("⚠️ সঠিক সংখ্যায় টাকার পরিমাণ লিখুন।")
            return
            
        withdraw_fee = amount * WITHDRAW_FEE_PCT
        total_deduction = amount + withdraw_fee

        if amount < MIN_WITHDRAW:
            await update.message.reply_text(f"⚠️ সর্বনিম্ন {int(MIN_WITHDRAW)}৳ উইথড্র করা যাবে।")
        elif user.balance < total_deduction:
            await update.message.reply_text(
                f"⚠️ পর্যাপ্ত ব্যালেন্স নেই। ৩% ফিসহ আপনার প্রয়োজন <b>{total_deduction:.2f}৳</b>।\n"
                f"আপনার বর্তমান ব্যালেন্স: <b>{user.balance:.2f}৳</b>"
            , parse_mode='HTML')
        else:
            payment_method = context.args[1]
            payment_info = " ".join(context.args[2:])
            full_details = f"{payment_method} - {payment_info}"
            
            try:
                req = WithdrawRequest(user_id=user.id, tg_id=tg_id, amount=amount, method=full_details, status="pending")
                db.add(req)
                await db.flush()
                
                user.balance -= total_deduction
                
                earning_log = PlatformEarnings(source='withdraw_fee', amount=withdraw_fee, reference_id=req.id)
                db.add(earning_log)
                
                await add_log(db, tg_id, "withdraw_request", total_deduction, 
                        reason=f"Withdrew {amount:.2f}৳ + {withdraw_fee:.2f}৳ (3% Fee)", balance_after=user.balance)
                await db.commit()
                
                kb = InlineKeyboardMarkup([[
                    InlineKeyboardButton("✅ Mark as Paid", callback_data=f"wpay:{req.id}"),
                    InlineKeyboardButton("❌ Reject", callback_data=f"wrej:{req.id}")
                ]])
                
                msg = (
                    f"💰 <b>নতুন উইথড্র রিকোয়েস্ট!</b>\n\n"
                    f"👤 <b>ইউজার আইডি:</b> <code>{tg_id}</code>\n"
                    f"💵 <b>উইথড্র পরিমাণ:</b> <code>{amount:.2f}</code>৳\n"
                    f"⚡ <b>উইথড্র ফি (৩%):</b> <code>{withdraw_fee:.2f}</code>৳\n"
                    f"💳 <b>মোট কর্তন:</b> <code>{total_deduction:.2f}</code>৳\n"
                    f"🏦 <b>মেথড:</b> <code>{payment_method}</code>\n"
                    f"📱 <b>পেমেন্ট তথ্য:</b> <code>{payment_info}</code>"
                )
                
                await context.bot.send_message(chat_id=ADMIN_ID, text=msg, reply_markup=kb, parse_mode='HTML')
                await update.message.reply_text(f"✅ আপনার {amount:.2f}৳ উইথড্র রিকোয়েস্টটি সফলভাবে জমা হয়েছে (৩% ফি কেটে নেওয়া হয়েছে)। পেমেন্ট সম্পন্ন হলে জানানো হবে.")
            
            except Exception as e:
                await db.rollback()
                await update.message.reply_text(f"❌ উইথড্র প্রসেস করতে সমস্যা হয়েছে। পুনরায় চেষ্টা করুন। এরর: {e}")

async def refer_cmd(update: Update, context: CallbackContext):
    tg_id = update.effective_user.id
    bot_info = await context.bot.get_me()
    refer_link = f"https://t.me/{bot_info.username}?start={tg_id}"
    msg = (
        f"👥 <b>রেফারেল প্রোগ্রাম</b>\n---------------------------\n"
        f"আপনার বন্ধুদের আমাদের বটে আমন্ত্রণ জানান এবং প্রতি রেফারেলে জিতে নিন <b>{REFER_BONUS}৳</b>!\n\n"
        f"🔗 <b>আপনার রেফারেল লিঙ্ক:</b>\n<code>{refer_link}</code>\n\n"
        f"<i>লিঙ্কটি কপি করে আপনার বন্ধুদের পাঠান। তারা জয়েন করলেই আপনার ব্যালেন্সে টাকা যোগ হবে (প্রথম কাজ এপ্রুভের পর)।</i>"
    )
    await update.message.reply_text(msg, parse_mode='HTML')

async def get_media_by_id_cmd(update: Update, context: CallbackContext):
    if not is_any_admin(update.effective_user.id):
        await update.message.reply_text("❌ এই কমান্ড ব্যবহারের অনুমতি শুধু অ্যাডমিনদের আছে।")
        return

    if not context.args or len(context.args) < 1:
        await update.message.reply_text(
            "⚠️ <b>ব্যবহারের নিয়ম:</b>\n"
            "<code>/photoid ফাইল_বা_ফটো_আইডি</code>\n\n"
            "প্রমাণ বা লগ শিট থেকে File ID কপি করে এই কমান্ডের সাথে দিন।", 
            parse_mode='HTML'
        )
        return

    file_id = context.args[0].strip()
    await update.message.reply_text("⏳ টেলিগ্রাম সার্ভার থেকে ফাইলটি খুঁজে বের করা হচ্ছে, দয়া করে অপেক্ষা করুন...")

    try:
        try:
            await context.bot.send_document(chat_id=update.effective_chat.id, document=file_id, caption=f"📁 <b>উদ্ধারকৃত ডকুমেন্ট/ফাইল</b>\n<code>{file_id}</code>", parse_mode='HTML')
            return
        except Exception:
            pass
        await context.bot.send_photo(chat_id=update.effective_chat.id, photo=file_id, caption=f"🖼️ <b>উদ্ধারকৃত ছবি/ফটো</b>\n<code>{file_id}</code>", parse_mode='HTML')
    except Exception as e:
        await update.message.reply_text(f"❌ <b>ফাইলটি উদ্ধার করা যায়নি!</b>\n⚠️ কারণ: <i>{e}</i>\n\nদয়া করে নিশ্চিত হোন যে আপনার দেওয়া ফাইল আইডিটি সঠিক এবং এটি টেলিগ্রাম সার্ভার থেকে মুছে ফেলা হয়নি।", parse_mode='HTML')

async def stats_cmd(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        result = await db.execute(select(Task))
        tasks = result.scalars().all()
        task_report = ""
        total_payout = 0.0
        for t in tasks:
            task_report += f"📌 {t.title}\n   └ ✅ সম্পন্ন: {t.completed_count}/{t.limit if t.limit>0 else '∞'} | 💰 রেট: {t.reward}৳\n"
            total_payout += t.completed_count * t.reward
        result_users = await db.execute(select(User))
        users = result_users.scalars().all()
        total_balance = sum(u.balance for u in users)
        total_paid = max(0, total_payout - total_balance)
        top_users_result = await db.execute(select(User).order_by(User.balance.desc()).limit(5))
        top_users = top_users_result.scalars().all()
        top_report = ""
        for i, u in enumerate(top_users, 1):
            masked = str(u.tg_id)[:4] + "****"
            top_report += f"{i}. {masked} | 💰 ব্যালেন্স: {u.balance}৳\n"
        msg = (f"📊 <b>বট পাবলিক স্ট্যাটাস</b>\n----------------------------------\n👥 <b>মোট মেম্বার:</b> {len(users)} জন\n📋 <b>চলমান টাস্ক:</b> {len(tasks)} টি\n\n📝 <b>টাস্ক আপডেট:</b>\n{task_report}\n💰 <b>পেমেন্ট হিস্ট্রি (টাস্ক ভিত্তিক):</b>\n✅ <b>মোট পেইড:</b> {total_paid:.2f}৳\n⏳ <b>পেন্ডিং পেমেন্ট:</b> {total_balance:.2f}৳\n\n🏆 <b>লিডারবোর্ড (টপ ৫):</b>\n{top_report}")
        if update.message:
            await update.message.reply_text(msg, parse_mode='HTML')
        elif update.callback_query:
            await update.callback_query.message.reply_text(msg, parse_mode='HTML')

# ------------------- ইউজার টাস্ক আবেদন -------------------
async def apply_task_start(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        result = await db.execute(select(func.count()).select_from(PendingTask).where(PendingTask.tg_id == update.effective_user.id))
        pending_count = result.scalar_one()
        if pending_count > 0:
            await update.message.reply_text(
                "⚠️ <b>আপনার ইতিমধ্যে একটি পেন্ডিং টাস্ক আছে!</b>\n"
                "এডমিন সেটি রিভিউ করার পরই আপনি নতুন টাস্ক আবেদন করতে পারবেন।\n"
                "অ্যাপ্রুভ বা রিজেক্ট হতে কিছু সময় লাগতে পারে, দয়া করে অপেক্ষা করুন।",
                parse_mode='HTML'
            )
            return ConversationHandler.END
    await update.message.reply_text("📝 <b>নতুন টাস্কের আবেদন!</b>\nটাস্কের একটি সুন্দর শিরোনাম বা নাম দিন:", parse_mode='HTML')
    return UTITLE

async def get_utitle(update: Update, context: CallbackContext):
    context.user_data['apply_title'] = update.message.text
    await update.message.reply_text("💰 প্রতি কাজের জন্য ইউজারকে কত টাকা পুরষ্কার দিতে চান? (যেমন: 2 বা 5.50):")
    return UREWARD

async def get_ureward(update: Update, context: CallbackContext):
    try:
        reward = float(update.message.text)
        context.user_data['apply_reward'] = reward
        await update.message.reply_text("👥 কতজন ইউজার এই কাজটি করতে পারবে? মোট কর্মী লিমিট দিন (যেমন: 50 বা 100):")
        return ULIMIT
    except ValueError:
        await update.message.reply_text("❌ অনুগ্রহ করে সঠিক সংখ্যার অ্যামাউন্ট দিন (যেমন: 2.50):")
        return UREWARD

async def get_ulimit(update: Update, context: CallbackContext):
    try:
        limit = int(update.message.text)
        context.user_data['apply_limit'] = limit
        await update.message.reply_text("📝 কাজের সম্পূর্ণ নিয়মাবলী বা নির্দেশনা পরিষ্কার করে লিখুন (Instructions):")
        return UINSTR
    except ValueError:
        await update.message.reply_text("❌ অনুগ্রহ করে সঠিক পূর্ণসংখ্যা দিন (যেমন: 100):")
        return ULIMIT

async def get_uinstr(update: Update, context: CallbackContext):
    context.user_data['apply_instructions'] = update.message.text

    bkash = BKASH_NOS if BKASH_NOS else "bKash (নম্বর সেট করা নেই)"
    nagad = NAGAD_NOS if NAGAD_NOS else "Nagad (নম্বর সেট করা নেই)"
    crypto = CRYPTO_ADDR if CRYPTO_ADDR else "Crypto Wallet (অ্যাড্রেস সেট করা নেই)"

    payment_methods_text = (
        f"💳 <b>আমাদের পেমেন্ট মেথডসমূহ:</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"🔸 <b>bKash:</b> <code>{bkash}</code>\n"
        f"🔸 <b>Nagad:</b> <code>{nagad}</code>\n"
        f"🔸 <b>Crypto Wallet:</b> <code>{crypto}</code>\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"👉 আপনি উপরের কোন মেথডটি ব্যবহার করে পেমেন্ট করতে চান? মেথডের নামটি লিখে পাঠান (যেমন: bKash বা Nagad):"
    )

    await update.message.reply_text(payment_methods_text, parse_mode='HTML')
    return UPAY_METHOD

async def get_upay_method(update: Update, context: CallbackContext):
    method = update.message.text
    context.user_data['apply_method'] = method

    reward = context.user_data.get('apply_reward')
    limit = context.user_data.get('apply_limit')
    total_cost = float(reward) * int(limit)

    user_text = (
        f"⏳ <b>আপনার টাস্কের হিসাব ও পেমেন্ট রিকোয়েস্ট!</b>\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"📌 <b>টাস্ক:</b> {context.user_data.get('apply_title')}\n"
        f"🔹 প্রতি কাজের রেট: {reward:.2f}৳\n"
        f"🔹 মোট কর্মী লিমিট: {limit} জন\n"
        f"💵 <b>আপনার মোট বিল: <u>{total_cost:.2f}৳</u></b>\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"ℹ️ অনুগ্রহ করে আমাদের অফিশিয়াল {method} নম্বরে মোট <b>{total_cost:.2f}৳</b> পেমেন্ট সম্পন্ন করুন।\n\n"
        f"👉 পেমেন্ট সম্পন্ন করার পর আপনার <b>Transaction ID (TxID)</b> টি এখানে লিখে পাঠান:"
    )
    await update.message.reply_text(user_text, parse_mode='HTML')
    return UTRANSACTION

async def get_utransaction(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        user = await get_user(db, update.effective_user)
        tx_id = update.message.text

        title = context.user_data.get('apply_title')
        reward = context.user_data.get('apply_reward')
        limit = context.user_data.get('apply_limit')
        instructions = context.user_data.get('apply_instructions')
        method = context.user_data.get('apply_method')

        pending = PendingTask(
            tg_id=user.tg_id,
            title=title,
            reward=reward,
            limit=limit,
            instructions=instructions,
            method=f"{method} (TxID: {tx_id})",
            payment_details=tx_id
        )
        db.add(pending)
        await db.commit()

        total_cost = float(reward) * int(limit)

        keyboard = InlineKeyboardMarkup([
            [InlineKeyboardButton("✅ Confirm & Live Task", callback_data=f"uapp:{user.tg_id}"),
             InlineKeyboardButton("❌ Reject with reason", callback_data=f"urej_reason:{user.tg_id}")]
        ])

        admin_text = (
            f"💰 <b>নতুন বিজ্ঞাপনের পেমেন্ট ভেরিফিকেশন!</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"👤 <b>আবেদনকারী আইডি:</b> <code>{user.tg_id}</code>\n"
            f"📌 <b>টাস্কের নাম:</b> {title}\n"
            f"📝 <b>নিয়মাবলী:</b> {instructions}\n"
            f"💵 <b>পেমেন্ট মেথড:</b> {method}\n"
            f"🔑 <b>Transaction ID (TxID):</b> <code>{tx_id}</code>\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"📊 <b>টাকা ও লিমিটের হিসাব:</b>\n"
            f"🔹 প্রতি কাজের রেট: {reward:.2f}৳\n"
            f"🔹 মোট কর্মী লিমিট: {limit} জন\n"
            f"💵 <b>মোট প্রদেয় বিল: {total_cost:.2f}৳</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"⚠️ ট্রানজেকশন আইডিটি মিলিয়ে পেমেন্ট নিশ্চিত হলে তবেই নিচের কনফার্ম বাটনটিতে ক্লিক করুন।"
        )

        target_chat = ADMIN_ID
        await context.bot.send_message(chat_id=target_chat, text=admin_text, reply_markup=keyboard, parse_mode='HTML')

        await update.message.reply_text(
            "✅ <b>আপনার ট্রানজেকশন আইডি এবং টাস্কের বিবরণ সফলভাবে জমা নেওয়া হয়েছে!</b>\n"
            "অ্যাডমিন খুব দ্রুত আপনার পেমেন্টটি চেক করে কাজটি লাইভ করে দেবেন। দয়া করে অপেক্ষা করুন।",
            parse_mode='HTML'
        )
        return ConversationHandler.END

# ------------------- অ্যাডমিন টাস্ক তৈরি -------------------
async def start_new_task(update: Update, context: CallbackContext):
    if not is_admin(update.effective_user.id):
        return ConversationHandler.END
    await update.message.reply_text("📝 টাস্কের একটি সুন্দর নাম দিন:")
    return TITLE

async def get_title(update: Update, context: CallbackContext):
    context.user_data['t_title'] = update.message.text
    await update.message.reply_text("💰 এই কাজের জন্য কত টাকা পুরষ্কার দিতে চান? (শুধু সংখ্যা দিন, যেমন: ৫.০০)")
    return REWARD

async def get_reward(update: Update, context: CallbackContext):
    try:
        context.user_data['t_reward'] = float(update.message.text)
        await update.message.reply_text("📊 কতজন ইউজার এই কাজটি করতে পারবে? (লিমিট দিন, যেমন: ১০০)")
        return LIMIT
    except:
        await update.message.reply_text("⚠️ ভুল ইনপুট! দয়া করে শুধু সংখ্যা লিখুন।")
        return REWARD

async def get_limit(update: Update, context: CallbackContext):
    try:
        context.user_data['t_limit'] = int(update.message.text)
        await update.message.reply_text("📜 কাজের নিয়মাবলী বিস্তারিত লিখুন (লিংক বা বোল্ড টেক্সট ব্যবহার করতে পারেন):")
        return INSTR
    except:
        await update.message.reply_text("⚠️ ভুল ইনপুট! দয়া করে পূর্ণসংখ্যা লিখুন।")
        return LIMIT

async def get_instr(update: Update, context: CallbackContext):
    if not is_any_admin(update.effective_user.id):
        return ConversationHandler.END
    async with get_async_db() as db:
        task = Task(
            title=context.user_data['t_title'],
            reward=context.user_data['t_reward'],
            limit=context.user_data['t_limit'],
            instructions=update.message.text_html,
            active=True
        )
        db.add(task)
        await db.commit()
        await db.refresh(task)
        await broadcast_new_task(context, task.id, task.title, task.reward)
        await update.message.reply_text(f"✅ <b>টাস্ক তৈরি সফল!</b>\n🆔 টাস্ক আইডি: <code>{task.id}</code>\n📌 নাম: {task.title}\n💰 পুরষ্কার: {task.reward}৳", parse_mode='HTML')
    return ConversationHandler.END

# ------------------- প্রুফ সাবমিশন -------------------
async def start_sub(update: Update, context: CallbackContext):
    query = update.callback_query
    await query.answer()
    context.user_data['task_id'] = query.data.split(":")[1]
    context.user_data['task_msg_chat_id'] = query.message.chat_id
    context.user_data['task_msg_id'] = query.message.message_id
    await query.message.reply_text("📸 কাজের একটি ক্লিয়ার স্ক্রিনশট বা টেক্সট প্রুফ পাঠান:")
    return PROOF

async def save_proof(update: Update, context: CallbackContext):
    async with get_async_db() as db:
        user = await get_user(db, update.effective_user)
        tid = context.user_data.get('task_id')
        if not tid:
            await update.message.reply_text("❌ টাস্ক আইডি খুঁজে পাওয়া যায়নি। আবার /tasks দিয়ে চেষ্টা করুন।")
            return ConversationHandler.END

        result = await db.execute(select(Submission).where(Submission.user_id == user.id, Submission.task_id == tid, Submission.status == "pending"))
        existing = result.scalar_one_or_none()
        if existing:
            await update.message.reply_text("⚠️ আপনি ইতিমধ্যে এই টাস্কে একটি সাবমিশন দিয়েছেন যা এখনও যাচাই-বাছাই করছে। দয়া করে অপেক্ষা করুন।")
            return ConversationHandler.END

        task_result = await db.execute(select(Task).where(Task.id == tid))
        task = task_result.scalar_one_or_none()
        if not task:
            await update.message.reply_text("❌ টাস্কটি আর উপলব্ধ নেই।")
            return ConversationHandler.END

        backup_msg_id = None
        user_caption = update.message.caption or ""
        photo_file_id = None
        proof_data = None

        if update.message.photo:
            photo_file_id = update.message.photo[-1].file_id
            if user_caption.strip():
                proof_data = f"photo:{photo_file_id}\nCaption: {user_caption}"
            else:
                proof_data = f"photo:{photo_file_id}"
            
            if BACKUP_CHAT:
                try:
                    b_caption = f"📦 Proof Backup\n👤 User TG ID: {user.tg_id}\n📌 Task ID: {task.id}\n📅 Time: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S')}"
                    if user_caption:
                        if len(user_caption) > 900:
                            user_caption = user_caption[:900] + "..."
                        b_caption += f"\n💬 User Message: {user_caption}"
                    backup_msg = await context.bot.send_photo(chat_id=BACKUP_CHAT, photo=photo_file_id, caption=b_caption[:1024])
                    backup_msg_id = backup_msg.message_id
                except Exception as b_err:
                    print(f"Backup error: {b_err}")
        else:
            proof_data = update.message.text

        sub = Submission(
            user_id=user.id, task_id=tid, proof=proof_data,
            photo_file_id=photo_file_id, backup_message_id=backup_msg_id,
            status="pending"
        )
        db.add(sub)
        await db.commit()
        await db.refresh(sub)

        await add_log(db, user.tg_id, "task_submit", amount=0, balance_after=user.balance)
        await db.commit()

        btn = InlineKeyboardMarkup([
            [InlineKeyboardButton("✅ Approve", callback_data=f"sapp:{sub.id}"),
             InlineKeyboardButton("❌ Reject with reason", callback_data=f"srej_reason:{sub.id}")]
        ])

        task_info = f"📌 <b>টাস্ক:</b> {task.title}\n📝 <b>কাজের নিয়ম ছিল:</b>\n{task.instructions}"
        caption = f"📩 <b>নতুন কাজ জমা এসেছে!</b>\n━━━━━━━━━━━━━━━━━━\n👤 <b>কর্মী ইউজার ID:</b> <code>{user.tg_id}</code>\n{task_info}\n━━━━━━━━━━━━━━━━━━"
        if update.message.photo and user_caption:
            caption += f"\n💬 <b>ইউজারের প্রুফ মেসেজ:</b>\n<code>{user_caption}</code>\n━━━━━━━━━━━━━━━━━━"

        for target_admin_chat in SUB_ADMIN_LIST:
            if target_admin_chat == ADMIN_ID:
                continue
            try:
                if photo_file_id:
                    await context.bot.send_photo(chat_id=target_admin_chat, photo=photo_file_id, caption=caption, reply_markup=btn, parse_mode='HTML')
                else:
                    await context.bot.send_message(chat_id=target_admin_chat, text=f"{caption}\n📄 <b>ইউজারের প্রুফ:</b>\n<code>{proof_data}</code>", reply_markup=btn, parse_mode='HTML')
            except Exception as admin_err:
                print(f"Failed sending to sub-admin ID {target_admin_chat}: {admin_err}")

        creator_id = getattr(task, 'creator_tg_id', None)
        if creator_id:
            try:
                owner_caption = f"📢 <b>আপনার দেওয়া টাস্কে একজন ইউজার কাজ জমা দিয়েছে!</b>\n━━━━━━━━━━━━━━━━━━\n{caption}"
                if photo_file_id:
                    owner_msg = await context.bot.send_photo(chat_id=creator_id, photo=photo_file_id, caption=owner_caption, reply_markup=btn, parse_mode='HTML')
                else:
                    owner_msg = await context.bot.send_message(chat_id=creator_id, text=f"{owner_caption}\n📄 <b>ইউজারের প্রুফ:</b>\n<code>{proof_data}</code>", reply_markup=btn, parse_mode='HTML')
                sub.owner_message_id = owner_msg.message_id
                await db.commit()
            except Exception as owner_err:
                print(f"Failed sending to task owner: {owner_err}")

        try:
            chat_id = context.user_data.get('task_msg_chat_id')
            msg_id = context.user_data.get('task_msg_id')
            if chat_id and msg_id:
                await context.bot.edit_message_reply_markup(chat_id=chat_id, message_id=msg_id, reply_markup=None)
        except Exception as e:
            print(f"Failed to remove button from task message: {e}")
        finally:
            context.user_data.pop('task_msg_chat_id', None)
            context.user_data.pop('task_msg_id', None)

        await update.message.reply_text("✅ আপনার প্রুফটি যাচাইয়ের জন্য সফলভাবে পাঠানো হয়েছে।")
        return ConversationHandler.END

async def start_reject_with_reason(update: Update, context: CallbackContext):
    query = update.callback_query
    await query.answer()
    user_id = query.from_user.id
    sub_id = query.data.split(":")[1]
    
    async with get_async_db() as db:
        sub_result = await db.execute(select(Submission).where(Submission.id == sub_id))
        sub = sub_result.scalar_one_or_none()
        if not sub:
            await query.edit_message_text("সাবমিশন পাওয়া যায়নি।")
            return ConversationHandler.END
        task_result = await db.execute(select(Task).where(Task.id == sub.task_id))
        task = task_result.scalar_one_or_none()
        if not task:
            await query.edit_message_text("টাস্ক পাওয়া যায়নি।")
            return ConversationHandler.END
        if user_id != task.creator_tg_id and not is_any_admin(user_id):
            await query.answer("❌ আপনার অনুমতি নেই! শুধু টাস্ক ক্রিয়েটর বা অ্যাডমিনরা রিজেক্ট করতে পারেন।", show_alert=True)
            return ConversationHandler.END
    
    context.user_data['reject_sub_id'] = sub_id
    await query.message.reply_text("❌ রিজেক্ট করার কারণ লিখে পাঠান:")
    return REJECT_REASON

async def process_reject_reason(update: Update, context: CallbackContext):
    reason = update.message.text
    sub_id = context.user_data.get('reject_sub_id')
    approver_name = update.effective_user.first_name
    async with get_async_db() as db:
        sub_result = await db.execute(select(Submission).where(Submission.id == int(sub_id)))
        sub = sub_result.scalar_one_or_none()
        if sub and sub.status == "pending":
            sub.status = "rejected"
            sub.reject_reason = reason
            sub.action_by_admin_name = approver_name
            user_result = await db.execute(select(User).where(User.id == sub.user_id))
            user = user_result.scalar_one_or_none()
            await db.commit()
            await add_log(db, user.tg_id, "task_rejected", reason=reason)
            await db.commit()
            await context.bot.send_message(chat_id=user.tg_id, text=f"❌ আপনার কাজ (টাস্ক নং: {sub.task_id}) রিজেক্ট করা হয়েছে।\n⚠️ কারণ: {reason}\n\nআপনি চাইলে সঠিক প্রুফ দিয়ে আবার সাবমিট করতে পারেন।")
            await update.message.reply_text(f"✅ ইউজারকে রিজেক্টের কারণ জানানো হয়েছে এবং ডেটাবেজে সংরক্ষণ করা হয়েছে।")
            try:
                if update.message.chat.type in ['channel', 'group', 'supergroup']:
                    await update.message.edit_reply_markup(reply_markup=None)
            except Exception as edit_err:
                print(f"Could not edit message in channel: {edit_err}")
        else:
            await update.message.reply_text("⚠️ এই সাবমিশনটি আর পেন্ডিং নেই।")
    return ConversationHandler.END

# ------------------- টাস্ক এপ্লাই রিজেক্ট -------------------
async def start_apply_reject(update: Update, context: CallbackContext):
    query = update.callback_query
    await query.answer()
    data_parts = query.data.split(":")
    if len(data_parts) != 2:
        await query.edit_message_text("ত্রুটি! সঠিক কলব্যাক পাওয়া যায়নি।")
        return ConversationHandler.END
    target_tg_id = int(data_parts[1])
    context.user_data['reject_apply_tg_id'] = target_tg_id
    context.user_data['reject_apply_chat_id'] = query.message.chat_id
    context.user_data['reject_apply_msg_id'] = query.message.message_id
    await query.edit_message_text("❌ **রিজেক্ট করার কারণ লিখুন** (টেক্সট):", parse_mode='Markdown')
    return APPLY_REJECT_REASON

async def process_apply_reject(update: Update, context: CallbackContext):
    reason = update.message.text
    target_tg_id = context.user_data.get('reject_apply_tg_id')
    if not target_tg_id:
        await update.message.reply_text("ত্রুটি! আবার চেষ্টা করুন।")
        return ConversationHandler.END

    async with get_async_db() as db:
        result = await db.execute(select(PendingTask).where(PendingTask.tg_id == target_tg_id))
        pendings = result.scalars().all()
        if not pendings:
            await update.message.reply_text("⚠️ এই ইউজারের কোনো পেন্ডিং টাস্ক নেই।")
            return ConversationHandler.END
        
        total_tasks = len(pendings)
        for p in pendings:
            await db.delete(p)
        await db.commit()
        
        try:
            await context.bot.send_message(chat_id=target_tg_id, text=(
                f"❌ **আপনার টাস্ক আবেদনটি রিজেক্ট করা হয়েছে।**\n"
                f"━━━━━━━━━━━━━━━━━━━━\n"
                f"📝 **কারণ:** {reason}\n\n"
                f"আপনি সঠিক তথ্য দিয়ে আবার `/applytask` কমান্ড ব্যবহার করে আবেদন করতে পারেন।"
            ), parse_mode='Markdown')
        except Exception as e:
            print(f"রিজেক্ট মেসেজ পাঠাতে ব্যর্থ: {e}")
        
        try:
            chat_id = context.user_data.get('reject_apply_chat_id')
            msg_id = context.user_data.get('reject_apply_msg_id')
            if chat_id and msg_id:
                await context.bot.edit_message_text(chat_id=chat_id, message_id=msg_id, text=(
                    f"❌ **টাস্ক আবেদন রিজেক্ট করা হয়েছে**\n"
                    f"━━━━━━━━━━━━━━━━━━━━\n"
                    f"👤 ইউজার আইডি: `{target_tg_id}`\n"
                    f"📝 কারণ: {reason}\n"
                    f"🕒 সময়: {datetime.now(pytz.timezone('Asia/Dhaka')).strftime('%Y-%m-%d %H:%M:%S')}"
                ), parse_mode='Markdown')
        except Exception as e:
            print(f"অ্যাডমিন মেসেজ আপডেট করতে ব্যর্থ: {e}")
        
        await update.message.reply_text(f"✅ ইউজার `{target_tg_id}` এর {total_tasks} টি পেন্ডিং টাস্ক রিজেক্ট ও ডিলিট করা হয়েছে। কারণ: {reason}", parse_mode='Markdown')
    
    return ConversationHandler.END

# ------------------- টাস্ক এডিট ও ডিলিট -------------------
async def edittask_start(update: Update, context: CallbackContext):
    if update.effective_user.id != ADMIN_ID:                                                                                                                                       
        return ConversationHandler.END
        
    if len(context.args) != 1:                                                                                                                                                           
        await update.message.reply_text("❌ ব্যবহার: <code>/edittask ID</code>", parse_mode='HTML')
        return ConversationHandler.END
        
    try:
        context.user_data['edit_tid'] = int(context.args[0])
        keyboard = [
            [InlineKeyboardButton("📌 নাম", callback_data="edit_title"), InlineKeyboardButton("💰 পুরষ্কার", callback_data="edit_reward")],                                                    
            [InlineKeyboardButton("📊 লিমিট", callback_data="edit_limit"), InlineKeyboardButton("📜 নিয়মাবলী", callback_data="edit_instr")]
        ]
        await update.message.reply_text(f"✅ আপনি আইডি <b>{context.user_data['edit_tid']}</b> এর কী পরিবর্তন করতে চান?", reply_markup=InlineKeyboardMarkup(keyboard), parse_mode='HTML')
        return EDIT_FIELD
    except:
        await update.message.reply_text("⚠️ সঠিক আইডি নম্বর দিন।")
        return ConversationHandler.END

async def get_edit_field(update: Update, context: CallbackContext):
    query = update.callback_query
    await query.answer()
    
    if query.from_user.id != ADMIN_ID:
        await query.answer("❌ অনুমতি নেই! এটি শুধু মেইন অ্যাডমিনের জন্য।", show_alert=True)
        return ConversationHandler.END
        
    field = query.data
    context.user_data['field_to_edit'] = field
    field_names = {"edit_title":"নতুন নাম", "edit_reward":"নতুন পুরষ্কার", "edit_limit":"নতুন লিমিট", "edit_instr":"নতুন নিয়মাবলী"}
    await query.edit_message_text(f"📝 আপনার {field_names[field]} দিন:", parse_mode='HTML')
    return EDIT_VALUE

async def save_edited_task(update: Update, context: CallbackContext):
    if update.effective_user.id != ADMIN_ID:                                                                                                                                       
        return ConversationHandler.END
        
    async with get_async_db() as db:                                                                                                                                                                 
        tid = context.user_data.get('edit_tid')
        field = context.user_data.get('field_to_edit')                                                                                                                                   
        new_val = update.message.text_html if field in ["edit_title","edit_instr"] else update.message.text
        
        result = await db.execute(select(Task).where(Task.id == tid))
        task = result.scalar_one_or_none()
        if not task:
            await update.message.reply_text("❌ টাস্ক পাওয়া যায়নি!")
            return ConversationHandler.END                                                                                                                                               
            
        try:
            if field == "edit_title":
                task.title = new_val                                                                                                                                                         
            elif field == "edit_reward":
                task.reward = float(new_val)
            elif field == "edit_limit":
                task.limit = int(new_val)
            elif field == "edit_instr":
                task.instructions = new_val
                
            await db.commit()
            await update.message.reply_text(f"✅ টাস্ক <b>{tid}</b> আপডেট হয়েছে!", parse_mode='HTML')
        except Exception as e:
            await update.message.reply_text(f"❌ এরর: {e}")
            await db.rollback()
            
    return ConversationHandler.END

async def deltask_cmd(update: Update, context: CallbackContext):
    if update.effective_user.id != ADMIN_ID:
        await update.message.reply_text("❌ ডিলিট করার অনুমতি শুধু মেইন অ্যাডমিনের।")
        return
        
    if not context.args:
        await update.message.reply_text("ব্যবহার: <code>/deltask আইডি</code>", parse_mode='HTML')
        return
        
    try:
        tid = int(context.args[0])
        async with get_async_db() as db:
            result = await db.execute(select(Task).where(Task.id == tid))
            task = result.scalar_one_or_none()
            if task:
                await db.delete(task)
                await db.commit()
                await update.message.reply_text(f"✅ টাস্ক আইডি {tid} ডিলিট করা হয়েছে।")
            else:
                await update.message.reply_text("❌ টাস্ক নেই।")
    except Exception as e:
        await update.message.reply_text(f"⚠️ সঠিক আইডি নম্বর দিন। এরর: {e}")

# ------------------- অ্যাডমনি / কাটমানি -------------------
async def addmoney_cmd(update: Update, context: CallbackContext):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("❌ আপনার অনুমতি নেই।")
        return
    if len(context.args) < 3:
        await update.message.reply_text("ব্যবহার: <code>/addmoney ইউজার_আইডি পরিমাণ কারণ</code>", parse_mode='HTML')
        return
    try:
        target = int(context.args[0])
        amount = float(context.args[1])
        reason = " ".join(context.args[2:])
    except:
        await update.message.reply_text("❌ সঠিক তথ্য দিন।")
        return
    async with get_async_db() as db:
        result = await db.execute(select(User).where(User.tg_id == target))
        user = result.scalar_one_or_none()
        if not user:
            await update.message.reply_text("❌ ইউজার নেই।")
            return
        user.balance += amount
        await db.commit()
        await add_log(db, target, "addmoney", amount, reason, user.balance)
        await db.commit()
        await update.message.reply_text(f"✅ ইউজার <code>{target}</code> এর ব্যালেন্সে {amount}৳ যোগ (কারণ: {reason})। নতুন ব্যালেন্স: {user.balance}৳", parse_mode='HTML')
        await context.bot.send_message(target, f"🎉 আপনার অ্যাকাউন্টে {amount}৳ বোনাস যোগ করা হয়েছে।\nকারণ: {reason}\nবর্তমান ব্যালেন্স: {user.balance}৳")

async def cutmoney_cmd(update: Update, context: CallbackContext):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("❌ আপনার অনুমতি নেই।")
        return
    if len(context.args) < 3:
        await update.message.reply_text("ব্যবহার: <code>/cutmoney ইউজার_আইডি পরিমাণ কারণ</code>", parse_mode='HTML')
        return
    try:
        target = int(context.args[0])
        amount = float(context.args[1])
        reason = " ".join(context.args[2:])
    except:
        await update.message.reply_text("❌ সঠিক তথ্য দিন।")
        return
    async with get_async_db() as db:
        result = await db.execute(select(User).where(User.tg_id == target))
        user = result.scalar_one_or_none()
        if not user:
            await update.message.reply_text("❌ ইউজার নেই।")
            return
        if user.balance < amount:
            await update.message.reply_text(f"❌ ব্যালেন্স অপর্যাপ্ত। বর্তমান ব্যালেন্স: {user.balance}৳")
            return
        user.balance -= amount
        await db.commit()
        await add_log(db, target, "cutmoney", amount, reason, user.balance)
        await db.commit()
        await update.message.reply_text(f"✅ ইউজার <code>{target}</code> এর ব্যালেন্স থেকে {amount}৳ কাটা হয়েছে (কারণ: {reason})। নতুন ব্যালেন্স: {user.balance}৳", parse_mode='HTML')
        await context.bot.send_message(target, f"⚠️ আপনার অ্যাকাউন্ট থেকে {amount}৳ কেটে নেওয়া হয়েছে।\nকারণ: {reason}\nবর্তমান ব্যালেন্স: {user.balance}৳")

# ------------------- এক্সেল এক্সপোর্ট -------------------
def utc_to_bd(utc_dt):
    if utc_dt is None:
        return ""
    bd_tz = pytz.timezone('Asia/Dhaka')
    if utc_dt.tzinfo is not None:
        return utc_dt.astimezone(bd_tz).strftime('%Y-%m-%d %H:%M:%S')
    return utc_dt.replace(tzinfo=timezone.utc).astimezone(bd_tz).strftime('%Y-%m-%d %H:%M:%S')

async def export_excel_cmd(update: Update, context: CallbackContext):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("❌ এই কমান্ড ব্যবহারের অনুমতি শুধু অ্যাডমিনদের আছে।")
        return

    target_user_id = None
    is_filtered = False
    
    if context.args and len(context.args) >= 1:
        arg = context.args[0].strip()
        if arg.lower() != "all":
            try:
                target_user_id = int(arg)
                is_filtered = True
            except ValueError:
                await update.message.reply_text("❌ ভুল ফরম্যাট! দয়া করে এভাবে লিখুন:\n`/export all` (সবার জন্য)\n`/export User_ID` (নির্দিষ্ট ইউজারের জন্য)", parse_mode='Markdown')
                return

    if is_filtered:
        await update.message.reply_text(f"⏳ ইউজার আইডি `{target_user_id}` এর সুনির্দিষ্ট ডাটা ফিল্টার করে এক্সেল ফাইল তৈরি করা হচ্ছে...", parse_mode='Markdown')
    else:
        await update.message.reply_text("⏳ ডাটাবেজ থেকে সকল ডাটা সংগ্রহ করে ৯টি মেগা-শিটের এক্সেল ফাইল তৈরি করা হচ্ছে...")

    wb = Workbook()
    
    ws_users = wb.active
    ws_users.title = "Users Data"
    ws_tasks = wb.create_sheet(title="Tasks Report")
    ws_subs = wb.create_sheet(title="Submissions")
    ws_pending = wb.create_sheet(title="Pending Tasks")
    ws_withdraws = wb.create_sheet(title="Withdraw Requests")
    ws_tx = wb.create_sheet(title="Transaction Logs")
    ws_contact = wb.create_sheet(title="Contact Messages")
    ws_sms = wb.create_sheet(title="Admin SMS Logs")
    ws_earn = wb.create_sheet(title="Platform Earnings")

    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Segoe UI", size=10)
    total_font = Font(name="Segoe UI", size=11, bold=True, color="000000")
    
    color_map = {
        ws_users: "1F77B4", ws_tasks: "2CA02C", ws_subs: "FF7F0E", ws_pending: "BCBD22",
        ws_withdraws: "D62728", ws_tx: "7F7F7F", ws_contact: "17BECF", ws_sms: "6F42C1",
        ws_earn: "F39C12"
    }
    
    thin_border = Border(left=Side(style='thin', color='DDDDDD'), right=Side(style='thin', color='DDDDDD'), top=Side(style='thin', color='DDDDDD'), bottom=Side(style='thin', color='DDDDDD'))
    total_border = Border(left=Side(style='thin', color='DDDDDD'), right=Side(style='thin', color='DDDDDD'), top=Side(style='thin', color='DDDDDD'), bottom=Side(style='double', color='000000'))
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)

    def clean(val):
        if val is None or str(val).strip().upper() in ["N/A", "NONE", "NULL", ""]:
            return ""
        return val

    async with get_async_db() as db:
        # শিট ১: ইউজার ডাটা
        headers1 = ["User ID", "Telegram ID", "Username", "Mobile", "Balance (BDT)", "Daily Bonus Claimed", "Last Claim Time", "Referred By", "Join Date"]
        ws_users.append(headers1)
        
        user_query = select(User)
        if is_filtered:
            user_query = user_query.where(User.tg_id == target_user_id)
        result = await db.execute(user_query)
        users = result.scalars().all()
        for user in users:
            last_claim = user.last_bonus_claim.strftime('%Y-%m-%d %H:%M') if user.last_bonus_claim else ""
            join_d = user.join_date.strftime('%Y-%m-%d %H:%M') if user.join_date else ""
            ws_users.append([
                clean(user.id), clean(user.tg_id), clean(user.username), clean(user.mobile), clean(user.balance),
                clean(user.daily_bonus_count), clean(last_claim), clean(user.referred_by), clean(join_d)
            ])
        if ws_users.max_row > 1:
            last_row = ws_users.max_row
            ws_users.append(["Grand Total", "", "", "", f"=SUM(E2:E{last_row})", f"=SUM(F2:F{last_row})"])

        # শিট ২: টাস্ক রিপোর্ট
        headers2 = [
            "Task ID", "Task Creator ID", "Title", "Instructions", "Reward", "Limit", "Completed Count", 
            "Total Cost", "Paid Amount", "Remaining Balance", "Remaining Limit", 
            "Active Status", "Payment Method", "Payment Details", "Approved By (Admin ID)", "Admin Name", "Approved At", "Created At"
        ]
        ws_tasks.append(headers2)
        
        task_query = select(Task)
        if is_filtered:
            task_query = task_query.where(Task.creator_tg_id == target_user_id)
        result = await db.execute(task_query)
        tasks = result.scalars().all()
        for idx, task in enumerate(tasks, start=2):
            approved_t = task.approved_at.strftime('%Y-%m-%d %H:%M') if task.approved_at else ""
            created_t = task.created_at.strftime('%Y-%m-%d %H:%M') if task.created_at else ""
            
            formula_total_cost = f"=E{idx}*F{idx}"
            formula_paid_amount = f"=E{idx}*G{idx}"
            formula_rem_balance = f"=H{idx}-I{idx}"
            formula_rem_limit = f"=F{idx}-G{idx}"
            
            ws_tasks.append([
                clean(task.id), clean(task.creator_tg_id), clean(task.title), clean(task.instructions), clean(task.reward), clean(task.limit), clean(task.completed_count),
                formula_total_cost, formula_paid_amount, formula_rem_balance, formula_rem_limit,
                "Active" if task.active else "Inactive", clean(task.payment_method), clean(task.payment_details),
                clean(task.approved_by_admin_id), clean(task.approved_by_admin_name), clean(approved_t), clean(created_t)
            ])
        if ws_tasks.max_row > 1:
            last_row = ws_tasks.max_row
            ws_tasks.append([
                "Grand Total", "", "", "", f"=SUM(E2:E{last_row})", f"=SUM(F2:F{last_row})", f"=SUM(G2:G{last_row})", 
                f"=SUM(H2:H{last_row})", f"=SUM(I2:I{last_row})", f"=SUM(J2:J{last_row})", f"=SUM(K2:K{last_row})"
            ])

        # শিট ৩: সাবমিশন
        headers3 = ["Submission ID", "User TG ID", "Task ID", "Proof Text / Info", "Photo File ID", "Status", "Action By Admin", "Reject Reason", "Backup Msg ID", "Owner Msg ID", "Submitted At"]
        ws_subs.append(headers3)
        
        sub_query = select(Submission)
        if is_filtered:
            sub_query = sub_query.where(Submission.user_id == target_user_id)
        result = await db.execute(sub_query)
        subs = result.scalars().all()
        for sub in subs:
            sub_at = sub.submitted_at.strftime('%Y-%m-%d %H:%M') if sub.submitted_at else ""
            ws_subs.append([
                clean(sub.id), clean(sub.user_id), clean(sub.task_id), clean(sub.proof), clean(sub.photo_file_id),
                clean(sub.status).upper(), clean(sub.action_by_admin_name), clean(sub.reject_reason),
                clean(sub.backup_message_id), clean(sub.owner_message_id), clean(sub_at)
            ])

        # শিট ৪: পেন্ডিং টাস্ক
        headers4 = ["Pending ID", "Telegram ID", "Title", "Reward", "Limit", "Total Budget", "Method (Number)", "Transaction ID", "Created At"]
        ws_pending.append(headers4)
        
        pt_query = select(PendingTask)
        if is_filtered:
            pt_query = pt_query.where(PendingTask.tg_id == target_user_id)
        result = await db.execute(pt_query)
        pendings = result.scalars().all()
        for idx, pt in enumerate(pendings, start=2):
            pt_created = pt.created_at.strftime('%Y-%m-%d %H:%M') if pt.created_at else ""
            ws_pending.append([
                clean(pt.id), clean(pt.tg_id), clean(pt.title), clean(pt.reward), clean(pt.limit),
                f"=D{idx}*E{idx}", clean(pt.method), clean(pt.payment_details), clean(pt_created)
            ])
        if ws_pending.max_row > 1:
            last_row = ws_pending.max_row
            ws_pending.append(["Grand Total", "", "", f"=SUM(D2:D{last_row})", f"=SUM(E2:E{last_row})", f"=SUM(F2:F{last_row})"])

        # শিট ৫: উইথড্র রিকোয়েস্ট
        headers5 = ["Withdraw ID", "Telegram ID", "Amount", "Method", "Status", "Confirmed By Admin", "Confirmed At", "Requested At"]
        ws_withdraws.append(headers5)
        
        w_query = select(WithdrawRequest)
        if is_filtered:
            w_query = w_query.where(WithdrawRequest.tg_id == target_user_id)
        result = await db.execute(w_query)
        withdraws = result.scalars().all()
        for w in withdraws:
            conf_at = w.confirmed_at.strftime('%Y-%m-%d %H:%M') if w.confirmed_at else ""
            req_at = w.requested_at.strftime('%Y-%m-%d %H:%M') if w.requested_at else ""
            ws_withdraws.append([
                clean(w.id), clean(w.tg_id), clean(w.amount), clean(w.method).upper(), clean(w.status).upper(),
                clean(w.confirmed_by_admin_name), clean(conf_at), clean(req_at)
            ])
        if ws_withdraws.max_row > 1:
            last_row = ws_withdraws.max_row
            ws_withdraws.append(["Grand Total", "", f"=SUM(C2:C{last_row})"])

        # শিট ৬: ট্রানজেকশন লগ
        headers6 = ["Log ID", "User ID", "Telegram ID", "Action Type", "Amount", "Reason", "Balance After", "Timestamp"]
        ws_tx.append(headers6)
        
        tx_query = select(TransactionLog)
        if is_filtered:
            tx_query = tx_query.where(TransactionLog.tg_id == target_user_id)
        result = await db.execute(tx_query)
        logs = result.scalars().all()
        for log in logs:
            tx_time = log.timestamp.strftime('%Y-%m-%d %H:%M') if log.timestamp else ""
            ws_tx.append([
                clean(log.id), clean(log.user_id), clean(log.tg_id), clean(log.action_type).upper(),
                clean(log.amount), clean(log.reason), clean(log.balance_after), clean(tx_time)
            ])
        if ws_tx.max_row > 1:
            last_row = ws_tx.max_row
            ws_tx.append(["Grand Total", "", "", "", f"=SUM(E2:E{last_row})"])

        # শিট ৭: কন্টাক্ট মেসেজ
        headers7 = ["Msg ID", "Telegram ID", "Username", "Mobile", "Message Text", "Photo File ID", "Media Group ID", "Status", "Admin Response", "Forwarded At", "Created At"]
        ws_contact.append(headers7)
        
        msg_query = select(ContactMessage)
        if is_filtered:
            msg_query = msg_query.where(ContactMessage.tg_id == target_user_id)
        result = await db.execute(msg_query)
        msgs = result.scalars().all()
        for msg in msgs:
            fwd_at = msg.forwarded_at.strftime('%Y-%m-%d %H:%M') if msg.forwarded_at else ""
            msg_created = msg.created_at.strftime('%Y-%m-%d %H:%M') if msg.created_at else ""
            ws_contact.append([
                clean(msg.id), clean(msg.tg_id), clean(msg.username), clean(msg.mobile), clean(msg.message_text),
                clean(msg.photo_file_id), clean(msg.media_group_id), clean(msg.status).upper(), clean(msg.admin_response),
                clean(fwd_at), clean(msg_created)
            ])

        # শিট ৮: অ্যাডমিন এসএমএস লগ
        headers8 = ["SL No", "Admin TG ID", "Target User ID", "Content Type", "Message / File ID", "Caption Used", "Sent At (UTC)"]
        ws_sms.append(headers8)
        
        sms_query = select(AdminSMSLog)
        if is_filtered:
            sms_query = sms_query.where(AdminSMSLog.target_user_id == target_user_id)
        result = await db.execute(sms_query.order_by(AdminSMSLog.id.desc()))
        sms_logs = result.scalars().all()
        for idx, log in enumerate(sms_logs, 1):
            sms_time = log.sent_at.strftime('%Y-%m-%d %H:%M:%S') if log.sent_at else ""
            ws_sms.append([
                idx, clean(log.admin_id), clean(log.target_user_id), clean(log.content_type), 
                clean(log.file_id_or_text), clean(log.caption), clean(sms_time)
            ])

        # শিট ৯: প্ল্যাটফর্ম আর্নিংস
        headers_earn = ["ID", "Source", "Amount (BDT)", "Reference ID", "Created At (BD Time)"]
        ws_earn.append(headers_earn)
        
        earn_query = select(PlatformEarnings)
        if is_filtered:
            task_ids = [t.id for t in tasks]
            withdraw_ids = [w.id for w in withdraws]
            earn_query = earn_query.where(
                ((PlatformEarnings.source == 'commission') & (PlatformEarnings.reference_id.in_(task_ids))) |
                ((PlatformEarnings.source == 'withdraw_fee') & (PlatformEarnings.reference_id.in_(withdraw_ids)))
            )
        result = await db.execute(earn_query.order_by(PlatformEarnings.id.desc()))
        earns = result.scalars().all()
        for earn in earns:
            timestamp_value = getattr(earn, 'timestamp', None) or getattr(earn, 'created_at', None)
            created_bd = utc_to_bd(timestamp_value) if timestamp_value else ""
            ws_earn.append([
                earn.id,
                earn.source,
                earn.amount,
                earn.reference_id,
                created_bd
            ])
        if ws_earn.max_row > 1:
            last_row = ws_earn.max_row
            ws_earn.append(["Grand Total", "", f"=SUM(C2:C{last_row})", "", ""])

        # স্টাইলিং
        for sheet, color in color_map.items():
            sheet.views.sheetView[0].showGridLines = True
            fill_style = PatternFill(start_color=color, end_color=color, fill_type="solid")
            for cell in sheet[1]:
                cell.font = header_font
                cell.fill = fill_style
                cell.alignment = center_align
                cell.border = thin_border
            max_r = sheet.max_row
            for row_idx in range(2, max_r + 1):
                row_cells = sheet[row_idx]
                is_total_row = (row_cells[0].value == "Grand Total")
                for cell in row_cells:
                    if is_total_row:
                        cell.font = total_font
                        cell.border = total_border
                        if cell.value is None or cell.value == "":
                            cell.value = "-"
                    else:
                        cell.font = data_font
                        cell.border = thin_border
                    if cell.column in [3, 4, 14] or (isinstance(cell.value, str) and cell.value.startswith('=')):
                        cell.alignment = left_align
                    else:
                        cell.alignment = center_align

        for sheet in wb.worksheets:
            for col in sheet.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    if cell.value:
                        val_str = str(cell.value)
                        if val_str.startswith('='):
                            max_len = max(max_len, 15)
                        else:
                            max_len = max(max_len, len(val_str))
                sheet.column_dimensions[col_letter].width = max(max_len + 3, 12)

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    if is_filtered:
        filename = f"User_{target_user_id}_Report_{datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S')}.xlsx"
        caption_text = f"📊 **ইউজার `{target_user_id}` এর ফিল্টারড রিপোর্ট রেডি!**\n\n⚙️ প্ল্যাটফর্ম আর্নিংস শিট যুক্ত হয়েছে।"
    else:
        filename = f"Global_Full_Report_{datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S')}.xlsx"
        caption_text = "📊 **আপনার অল-ইন-ওয়ান এক্সেল গ্লোবাল রিপোর্ট রেডি!**\n\n⚙️ নতুন `Platform Earnings` শিট সহ ৯টি শিটের মেগা ফাইল।"

    await context.bot.send_document(chat_id=update.effective_chat.id, document=output, filename=filename, caption=caption_text, parse_mode='Markdown')

# ------------------- ব্রডকাস্ট -------------------
async def broadcast_new_task(context: CallbackContext, task_id, task_title, reward):
    async with get_async_db() as db:
        result = await db.execute(select(User))
        users = result.scalars().all()
        text = f"📢 <b>নতুন টাস্ক এলার্ট!</b>\n━━━━━━━━━━━━━━━━━━\n📝 <b>টাস্ক:</b> {task_title}\n💰 <b>রিওয়ার্ড:</b> {reward}৳\n━━━━━━━━━━━━━━━━━━\nসবার আগে কাজটি সম্পন্ন করতে নিচের বাটনে ক্লিক করুন অথবা /tasks কমান্ড দিন।"
        btn = InlineKeyboardMarkup([[InlineKeyboardButton("📋 টাস্ক লিস্ট দেখুন", callback_data="tasks_list")]])
        failed_count = 0
        for idx, u in enumerate(users):
            try:
                await context.bot.send_message(chat_id=u.tg_id, text=text, reply_markup=btn, parse_mode='HTML')
                if (idx + 1) % 20 == 0:
                    await asyncio.sleep(0.3)
            except Exception as e:
                failed_count += 1
                print(f"Broadcast failed to {u.tg_id}: {e}")
        print(f"Broadcast completed. Failed: {failed_count}")

async def notice_cmd(update: Update, context: CallbackContext):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("❌ শুধু মেইন অ্যাডমিন নোটিশ পাঠাতে পারেন।")
        return
    if len(context.args) == 0:
        await update.message.reply_text("ব্যবহার: <code>/notice আপনার বার্তা</code>", parse_mode='HTML')
        return
    msg_text = " ".join(context.args)
    async with get_async_db() as db:
        result = await db.execute(select(User))
        users = result.scalars().all()
        count = 0
        for u in users:
            try:
                await context.bot.send_message(chat_id=u.tg_id, text=f"📢 <b>অ্যাডমিন নোটিশ</b>\n{msg_text}", parse_mode='HTML')
                count += 1
            except:
                continue
        await update.message.reply_text(f"✅ নোটিশ {count} জন ইউজারের কাছে পাঠানো হয়েছে।")

# ------------------- sendsms -------------------
async def sendsms_start(update: Update, context: CallbackContext):
    if not is_any_admin(update.effective_user.id):
        await update.message.reply_text("❌ এই কমান্ড ব্যবহারের অনুমতি শুধু অ্যাডমিনদের আছে।")
        return ConversationHandler.END

    if context.args and len(context.args) >= 1:
        try:
            user_id = int(context.args[0])
            context.user_data['sendsms_target'] = user_id
            await update.message.reply_text(
                f"✅ লক্ষ্য ইউজার সেট: `{user_id}`\n"
                f"এখন আপনার বার্তা, ছবি বা ফাইল পাঠান (টেক্সট, ফটো/ডকুমেন্ট+ক্যাপশন)।\n"
                f"'বাতিল' লিখে প্রক্রিয়া বন্ধ করুন।", 
                parse_mode='HTML'
            )
            return SEND_MESSAGE_CONTENT
        except ValueError:
            await update.message.reply_text("❌ ইউজার আইডি অবশ্যই সংখ্যা হতে হবে। আবার চেষ্টা করুন:\n/sendsms ইউজার_আইডি")
            return ConversationHandler.END
    else:
        await update.message.reply_text("📨 <b>সন্দেশ প্রেরণ</b>\nযে ইউজারকে বার্তা বা ফাইল পাঠাতে চান, তার টেলিগ্রাম আইডি সংখ্যাটি লিখুন:", parse_mode='HTML')
        return SEND_USER_ID

async def sendsms_get_user_id(update: Update, context: CallbackContext):
    try:
        user_id = int(update.message.text.strip())
    except ValueError:
        await update.message.reply_text("❌ ভুল ইনপুট! দয়া করে একটি সংখ্যা (ইউজার আইডি) দিন।")
        return SEND_USER_ID

    async with get_async_db() as db:
        result = await db.execute(select(User).where(User.tg_id == user_id))
        user = result.scalar_one_or_none()
        if not user:
            await update.message.reply_text("⚠️ এই আইডির কোনো ইউজার ডাটাবেসে নেই। তবুও বার্তা বা ফাইল পাঠাতে চাইলে 'হ্যাঁ' লিখুন, অন্যথা 'না' লিখুন।")
            context.user_data['sendsms_target'] = user_id
            context.user_data['sendsms_force'] = True
            return SEND_MESSAGE_CONTENT
        else:
            context.user_data['sendsms_target'] = user_id
            context.user_data['sendsms_force'] = False
            await update.message.reply_text(f"✅ ইউজার পাওয়া গেছে (আইডি: {user_id})। এখন আপনার বার্তা, ছবি বা ফাইল পাঠান:\n(টেক্সট, ফটো/ডকুমেন্ট+ক্যাপশন)\n'বাতিল' লিখে বন্ধ করুন।")
            return SEND_MESSAGE_CONTENT

async def sendsms_send_message(update: Update, context: CallbackContext):
    target_id = context.user_data.get('sendsms_target')
    if not target_id:
        await update.message.reply_text("❌ লক্ষ্য ইউজার আইডি পাওয়া যায়নি। আবার /sendsms দিয়ে শুরু করুন।")
        return ConversationHandler.END

    caption = update.message.caption if update.message.caption else ""
    text = update.message.text if update.message.text else ""
    admin_id = update.effective_user.id

    content_type = ""
    file_id_or_text = ""

    try:
        if update.message.document:
            doc_id = update.message.document.file_id
            await context.bot.send_document(chat_id=target_id, document=doc_id, caption=caption, parse_mode='HTML')
            await update.message.reply_text(f"✅ ফাইল (এবং ক্যাপশন) সফলভাবে ইউজার {target_id}-এ পাঠানো হয়েছে।")
            content_type = "DOCUMENT"
            file_id_or_text = doc_id
        elif update.message.photo:
            photo = update.message.photo[-1].file_id
            await context.bot.send_photo(chat_id=target_id, photo=photo, caption=caption, parse_mode='HTML')
            await update.message.reply_text(f"✅ ছবি (এবং ক্যাপশন) সফলভাবে ইউজার {target_id}-এ পাঠানো হয়েছে।")
            content_type = "PHOTO"
            file_id_or_text = photo
        elif text:
            await context.bot.send_message(chat_id=target_id, text=text, parse_mode='HTML')
            await update.message.reply_text(f"✅ টেক্সট বার্তা সফলভাবে ইউজার {target_id}-এ পাঠানো হয়েছে।")
            content_type = "TEXT"
            file_id_or_text = text
        else:
            await update.message.reply_text("❌ কিছুই পাঠানো হয়নি। দয়া করে টেক্সট, ছবি অথবা কোনো ফাইল দিন।")
            return SEND_MESSAGE_CONTENT

        async with get_async_db() as db:
            sms_log = AdminSMSLog(
                admin_id=admin_id,
                target_user_id=target_id,
                content_type=content_type,
                file_id_or_text=file_id_or_text,
                caption=caption
            )
            db.add(sms_log)
            await db.commit()

        print(f"[sendsms] Admin {admin_id} sent {content_type} to {target_id} & saved to db")
        context.user_data.pop('sendsms_target', None)
        context.user_data.pop('sendsms_force', None)
        return ConversationHandler.END
        
    except Exception as e:
        await update.message.reply_text(f"❌ ব্যর্থ: {e}")
        return ConversationHandler.END

# ------------------- অ্যাডমিন প্যানেল -------------------
async def admin_panel(update: Update, context: CallbackContext):
    user_id = update.effective_user.id
    if not is_any_admin(user_id):
        return

    all_commands = {
        "newtask": "➕ <b>নতুন টাস্ক তৈরি:</b> <code>/newtask</code>",
        "edittask": "✏️ <b>টাস্ক এডিট:</b> <code>/edittask ID</code>",
        "tasks": "📋 <b>টাস্ক লিস্ট:</b> <code>/tasks</code>",
        "stats": "📊 <b>বট স্ট্যাটাস:</b> <code>/stats</code>",
        "pending": "⏳ <b>পেন্ডিং আইটেম:</b> <code>/pending</code>",
        "admin": "🛠️ <b>অ্যাডমিন প্যানেল:</b> <code>/admin</code>",
        "addmoney": "💰 <b>অ্যাড মানি:</b> <code>/addmoney ID টাকা কারণ</code>",
        "cutmoney": "✂️ <b>কাট মানি:</b> <code>/cutmoney ID টাকা কারণ</code>",
        "notice": "📢 <b>নোটিশ:</b> <code>/notice বার্তা</code>",
        "export": "📎 <b>এক্সেল রিপোর্ট:</b> <code>/export</code>",
        "photoid": "🖼️ <b>ফটো আইডি দেখুন:</b> <code>/photoid ID</code>",
        "members": "👥 <b>মেম্বার রিপোর্ট:</b> <code>/members</code>",
        "claim": "🎁 <b>ডেইলি বোনাস:</b> <code>/claim</code>",
        "deltask": "🗑️ <b>টাস্ক ডিলিট:</b> <code>/deltask ID</code>",
        "eidbonus": "🎉 <b>মাস বোনাস:</b> <code>/eidbonus টাকা বার্তা</code>",
        "sendsms": "📨 <b>ব্যক্তিগত সন্দেশ:</b> <code>/sendsms ইউজার_আইডি</code>",
        "balance": "💵 <b>ব্যালেন্স:</b> <code>/balance</code>",
        "refer": "👥 <b>রেফারেল:</b> <code>/refer</code>",
        "history": "📜 <b>ইতিহাস:</b> <code>/history</code>",
        "myearnings": "📜 <b>My Revenue:</b> <code>/myearnings</code>",
        "leaderboard": "🏆 <b>লিডারবোর্ড:</b> <code>/leaderboard</code>",
        "contactadmin": "📞 <b>অ্যাডমিনে যোগাযোগ:</b> <code>/contactadmin</code>",
    }

    main_admin_only = ["deltask", "myearnings", "pending", "newtask", "sendsms", "notice", "cutmoney", "eidbonus", "addmoney", "export", "edittask"]
    
    msg = "🛠 <b>অটোমেটিক এডমিন প্যানেল গাইড</b>\nআপনার পদের সচল কমান্ডসমূহের তালিকা:\n━━━━━━━━━━━━━━━━━━━━\n\n"
    serial = 1
    for cmd in sorted(all_commands.keys()):
        if cmd in main_admin_only and user_id != ADMIN_ID:
            continue
        msg += f"{serial}. {all_commands[cmd]}\n"
        serial += 1

    msg += "\n━━━━━━━━━━━━━━━━━━━━\n<i>নোট: কমান্ডে টাচ করলেই অটো-কপি হয়ে যাবে।</i>"
    
    if update.message:
        await update.message.reply_text(msg, parse_mode='HTML')
    elif update.callback_query:
        await update.callback_query.message.reply_text(msg, parse_mode='HTML')

async def generate_member_report(update: Update, context: CallbackContext):
    query = update.callback_query
    if query:
        await query.answer()
        chat_id = query.message.chat_id
    else:
        chat_id = update.effective_chat.id
    if not is_any_admin(update.effective_user.id):
        return
    async with get_async_db() as db:
        result = await db.execute(select(User))
        users = result.scalars().all()
        if not users:
            if query:
                await query.message.reply_text("❌ বটে কোনো মেম্বার পাওয়া যায়নি।")
            return
        if query:
            await query.message.reply_text("⏳ মেম্বার রিপোর্ট তৈরি হচ্ছে... অনুগ্রহ করে অপেক্ষা করুন।")
        total_users = len(users)
        total_bot_balance = 0.0
        total_pending_amount = 0.0
        total_withdrawn_amount = 0.0
        report_lines = []
        for idx, u in enumerate(users, start=1):
            ref_count_result = await db.execute(select(func.count()).where(User.referred_by == u.tg_id))
            refer_count = ref_count_result.scalar_one()
            pending_subs_result = await db.execute(select(Submission).where(Submission.user_id == u.id, Submission.status == "pending"))
            pending_subs = pending_subs_result.scalars().all()
            pending_balance = 0.0
            for sub in pending_subs:
                task_result = await db.execute(select(Task).where(Task.id == sub.task_id))
                task = task_result.scalar_one_or_none()
                if task:
                    pending_balance += task.reward
            withdraw_result = await db.execute(select(WithdrawRequest).where(WithdrawRequest.user_id == u.id, WithdrawRequest.status == "paid"))
            approved_withdraws = withdraw_result.scalars().all()
            withdrawn_total = sum(w.amount for w in approved_withdraws)
            total_bot_balance += u.balance
            total_pending_amount += pending_balance
            total_withdrawn_amount += withdrawn_total
            uname = f"@{u.username}" if u.username else f"Member {idx}"
            profile_link = f'<a href="tg://user?id={u.tg_id}">🔍 প্রোফাইল দেখুন</a>'
            user_info = (
                f"{idx}. 👤 <b>{uname}</b> ({profile_link})\n"
                f"   └🆔 ID: <code>{u.tg_id}</code>\n"
                f"   └💰 ব্যালেন্স: {u.balance:.2f}৳ | ⏳ পেন্ডিং: {pending_balance:.2f}৳\n"
                f"   └👥 রেফার: {refer_count} জন | 💸 মোট উইথড্র: {withdrawn_total:.2f}৳\n"
                f"───────────────────"
            )
            report_lines.append(user_info)
        chunk_size = 10
        for i in range(0, len(report_lines), chunk_size):
            chunk = report_lines[i:i+chunk_size]
            chunk_msg = "\n".join(chunk)
            await context.bot.send_message(chat_id=chat_id, text=chunk_msg, parse_mode='HTML')
        summary_msg = (
            f"📊 <b>বটের সম্পূর্ণ সামারি (Grand Summary)</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"👥 <b>মোট মেম্বার:</b> {total_users} জন\n"
            f"💰 <b>ইউজারদের মোট ব্যালেন্স:</b> {total_bot_balance:.2f}৳\n"
            f"⏳ <b>মোট পেন্ডিং কাজের মূল্য:</b> {total_pending_amount:.2f}৳\n"
            f"💸 <b>বট থেকে মোট পেইড (উইথড্র):</b> {total_withdrawn_amount:.2f}৳\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"<i>তারিখ: {datetime.now(pytz.timezone('Asia/Dhaka')).strftime('%Y-%m-%d %H:%M:%S')}</i>"
        )
        await context.bot.send_message(chat_id=chat_id, text=summary_msg, parse_mode='HTML')

async def myearnings_cmd(update: Update, context: CallbackContext):
    if update.effective_user.id != ADMIN_ID:
        await update.message.reply_text("❌ এই কমান্ডটি ব্যবহার করার অনুমতি শুধু মেইন অ্যাডমিনের আছে!")
        return

    async with get_async_db() as db:
        result_comm = await db.execute(select(PlatformEarnings).where(PlatformEarnings.source == 'commission'))
        total_commission = result_comm.scalars().all()
        sum_commission = sum(e.amount for e in total_commission)
        count_commission = len(total_commission)

        result_fees = await db.execute(select(PlatformEarnings).where(PlatformEarnings.source == 'withdraw_fee'))
        total_fees = result_fees.scalars().all()
        sum_fees = sum(e.amount for e in total_fees)
        count_fees = len(total_fees)

        total_platform_earnings = sum_commission + sum_fees

        msg = (
            f"📊 <b>প্ল্যাটফর্ম লাভ ও আয় রিপোর্ট (Admin)</b>\n"
            f"━━━━━━━━━━━━━━━━━━━━━\n\n"
            f"📝 <b>টাস্ক কমিশন (১০%):</b>\n"
            f" └ 💰 মোট আয়: <code>{sum_commission:.2f}</code>৳\n"
            f" └ 🔢 মোট টাস্ক কাউন্ট: {count_commission} টি\n\n"
            f"💸 <b>উইথড্রাল ফি (৩%):</b>\n"
            f" └ 💰 মোট আয়: <code>{sum_fees:.2f}</code>৳\n"
            f" └ 🔢 মোট ট্রানজেকশন কাউন্ট: {count_fees} টি\n\n"
            f"━━━━━━━━━━━━━━━━━━━━━\n"
            f"📈 <b>সর্বমোট নেট প্রফিট:</b> <code>{total_platform_earnings:.2f}</code>৳\n"
            f"━━━━━━━━━━━━━━━━━━━━━"
        )
        await update.message.reply_text(msg, parse_mode='HTML')

# ------------------- কলব্যাক হ্যান্ডলার -------------------
async def handle_callback(update: Update, context: CallbackContext):
    query = update.callback_query
    data = query.data.split(":")
    user_id = query.from_user.id

    admin_required_callbacks = ["srej", "uapp", "urej", "wpay", "wrej", "urej_reason"]
    if data[0] in admin_required_callbacks:
        if not is_any_admin(user_id):
            await query.answer("❌ এই কাজটি করার অনুমতি শুধু অ্যাডমিনদের আছে!", show_alert=True)
            return

    async with get_async_db() as db:
        try:
            if data[0] == "submit":
                await start_sub(update, context)
            elif data[0] == "tasks_list":
                await tasks_cmd(update, context)
            elif data[0] == "user_history":
                await history_cmd(update, context)
            elif data[0] == "pending_cat":
                if len(data) >= 2:
                    category = data[1]
                    page_action = data[2] if len(data) > 2 else None
                    if page_action == "prev":
                        context.user_data['pending_page'] = max(0, context.user_data.get('pending_page', 0) - 1)
                        await show_pending_category(update, context, category)
                    elif page_action == "next":
                        context.user_data['pending_page'] = context.user_data.get('pending_page', 0) + 1
                        await show_pending_category(update, context, category)
                    else:
                        context.user_data['pending_page'] = 0
                        await show_pending_category(update, context, category)
                else:
                    await query.answer("ভুল ক্যাটাগরি!", show_alert=True)
                return
            elif data[0] == "pending_view":
                if len(data) >= 3:
                    item_type = data[1]
                    try:
                        item_id = int(data[2])
                    except ValueError:
                        await query.answer("ভুল আইডি!", show_alert=True)
                        return
                    await show_pending_item(update, context, item_type, item_id)
                else:
                    await query.answer("ত্রুটি!", show_alert=True)
                return
            elif data[0] == "pending_main":
                context.user_data.pop('pending_page', None)
                await query.message.reply_text("📋 মূল পেন্ডিং মেনুতে ফিরে আসতে /pending দিন।")
                await query.delete_message()
                return
            elif data[0] == "pending_close":
                await query.message.delete()
                return
            elif data[0] == "admin_newtask":
                if not is_any_admin(user_id):
                    await query.answer("অনুমতি নেই", show_alert=True)
                    return
                await query.message.reply_text("➕ নতুন টাস্ক তৈরি করতে <code>/newtask</code> লিখুন।", parse_mode='HTML')
            elif data[0] == "admin_eid_bonus_prompt":
                if user_id != ADMIN_ID:
                    await query.answer("❌ আপনার অনুমতি নেই!", show_alert=True)
                    return
                instructions = (
                    "🎁 <b>সবাইকে একসাথে ঈদ বোনাস পাঠানোর নিয়ম:</b>\n\n"
                    "নিচের ফরম্যাটটি কপি করে চ্যাটে লিখুন এবং সেন্ড করুন:\n"
                    "<code>/eidbonus 5 ঈদ মোবারক! সবাইকে ৫ টাকা ঈদ বোনাস দেওয়া হলো।</code>\n\n"
                    "<i>নোট: ৫ এর জায়গায় যেকোনো পরিমাণ এবং পরের টেক্সট নিজের মতো লিখতে পারবেন।</i>"
                )
                await query.message.reply_text(instructions, parse_mode='HTML')
            elif data[0] == "admin_tasks":
                if not is_any_admin(user_id):
                    await query.answer("অনুমতি নেই", show_alert=True)
                    return
                await tasks_cmd(update, context)
            elif data[0] == "admin_stats":
                if not is_any_admin(user_id):
                    await query.answer("অনুমতি নেই", show_alert=True)
                    return
                await stats_cmd(update, context)
            elif data[0] == "admin_edittask":
                if user_id != ADMIN_ID:
                    await query.answer("শুধু মেইন অ্যাডমিন এডিট করতে পারেন", show_alert=True)
                    return
                await query.message.reply_text("⚙️ টাস্ক এডিট করতে লিখুন: <code>/edittask ID</code>", parse_mode='HTML')
            elif data[0] == "admin_full_report":
                if not is_any_admin(user_id):
                    await query.answer("অনুমতি নেই", show_alert=True)
                    return
                await generate_member_report(update, context)
            elif data[0] == "admin_deltask":
                if user_id != ADMIN_ID:
                    await query.answer("শুধু মেইন অ্যাডমিন ডিলিট করতে পারেন", show_alert=True)
                    return
                await query.message.reply_text("🗑️ টাস্ক ডিলিট করতে লিখুন: <code>/deltask ID</code>", parse_mode='HTML')
            elif data[0] == "admin_withdraws":
                if not is_any_admin(user_id):
                    await query.answer("অনুমতি নেই", show_alert=True)
                    return
                await list_pending_withdrawals(update, context)
            elif data[0] == "admin_addmoney":
                if user_id != ADMIN_ID:
                    await query.answer("শুধু মেইন অ্যাডমিন এই কাজটি করতে পারেন", show_alert=True)
                    return
                await query.message.reply_text("💸 অ্যাড মানি: <code>/addmoney user_id amount কারণ</code>", parse_mode='HTML')
            elif data[0] == "admin_cutmoney":
                if user_id != ADMIN_ID:
                    await query.answer("শুধু মেইন অ্যাডমিন এই কাজটি করতে পারেন", show_alert=True)
                    return
                await query.message.reply_text("✂️ কাট মানি: <code>/cutmoney user_id amount কারণ</code>", parse_mode='HTML')
            elif data[0] == "admin_notice":
                if user_id != ADMIN_ID:
                    await query.answer("শুধু মেইন অ্যাডমিন নোটিশ পাঠাতে পারেন", show_alert=True)
                    return
                await query.message.reply_text("📢 নোটিশ পাঠান: <code>/notice আপনার বার্তা</code>", parse_mode='HTML')
            elif data[0] == "admin_export":
                if user_id != ADMIN_ID:
                    await query.answer("শুধু মেইন অ্যাডমিন এক্সপোর্ট করতে পারেন", show_alert=True)
                    return
                await export_excel_cmd(update, context)
            # ---------- টাস্ক এপ্রুভ ----------
            elif data[0] == "sapp":
                try:
                    sub_id = int(data[1])
                except ValueError:
                    await query.answer("ভুল সাবমিশন আইডি!", show_alert=True)
                    return

                sub_result = await db.execute(select(Submission).where(Submission.id == sub_id))
                sub = sub_result.scalar_one_or_none()
                if not sub:
                    await query.answer("সাবমিশন নেই!", show_alert=True)
                    return
                task_result = await db.execute(select(Task).where(Task.id == sub.task_id))
                task = task_result.scalar_one_or_none()
                if not task:
                    await query.answer("টাস্ক নেই!", show_alert=True)
                    return
                if user_id != task.creator_tg_id and not is_any_admin(user_id):
                    await query.answer("❌ আপনার অনুমতি নেই! শুধু টাস্ক ক্রিয়েটর বা অ্যাডমিনরা অ্যাপ্রুভ করতে পারেন।", show_alert=True)
                    return

                if sub and sub.status == "pending":
                    if task.limit > 0 and task.completed_count >= task.limit:
                        await query.answer("❌ এই টাস্কের লিমিট ইতিমধ্যে পূর্ণ হয়ে গেছে।", show_alert=True)
                        return

                    original_reward = task.reward
                    commission_amount = original_reward * TASK_COMMISSION_PCT
                    user_net_gain = original_reward - commission_amount

                    user_result = await db.execute(select(User).where(User.id == sub.user_id))
                    user = user_result.scalar_one_or_none()
                    if user:
                        user.balance += user_net_gain
                    sub.status = "approved"
                    sub.action_by_admin_name = query.from_user.first_name
                    task.completed_count += 1

                    earning_log = PlatformEarnings(source='commission', amount=commission_amount, reference_id=task.id)
                    db.add(earning_log)

                    await add_log(db, user.tg_id, "task_approve", amount=user_net_gain, 
                                  reason=f"Task {task.id} approved (10% Commission Deducted)", balance_after=user.balance)

                    if user and user.referred_by:
                        referrer_result = await db.execute(select(User).where(User.tg_id == user.referred_by))
                        referrer = referrer_result.scalar_one_or_none()
                        if referrer:
                            existing_bonus_result = await db.execute(select(TransactionLog).where(
                                TransactionLog.user_id == referrer.id,
                                TransactionLog.action_type == "referral_bonus_lvl1",
                                TransactionLog.reason.like(f"%{user.tg_id}%")
                            ))
                            already_bonus = existing_bonus_result.scalar_one_or_none()
                            if not already_bonus:
                                referrer.balance += REFER_BONUS
                                log = TransactionLog(
                                    user_id=referrer.id,
                                    tg_id=referrer.tg_id,
                                    amount=REFER_BONUS,
                                    action_type="referral_bonus_lvl1",
                                    timestamp=datetime.now(timezone.utc),
                                    reason=f"Referral bonus for user {user.tg_id} first task completion",
                                    balance_after=referrer.balance
                                )
                                db.add(log)
                                try:
                                    await context.bot.send_message(chat_id=referrer.tg_id, text=f"🎁 <b>রেফারেল বোনাস!</b>\nআপনার রেফার করা ইউজার প্রথম টাস্ক সফলভাবে সম্পন্ন করায় আপনি <b>{REFER_BONUS:.2f}৳</b> বোনাস পেয়েছেন।")
                                except Exception as e:
                                    print(f"Error sending refer bonus: {e}")
                    await db.commit()

                    approver_name = query.from_user.first_name
                    try:
                        orig_text = query.message.caption or query.message.text or ""
                        new_text = orig_text + f"\n\n✅ <b>Approved By:</b> {approver_name}"
                        if query.message.photo:
                            await query.edit_message_caption(caption=new_text, reply_markup=None, parse_mode='HTML')
                        else:
                            await query.edit_message_text(text=new_text, reply_markup=None, parse_mode='HTML')
                    except Exception as e:
                        print(f"Error updating current message: {e}")

                    try:
                        creator_tg_id = getattr(task, 'creator_tg_id', None)
                        owner_msg_id = getattr(sub, 'owner_message_id', None)
                        if creator_tg_id and owner_msg_id and query.message.chat.id != creator_tg_id:
                            await context.bot.edit_message_reply_markup(chat_id=creator_tg_id, message_id=owner_msg_id, reply_markup=None)
                    except Exception as ce:
                        print(f"Cross update block error: {ce}")

                    try:
                        msg = (
                            f"✅ <b>আপনার টাস্কটি অ্যাপ্রুভ হয়েছে!</b>\n"
                            f"━━━━━━━━━━━━━━━━━━━━\n"
                            f"📌 <b>টাস্ক:</b> {task.title}\n"
                            f"💰 <b>মূল রিওয়ার্ড:</b> {original_reward:.2f}৳\n"
                            f"⚡ <b>টাস্ক কমিশন (১০%):</b> -{commission_amount:.2f}৳\n"
                            f"💵 <b>আপনার জমা হয়েছে:</b> +{user_net_gain:.2f}৳\n"
                            f"📊 <b>বর্তমান ব্যালেন্স:</b> {user.balance:.2f}৳\n"
                            f"━━━━━━━━━━━━━━━━━━━━"
                        )
                        await context.bot.send_message(chat_id=user.tg_id, text=msg, parse_mode='HTML')
                    except Exception as e:
                        print(f"Error sending message to worker: {e}")
                    await query.answer("✅ সফলভাবে অ্যাপ্রুভ করা হয়েছে!", show_alert=True)
                else:
                    await query.answer("⚠️ এই সাবমিশনটি ইতিমধ্যে অন্য একজন অ্যাডমিন বা টাস্ক ওনার দ্বারা প্রসেস করা হয়েছে!", show_alert=True)

            elif data[0] == "wpay":
                try:
                    wid = int(data[1])
                except ValueError:
                    await query.answer("ভুল আইডি!", show_alert=True)
                    return
                result = await db.execute(select(WithdrawRequest).where(WithdrawRequest.id == wid))
                req = result.scalar_one_or_none()
                if req and req.status == "pending":
                    approver_name = query.from_user.first_name
                    req.status = "paid"
                    req.confirmed_by_admin_name = approver_name
                    req.confirmed_at = datetime.now(timezone.utc)
                    await db.commit()
                    await add_log(db, req.tg_id, "withdraw_paid", req.amount, balance_after=None)
                    await db.commit()
                    updated_text = (query.message.text or "") + f"\n\n✅ পেমেন্ট সম্পন্ন\n👤 Paid By: {approver_name}\n📅 Time: {req.confirmed_at.strftime('%Y-%m-%d %H:%M:%S')} (UTC)"
                    await query.edit_message_text(text=updated_text)
                    await context.bot.send_message(req.tg_id, f"🎊 আপনার {req.amount}৳ উইথড্র সফল হয়েছে।")
                    if REVIEW_CHAT:
                        proof_msg = f"✅ <b>উইথড্র সফল</b>\n━━━━━━━━━━━━━━━━━━\n👤 ইউজার আইডি: <code>{req.tg_id}</code>\n💵 পরিমাণ: {req.amount}৳\n🏦 মেথড: {req.method}\n🕒 সময়: {req.confirmed_at.strftime('%Y-%m-%d %H:%M:%S')} (UTC)"
                        try:
                            await context.bot.send_message(chat_id=REVIEW_CHAT, text=proof_msg, parse_mode='HTML')
                        except:
                            pass
                else:
                    await query.answer("রিকোয়েস্ট নেই বা ইতিমধ্যে পেইড।")

            elif data[0] == "wrej":
                try:
                    wid = int(data[1])
                except ValueError:
                    await query.answer("ভুল আইডি!", show_alert=True)
                    return
                result = await db.execute(select(WithdrawRequest).where(WithdrawRequest.id == wid))
                req = result.scalar_one_or_none()
                if req and req.status == "pending":
                    rejecter_name = query.from_user.first_name
                    req.status = "rejected"
                    req.confirmed_by_admin_name = rejecter_name
                    req.confirmed_at = datetime.now(timezone.utc)
                    user_result = await db.execute(select(User).where(User.id == req.user_id))
                    user = user_result.scalar_one_or_none()
                    if user:
                        user.balance += req.amount
                        await db.commit()
                        await add_log(db, req.tg_id, "withdraw_rejected", req.amount, "উইথড্র রিজেক্ট", user.balance)
                        await db.commit()
                        await context.bot.send_message(req.tg_id, f"❌ আপনার উইথড্র রিকোয়েস্ট রিজেক্ট করা হয়েছে। টাকা ফেরত দেওয়া হয়েছে।")
                    updated_rej_text = (query.message.text or "") + f"\n\n❌ রিজেক্ট ও টাকা ফেরত\n👤 Rejected By: {rejecter_name}\n📅 Time: {req.confirmed_at.strftime('%Y-%m-%d %H:%M:%S')} (UTC)"
                    await query.edit_message_text(text=updated_rej_text)
                else:
                    await query.answer("রিকোয়েস্ট নেই।")

            elif data[0] == "uapp":
                try:
                    uid = int(data[1])
                except ValueError:
                    await query.answer("ভুল আইডি!", show_alert=True)
                    return
                result = await db.execute(select(PendingTask).where(PendingTask.tg_id == uid))
                pendings = result.scalars().all()
                if not pendings:
                    await query.answer("⚠️ এই ইউজারের কোনো পেন্ডিং টাস্ক নেই।", show_alert=True)
                    return
                
                for pending in pendings:
                    task_reward = float(pending.reward)
                    task_limit = int(pending.limit)
                    total_payment = task_reward * task_limit
                    admin_user = query.from_user
                    admin_id = admin_user.id
                    admin_name = admin_user.first_name
                    task = Task(
                        title=pending.title,
                        reward=task_reward,
                        limit=task_limit,
                        instructions=pending.instructions,
                        active=True,
                        creator_tg_id=uid,
                        approved_by_admin_id=admin_id,
                        approved_by_admin_name=admin_name,
                        approved_at=datetime.now(timezone.utc),
                        payment_method=pending.method,
                        payment_details=pending.payment_details
                    )
                    db.add(task)
                    await db.delete(pending)
                    await db.commit()
                    await db.refresh(task)
                    try:
                        await broadcast_new_task(context, task.id, task.title, task.reward)
                    except Exception as e:
                        print(f"Broadcast error: {e}")
                    try:
                        user_success_msg = (
                            f"🎉 <b>আপনার টাস্কটি লাইভ হয়েছে!</b>\n"
                            f"━━━━━━━━━━━━━━━━━━━━\n"
                            f"📌 <b>টাস্কের নাম:</b> {task.title}\n"
                            f"💰 প্রতি কাজের রেট: {task_reward:.2f}৳\n"
                            f"👥 মোট লিমিট: {task_limit} জন\n"
                            f"💵 <b>আপনার পরিশোধিত মোট অ্যামাউন্ট:</b> <u>{total_payment:.2f}৳</u>\n"
                            f"━━━━━━━━━━━━━━━━━━━━\n"
                            f"ℹ️ অ্যাডমিন আপনার পেমেন্টটি ভেরিফাই করে কাজটি লাইভ করে দিয়েছেন।"
                        )
                        await context.bot.send_message(chat_id=uid, text=user_success_msg, parse_mode='HTML')
                    except Exception as e:
                        print(f"Error sending confirmation to task creator: {e}")
                
                try:
                    orig_text = query.message.text or ""
                    updated_admin_text = f"{orig_text}\n\n✅ সমস্ত পেন্ডিং টাস্ক লাইভ করা হয়েছে।"
                    await query.edit_message_text(text=updated_admin_text, reply_markup=None, parse_mode='HTML')
                except Exception as e:
                    print(f"Error updating uapp admin message: {e}")
                
                await query.answer("✅ সফলভাবে সব টাস্ক লাইভ করা হয়েছে!", show_alert=True)

            elif data[0] == "urej":
                try:
                    uid = int(data[1])
                except ValueError:
                    await query.answer("ভুল আইডি!", show_alert=True)
                    return
                await db.execute(delete(PendingTask).where(PendingTask.tg_id == uid))
                await db.commit()
                await query.edit_message_text("❌ আবেদন রিজেক্ট।")
                await context.bot.send_message(uid, "❌ আপনার টাস্ক আবেদনটি বাতিল করা হয়েছে.")
                
        except Exception as e:
            print(f"Callback error: {e}")
            await db.rollback()

async def list_pending_withdrawals(update: Update, context: CallbackContext):
    if not is_any_admin(update.effective_user.id):
        return
    async with get_async_db() as db:
        result = await db.execute(select(WithdrawRequest).where(WithdrawRequest.status == "pending"))
        pendings = result.scalars().all()
        if not pendings:
            await update.callback_query.message.reply_text("❌ কোনো পেন্ডিং উইথড্র রিকোয়েস্ট নেই।")
        else:
            for w in pendings:
                kb = InlineKeyboardMarkup([[InlineKeyboardButton("✅ Mark as Paid", callback_data=f"wpay:{w.id}"),
                                            InlineKeyboardButton("❌ Reject", callback_data=f"wrej:{w.id}")]])
                msg = f"💰 রিকোয়েস্ট #{w.id}\n👤 {w.tg_id}\n💵 {w.amount}৳\n🏦 {w.method}"
                await update.callback_query.message.reply_text(msg, reply_markup=kb)

# ------------------- কন্টাক্ট অ্যাডমিন -------------------
async def contactadmin_start(update: Update, context: CallbackContext):
    user_id = update.effective_user.id
    async with get_async_db() as db:
        result = await db.execute(select(User).where(User.tg_id == user_id))
        user = result.scalar_one_or_none()
        if user and user.mobile:
            await update.message.reply_text("📝 আপনি ইতিমধ্যে রেজিস্টার্ড। এখন আপনার মেসেজ/ছবি লিখুন।\n'বাতিল' লিখে প্রক্রিয়া বন্ধ করুন।")
            context.user_data['awaiting_contact_message'] = True
            return MESSAGE_INPUT
        else:
            contact_btn = KeyboardButton("📞 মোবাইল শেয়ার করুন", request_contact=True)
            markup = ReplyKeyboardMarkup([[contact_btn]], one_time_keyboard=True, resize_keyboard=True)
            await update.message.reply_text("📱 আমাদের সাথে যোগাযোগ করতে প্রথমে আপনার মোবাইল নম্বর শেয়ার করুন। নিচের বাটনে ক্লিক করুন।", reply_markup=markup)
            return MOBILE_INPUT

async def receive_contact(update: Update, context: CallbackContext):
    contact = update.message.contact
    if not contact:
        await update.message.reply_text("❌ দয়া করে নিচের বাটন ব্যবহার করে কন্টাক্ট শেয়ার করুন।")
        return MOBILE_INPUT
    user_id = update.effective_user.id
    username = update.effective_user.username or ""
    mobile = contact.phone_number
    async with get_async_db() as db:
        result = await db.execute(select(User).where(User.tg_id == user_id))
        user = result.scalar_one_or_none()
        if user:
            user.mobile = mobile
        else:
            new_user = User(tg_id=user_id, username=username, mobile=mobile, balance=0.0)
            db.add(new_user)
        await db.commit()
    await update.message.reply_text("✅ মোবাইল নম্বর সংরক্ষিত হয়েছে। এখন আপনার বার্তা বা ছবি পাঠান। 'বাতিল' লিখে বন্ধ করুন।", reply_markup=ReplyKeyboardRemove())
    context.user_data['awaiting_contact_message'] = True
    return MESSAGE_INPUT

async def process_contact_message(update: Update, context: CallbackContext):
    if not context.user_data.get('awaiting_contact_message'):
        return
    if update.message.text and update.message.text.lower() == 'বাতিল':
        context.user_data.pop('awaiting_contact_message', None)
        await update.message.reply_text("❌ বাতিল করা হয়েছে।", reply_markup=ReplyKeyboardRemove())
        return ConversationHandler.END
    user_id = update.effective_user.id
    username = update.effective_user.username or ""
    async with get_async_db() as db:
        result = await db.execute(select(User).where(User.tg_id == user_id))
        user = result.scalar_one_or_none()
        mobile = user.mobile if user else ""
        message_text = update.message.text or ""
        photo_file_id = update.message.photo[-1].file_id if update.message.photo else None
        new_msg = ContactMessage(
            tg_id=user_id,
            username=username,
            mobile=mobile,
            message_text=message_text,
            photo_file_id=photo_file_id,
            status='pending'
        )
        db.add(new_msg)
        await db.commit()
        await db.refresh(new_msg)
    try:
        user_link = f"[{username or user_id}](tg://user?id={user_id})"
        caption = (
            f"📩 **নতুন কন্টাক্ট মেসেজ**\n"
            f"👤 প্রেরক: {user_link}\n"
            f"📱 মোবাইল: `{mobile}`\n"
            f"🆔 টেলিগ্রাম আইডি: `{user_id}`\n"
            f"📝 টেক্সট: {message_text or '—'}\n"
            f"🆔 মেসেজ আইডি: `{new_msg.id}`"
        )
        if BACKUP_CHAT:
            if photo_file_id:
                await context.bot.send_photo(chat_id=BACKUP_CHAT, photo=photo_file_id, caption=caption[:1024], parse_mode='Markdown')
            else:
                await context.bot.send_message(chat_id=BACKUP_CHAT, text=caption, parse_mode='Markdown')
        async with get_async_db() as db2:
            msg_result = await db2.execute(select(ContactMessage).where(ContactMessage.id == new_msg.id))
            msg = msg_result.scalar_one_or_none()
            if msg:
                msg.status = 'forwarded'
                msg.forwarded_at = datetime.now(timezone.utc)
                await db2.commit()
    except Exception as e:
        print(f"Forward error: {e}")
    await update.message.reply_text("📨 আপনার বার্তা অ্যাডমিনের কাছে পৌঁছেছে। শীঘ্রই উত্তর পাবেন।")
    context.user_data.pop('awaiting_contact_message', None)
    return ConversationHandler.END

# ------------------- মেইন -------------------
if __name__ == "__main__":
    asyncio.run(init_db())
    app = ApplicationBuilder().token(BOT_TOKEN).build()

    cancel_handler = CommandHandler("cancel", cancel_conversation)

    app.add_handler(ConversationHandler(
        entry_points=[CallbackQueryHandler(start_sub, pattern="^submit:")],
        states={PROOF: [MessageHandler((filters.PHOTO | filters.TEXT) & ~filters.COMMAND, save_proof)]},
        fallbacks=[cancel_handler]
    ))
    
    app.add_handler(ConversationHandler(
        entry_points=[CallbackQueryHandler(start_reject_with_reason, pattern="^srej_reason:")],
        states={REJECT_REASON: [MessageHandler(filters.TEXT & ~filters.COMMAND, process_reject_reason)]},
        fallbacks=[cancel_handler]
    ))
    
    app.add_handler(ConversationHandler(
        entry_points=[CommandHandler("applytask", apply_task_start)],
        states={
            UTITLE: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_utitle)],
            UREWARD: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_ureward)],
            ULIMIT: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_ulimit)],
            UINSTR: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_uinstr)],
            UPAY_METHOD: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_upay_method)],
            UTRANSACTION: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_utransaction)]
        },
        fallbacks=[cancel_handler]
    ))
    
    app.add_handler(ConversationHandler(
        entry_points=[CommandHandler("newtask", start_new_task)],
        states={
            TITLE: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_title)],
            REWARD: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_reward)],
            LIMIT: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_limit)],
            INSTR: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_instr)]
        },
        fallbacks=[cancel_handler]
    ))
    
    app.add_handler(ConversationHandler(
        entry_points=[CommandHandler("edittask", edittask_start)],
        states={
            EDIT_FIELD: [CallbackQueryHandler(get_edit_field, pattern="^(edit_title|edit_reward|edit_limit|edit_instr)$")],
            EDIT_VALUE: [MessageHandler(filters.TEXT & ~filters.COMMAND, save_edited_task)]
        },
        fallbacks=[cancel_handler]
    ))
    
    app.add_handler(ConversationHandler(
        entry_points=[CommandHandler('contactadmin', contactadmin_start)],
        states={
            MOBILE_INPUT: [MessageHandler(filters.CONTACT, receive_contact)],
            MESSAGE_INPUT: [MessageHandler(filters.TEXT | filters.PHOTO, process_contact_message)],
        },
        fallbacks=[cancel_handler],
    ))

    app.add_handler(ConversationHandler(
        entry_points=[CallbackQueryHandler(start_apply_reject, pattern="^urej_reason:")],
        states={APPLY_REJECT_REASON: [MessageHandler(filters.TEXT & ~filters.COMMAND, process_apply_reject)]},
        fallbacks=[cancel_handler]
    ))

    app.add_handler(ConversationHandler(
        entry_points=[CommandHandler("sendsms", sendsms_start)],
        states={
            SEND_USER_ID: [MessageHandler(filters.TEXT & ~filters.COMMAND, sendsms_get_user_id)],
            SEND_MESSAGE_CONTENT: [MessageHandler(filters.TEXT | filters.PHOTO | filters.Document.ALL, sendsms_send_message)],
        },
        fallbacks=[cancel_handler],
    ))

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("tasks", tasks_cmd))
    app.add_handler(CommandHandler("balance", balance_cmd))
    app.add_handler(CommandHandler("withdraw", withdraw_cmd))
    app.add_handler(CommandHandler("refer", refer_cmd))
    app.add_handler(CommandHandler("stats", stats_cmd))
    app.add_handler(CommandHandler("admin", admin_panel))
    app.add_handler(CommandHandler("addmoney", addmoney_cmd))
    app.add_handler(CommandHandler("cutmoney", cutmoney_cmd))
    app.add_handler(CommandHandler("export", export_excel_cmd))
    app.add_handler(CommandHandler("notice", notice_cmd))
    app.add_handler(CommandHandler("deltask", deltask_cmd))
    app.add_handler(CommandHandler("pending", pending_cmd))
    app.add_handler(CommandHandler("claim", daily_bonus_cmd))
    app.add_handler(CommandHandler("leaderboard", leaderboard_cmd))
    app.add_handler(CommandHandler("history", history_cmd))
    app.add_handler(CommandHandler("eidbonus", send_mass_bonus))
    app.add_handler(CommandHandler("photoid", get_media_by_id_cmd))
    app.add_handler(CommandHandler("members", generate_member_report))
    app.add_handler(CommandHandler("myearnings", myearnings_cmd))

    app.add_handler(CallbackQueryHandler(handle_callback))

    print("✅ বট চালু হয়েছে (ক্রিয়েটর ও অ্যাডমিন যৌথভাবে প্রুফ অ্যাপ্রুভ করতে পারে, মেইন অ্যাডমিন নোটিফিকেশন পাবে না)...")
    app.run_polling()
