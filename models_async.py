import os
from datetime import datetime
from sqlalchemy.ext.asyncio import create_async_engine, AsyncSession, async_sessionmaker
from sqlalchemy.orm import declarative_base
from sqlalchemy import Column, Integer, String, Float, Boolean, BigInteger, DateTime, Text, inspect, text
from contextlib import asynccontextmanager

Base = declarative_base()

# ডাটাবেস URL - .env এ অবশ্যই async ড্রাইভার দিন: sqlite+aiosqlite:///bot.db
DATABASE_URL = os.getenv("DATABASE_URL", "sqlite+aiosqlite:///bot.db")

# অ্যাসিঙ্ক ইঞ্জিন (SQLite - aiosqlite, PostgreSQL - asyncpg)
engine = create_async_engine(
    DATABASE_URL,
    echo=False,
    connect_args={"timeout": 30} if "sqlite" in DATABASE_URL else {}
)

# অ্যাসিঙ্ক সেশন ফ্যাক্টরি
AsyncSessionLocal = async_sessionmaker(
    engine, class_=AsyncSession, expire_on_commit=False
)

# কনটেক্সট ম্যানেজার (সিঙ্ক কোডের মতো async with ব্যবহারের জন্য)
@asynccontextmanager
async def get_async_db():
    async with AsyncSessionLocal() as session:
        try:
            yield session
            await session.commit()
        except Exception:
            await session.rollback()
            raise
        finally:
            await session.close()

# ------------------- মডেল ক্লাস (অপরিবর্তিত, শুধু async সেশন ব্যবহার হবে) -------------------
class User(Base):
    __tablename__ = 'users'
    id = Column(Integer, primary_key=True)
    tg_id = Column(BigInteger, unique=True)
    username = Column(String, nullable=True)
    mobile = Column(String, nullable=True)
    balance = Column(Float, default=0.0)
    referred_by = Column(BigInteger, nullable=True)

    daily_bonus_count = Column(Integer, default=0)
    last_bonus_claim = Column(DateTime, nullable=True)
    join_date = Column(DateTime, default=datetime.utcnow)
    created_at = Column(DateTime, default=datetime.utcnow)

class Task(Base):
    __tablename__ = 'tasks'
    id = Column(Integer, primary_key=True)
    title = Column(String)
    reward = Column(Float)
    limit = Column(Integer)
    instructions = Column(Text, nullable=True)
    completed_count = Column(Integer, default=0)
    active = Column(Boolean, default=True)
    creator_tg_id = Column(BigInteger, nullable=True)
    approved_by_admin_id = Column(BigInteger, nullable=True)
    approved_by_admin_name = Column(String, nullable=True)
    approved_at = Column(DateTime, nullable=True)
    payment_method = Column(String, nullable=True)
    payment_details = Column(String, nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)

class Submission(Base):
    __tablename__ = 'submissions'
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer)
    task_id = Column(Integer)
    proof = Column(Text, nullable=True)
    photo_file_id = Column(String, nullable=True)
    status = Column(String, default="pending")
    backup_message_id = Column(Integer, nullable=True)
    owner_message_id = Column(Integer, nullable=True)
    submitted_at = Column(DateTime, default=datetime.utcnow)
    action_by_admin_name = Column(String, nullable=True)
    reject_reason = Column(String, nullable=True)

class PendingTask(Base):
    __tablename__ = 'pending_tasks'
    id = Column(Integer, primary_key=True)
    tg_id = Column(BigInteger, unique=True)
    title = Column(String)
    reward = Column(Float)
    limit = Column(Integer)
    instructions = Column(Text, nullable=True)
    method = Column(String, nullable=True)
    payment_details = Column(String, nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)

class WithdrawRequest(Base):
    __tablename__ = 'withdraw_requests'
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer)
    tg_id = Column(BigInteger)
    amount = Column(Float)
    method = Column(String)
    status = Column(String, default="pending")
    requested_at = Column(DateTime, default=datetime.utcnow)
    confirmed_by_admin_name = Column(String, nullable=True)
    confirmed_at = Column(DateTime, nullable=True)

class TransactionLog(Base):
    __tablename__ = 'transaction_logs'
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, nullable=True)
    tg_id = Column(BigInteger, nullable=True)
    action_type = Column(String)
    amount = Column(Float, default=0.0)
    reason = Column(String, nullable=True)
    balance_after = Column(Float, nullable=True)
    timestamp = Column(DateTime, default=datetime.utcnow)

class ContactMessage(Base):
    __tablename__ = 'contact_messages'
    id = Column(Integer, primary_key=True)
    tg_id = Column(BigInteger)
    username = Column(String, nullable=True)
    mobile = Column(String, nullable=True)
    message_text = Column(Text, nullable=True)
    photo_file_id = Column(String, nullable=True)
    media_group_id = Column(String, nullable=True)
    status = Column(String, default='pending')
    created_at = Column(DateTime, default=datetime.utcnow)
    forwarded_at = Column(DateTime, nullable=True)
    admin_response = Column(Text, nullable=True)

class AdminSMSLog(Base):
    __tablename__ = 'admin_sms_logs'
    id = Column(Integer, primary_key=True)
    admin_id = Column(BigInteger)
    target_user_id = Column(BigInteger)
    content_type = Column(String)
    file_id_or_text = Column(Text, nullable=True)
    caption = Column(Text, nullable=True)
    sent_at = Column(DateTime, default=datetime.utcnow)

class PlatformEarnings(Base):
    __tablename__ = 'platform_earnings'
    id = Column(Integer, primary_key=True)
    source = Column(String)
    amount = Column(Float)
    reference_id = Column(Integer)
    timestamp = Column(DateTime, default=datetime.utcnow)

# ------------------- অ্যাসিঙ্ক টেবিল ইনিশিয়ালাইজেশন ও কলাম মাইগ্রেশন -------------------
async def init_db():
    async with engine.begin() as conn:
        await conn.run_sync(Base.metadata.create_all)

    # পুরোনো ডাটাবেসে কলাম যোগ করা (সিঙ্ক চালাতে হবে, তাই connection থেকে sync run)
    if "sqlite" in DATABASE_URL:
        async with engine.begin() as conn:
            await conn.execute(text("PRAGMA journal_mode=WAL;"))
            await conn.execute(text("PRAGMA synchronous=NORMAL;"))

    def add_sync_columns(sync_conn):
        inspector = inspect(sync_conn)
        def add_col(table, col_name, col_type):
            if col_name not in [c['name'] for c in inspector.get_columns(table)]:
                sync_conn.execute(text(f"ALTER TABLE {table} ADD COLUMN {col_name} {col_type}"))
        tables_columns = [
            ('users', 'mobile', 'TEXT'), ('users', 'daily_bonus_count', 'INTEGER DEFAULT 0'),
            ('users', 'last_bonus_claim', 'TIMESTAMP'), ('users', 'join_date', 'TIMESTAMP'),
            ('tasks', 'creator_tg_id', 'BIGINT'), ('tasks', 'approved_by_admin_id', 'BIGINT'),
            ('tasks', 'approved_by_admin_name', 'TEXT'), ('tasks', 'approved_at', 'TIMESTAMP'),
            ('tasks', 'payment_method', 'TEXT'), ('tasks', 'payment_details', 'TEXT'),
            ('submissions', 'backup_message_id', 'INTEGER'), ('submissions', 'owner_message_id', 'INTEGER'),
            ('submissions', 'photo_file_id', 'TEXT'), ('submissions', 'action_by_admin_name', 'TEXT'),
            ('submissions', 'reject_reason', 'TEXT'), ('pending_tasks', 'payment_details', 'TEXT'),
            ('withdraw_requests', 'confirmed_by_admin_name', 'TEXT'), ('withdraw_requests', 'confirmed_at', 'TIMESTAMP'),
            ('contact_messages', 'photo_file_id', 'TEXT'), ('contact_messages', 'media_group_id', 'TEXT'),
            ('contact_messages', 'admin_response', 'TEXT')
        ]
        for table, col, coltype in tables_columns:
            try:
                add_col(table, col, coltype)
            except Exception:
                pass

    async with engine.begin() as conn:
        await conn.run_sync(add_sync_columns)
    print("✅ Async database initialized with WAL mode")
